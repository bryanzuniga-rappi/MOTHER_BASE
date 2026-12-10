"""Motor de planeación de abasto (sin UI).

Posición: núcleo que orquesta modules/les_enfants_terribles.py.
Entrada: DATA_TRANSFERS.xlsx, plan de Fountain9 y COPÉRNICO ya en disco.
Salida: filas de asignación, bloqueos y reportes (CSV/Excel).
Regla clave: la asignación es secuencial; stock, capacidad y tareas cambian
tras cada requerimiento.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterable, Iterator
from zoneinfo import ZoneInfo
import csv
import io
import math
import re
import statistics
import sys
import unicodedata

import openpyxl
import xlsxwriter
from modules.compact_rows import CompactRow


@dataclass
class Config:
    # El orden representa la prioridad de consumo del stock.
    origin_warehouses: tuple[int, ...] = (811, 834)
    max_tasks: int = 11_000

    # None usa la fecha actual de Ciudad de México.
    # Para reprocesar: "28-08-2026".
    run_date_override: str | None = None
    timezone: str = "America/Mexico_City"

    default_store_capacity_m3: float = 10.0
    default_m3_per_unit: float = 0.002
    minimum_positive_quantity: int = 3
    # Bypass global (CODEC): ningún engine corta por capacidad de tienda. El
    # uso de m³ se sigue registrando para los reportes.
    ignore_store_capacity: bool = False
    # Otacon: sube las recomendaciones positivas pequeñas de Fountain9 al mínimo
    # de unidades. Apagado: se envía ceil(MOV) tal cual.
    raise_small_roq_to_minimum: bool = True

    # Carpeta de trabajo local para outputs de una corrida (execute_planning
    # siempre pasa una ruta de workspace temporal propia; este default solo
    # aplica si alguien construye un Config() sin especificarlo).
    local_work_dir: str = "/tmp/mother_base"


CONFIG = Config()


def compact_report_keys(row: dict[str, Any]) -> dict[str, Any]:
    """Comparte nombres de columnas, sin cambiar valores ni identidad de la fila.

    Los f-strings por origen creaban decenas de cadenas idénticas NUEVAS por
    cada caso. Con 200k filas esto puede costar cientos de MiB innecesarios.
    Sólo se internan nombres de columnas, nunca SKUs, textos o datos del usuario.
    """
    if isinstance(row, CompactRow):
        return row
    shared = {sys.intern(key) if isinstance(key, str) else key: value for key, value in row.items()}
    row.clear()
    row.update(shared)
    return row

# Capacidad "infinita" finita: evita inf en floor() y sigue siendo comparable.
UNLIMITED_CAPACITY_M3 = 1e15


def store_capacity_limit_m3(
    catalogs: "Catalogs", config: Config, destination: int
) -> float:
    """Capacidad que SÍ limita a una tienda: CAP_RECIBO (o el default), o
    prácticamente ilimitada con el bypass global ``ignore_store_capacity``."""
    if config.ignore_store_capacity:
        return UNLIMITED_CAPACITY_M3
    return catalogs.store_capacity.get(destination, config.default_store_capacity_m3)


# Columnas aceptadas para el incoming de la hoja STOCK, en orden de preferencia.
STOCK_INCOMING_COLUMN_ALIASES = ("INCOMING_TR", "INCOMING")

OUTPUT_COLUMNS = [
    "WAREHOUSE_DESTINATION",
    "WAREHOUSE_NAME",
    "WAREHOUSE_SOURCE",
    "RETAIL_ID",
    "QUANTITY",
    "TOTAL_M3",
    "PLANNED_DATE",
    "ROUTE",
    "DELIVERY_PRIORITY",
    "CITY",
    "STORAGE",
    "VALUE",
    "PRODUCT_NAME",
    "CATEGORY_NAME",
    "SWA_POTENTIAL_GAIN_COUNTRY",
]

OWNER_SPLIT_SOURCES = {425, 856}
OWNER_REPORT_COLUMNS = [*OUTPUT_COLUMNS, "OWNER_NAME", "PLANNING_REASON"]

CDMX = "CDMX"
GDL = "GDL"
MTY = "MTY"
FOREIGN_DESTINATION_CITIES = {GDL, MTY}

# CEDIS locales: son nodos operativos de última milla y nunca pueden surtir
# otra plaza.  Esta restricción es deliberadamente independiente de SCHEDULE
# y de los toggles de CODEC: un calendario incompleto no debe abrir envíos
# nacionales desde estos orígenes.
LOCAL_CEDIS_ALLOWED_CITIES: dict[int, frozenset[str]] = {
    425: frozenset({GDL}),
    856: frozenset({MTY}),  # Saltillo se normaliza operativamente como MTY.
}

# ---- SCHEDULE: frecuencia de envío por destino-origen ----------------

# date.weekday(): 0 = lunes ... 6 = domingo.
SPANISH_WEEKDAYS_BY_INDEX = {
    0: "LUNES",
    1: "MARTES",
    2: "MIERCOLES",
    3: "JUEVES",
    4: "VIERNES",
    5: "SABADO",
    6: "DOMINGO",
}
WEEKDAY_DISPLAY_NAMES = {
    "LUNES": "Lunes",
    "MARTES": "Martes",
    "MIERCOLES": "Miércoles",
    "JUEVES": "Jueves",
    "VIERNES": "Viernes",
    "SABADO": "Sábado",
    "DOMINGO": "Domingo",
}


# ---- Utilidades generales ---------------------------------------------

def clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_header(value: Any) -> str:
    return re.sub(r"\s+", " ", clean_text(value)).upper()


def normalize_city(value: Any) -> str:
    raw = clean_text(value)
    folded = "".join(
        char
        for char in unicodedata.normalize("NFKD", raw)
        if not unicodedata.combining(char)
    ).upper()
    folded = re.sub(r"\s+", " ", folded).strip()
    if folded in {"CDMX", "CIUDAD DE MEXICO", "MEXICO CITY"}:
        return CDMX
    if "GUADALAJARA" in folded or folded == "GDL":
        return GDL
    if "MONTERREY" in folded or "SALTILLO" in folded or folded == "MTY":
        return MTY
    return folded


def normalize_weekday(value: Any) -> str:
    """Normaliza un token de día (con o sin acentos, puntos o espacios sueltos)."""
    raw = clean_text(value)
    folded = "".join(
        char
        for char in unicodedata.normalize("NFKD", raw)
        if not unicodedata.combining(char)
    ).upper()
    return re.sub(r"[^A-Z]", "", folded)


def to_float(value: Any, default: float = 0.0) -> float:
    if value is None or clean_text(value) == "":
        return default
    if isinstance(value, (int, float)):
        result = float(value)
    else:
        text = clean_text(value).replace(",", "")
        try:
            result = float(text)
        except ValueError:
            return default
    return result if math.isfinite(result) else default


def to_id(value: Any, field_name: str, allow_none: bool = False) -> int | None:
    if value is None or clean_text(value) == "":
        if allow_none:
            return None
        raise ValueError(f"{field_name}: identificador vacío")
    number = to_float(value, default=math.nan)
    if not math.isfinite(number) or not math.isclose(number, round(number), abs_tol=1e-6):
        raise ValueError(f"{field_name}: identificador inválido {value!r}")
    return int(round(number))


def parse_run_date(config: Config) -> date:
    if not config.run_date_override:
        return datetime.now(ZoneInfo(config.timezone)).date()
    value = config.run_date_override.strip()
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            pass
    raise ValueError(
        "run_date_override debe usar DD-MM-YYYY, YYYY-MM-DD o DD/MM/YYYY"
    )


def safe_filename(value: str) -> str:
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", value).strip("._")


# ---- Lectura de DATA_TRANSFERS -----------------------------------------

def find_header_row(ws, required_headers: Iterable[str], scan_rows: int = 40) -> tuple[int, dict[str, int]]:
    required = {normalize_header(header) for header in required_headers}
    for row_number, row in enumerate(
        ws.iter_rows(min_row=1, max_row=scan_rows, values_only=True), start=1
    ):
        positions: dict[str, int] = {}
        for column_index, value in enumerate(row):
            header = normalize_header(value)
            if header:
                positions[header] = column_index
        if required.issubset(positions):
            return row_number, positions
    raise ValueError(
        f"No encontré encabezados {sorted(required)} en la pestaña {ws.title!r}"
    )


def iter_sheet_records(
    workbook,
    sheet_name: str,
    required_headers: Iterable[str],
    selected_headers: Iterable[str] | None = None,
) -> Iterator[dict[str, Any]]:
    if sheet_name not in workbook.sheetnames:
        raise ValueError(f"Falta la pestaña obligatoria {sheet_name!r}")
    ws = workbook[sheet_name]
    header_row, positions = find_header_row(ws, required_headers)
    selected = list(selected_headers or required_headers)
    normalized_selected = [(header, normalize_header(header)) for header in selected]
    missing = [header for header, norm in normalized_selected if norm not in positions]
    if missing:
        raise ValueError(f"{sheet_name}: faltan columnas {missing}")

    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        record = {
            header: row[positions[norm]] if positions[norm] < len(row) else None
            for header, norm in normalized_selected
        }
        if any(clean_text(value) for value in record.values()):
            yield record


def _squash_header(value: Any) -> str:
    """Colapsa un encabezado a solo letras/números para comparar alias."""
    return re.sub(r"[^A-Z0-9]", "", normalize_header(value))


def iter_schedule_records(workbook) -> Iterator[dict[str, Any]]:
    """Lee la hoja SCHEDULE tolerando alias de encabezado."""
    if "SCHEDULE" not in workbook.sheetnames:
        return
    ws = workbook["SCHEDULE"]
    alias_targets = {
        "WAREHOUSE_ID": "WAREHOUSEID",
        "ORIGEN": "ORIGEN",
        "DAYS": "DAYS",
    }
    optional_aliases = {"STORAGE_TYPE": "STORAGETYPE"}
    header_row: int | None = None
    positions: dict[str, int] = {}
    for row_number, row in enumerate(
        ws.iter_rows(min_row=1, max_row=40, values_only=True), start=1
    ):
        found: dict[str, int] = {}
        for column_index, value in enumerate(row):
            squashed = _squash_header(value)
            for target, alias in alias_targets.items():
                if squashed == alias and target not in found:
                    found[target] = column_index
            if squashed == optional_aliases["STORAGE_TYPE"]:
                found["STORAGE_TYPE"] = column_index
        if set(alias_targets) <= set(found):
            header_row, positions = row_number, found
            break
    if header_row is None:
        raise ValueError(
            "SCHEDULE: no encontré encabezados WAREHOUSE_ID (o 'WAREHOUSE ID'), "
            "ORIGEN y DAYS en las primeras 40 filas"
        )
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        record = {
            "WAREHOUSE_ID": (
                row[positions["WAREHOUSE_ID"]]
                if positions["WAREHOUSE_ID"] < len(row)
                else None
            ),
            "ORIGEN": (
                row[positions["ORIGEN"]] if positions["ORIGEN"] < len(row) else None
            ),
            "DAYS": row[positions["DAYS"]] if positions["DAYS"] < len(row) else None,
            "STORAGE_TYPE": (
                row[positions["STORAGE_TYPE"]]
                if positions.get("STORAGE_TYPE", len(row)) < len(row)
                else None
            ),
        }
        if any(clean_text(value) for value in record.values()):
            yield record


def iter_product_catalog_records(workbook) -> Iterator[dict[str, Any]]:
    """Lee la hoja DATA (catálogo maestro) por SYNC_ID: nombre y categoría para
    reportes.
    """
    if "DATA" not in workbook.sheetnames:
        return
    _, positions = find_header_row(workbook["DATA"], ["SYNC_ID", "PRODUCT_NAME"])
    selected = [
        "SYNC_ID",
        "PRODUCT_NAME",
        "MACROCATEGORY_NAME",
        "CATEGORY_NAME",
        "SUBCATEGORY_NAME",
    ]
    # DATA sustituye a la antigua hoja STORAGE. TEMPERATURE_NAME es la
    # clasificación de ambiente mandante que utiliza el ruteo.
    if normalize_header("TEMPERATURE_NAME") in positions:
        selected.append("TEMPERATURE_NAME")
    yield from iter_sheet_records(
        workbook, "DATA", ["SYNC_ID", "PRODUCT_NAME"], selected
    )


def iter_swa_records(workbook) -> Iterator[dict[str, Any]]:
    """Lee la hoja SWA: SWA país que se gana si la tienda-SKU sale del quiebre."""
    if "SWA" not in workbook.sheetnames:
        return
    yield from iter_sheet_records(
        workbook,
        "SWA",
        ["WAREHOUSE_ID", "PRODUCT_ID", "SWA_POTENTIAL_GAIN_COUNTRY"],
        ["WAREHOUSE_ID", "PRODUCT_ID", "SWA_POTENTIAL_GAIN_COUNTRY"],
    )



def put_unique(
    target: dict[Any, Any],
    key: Any,
    value: Any,
    warnings: list[str],
    label: str,
    conflict_policy: str = "error",
) -> None:
    if key not in target:
        target[key] = value
        return
    previous = target[key]
    if previous == value:
        return
    message = f"{label}: llave {key!r} tiene valores distintos {previous!r} y {value!r}"
    if conflict_policy == "min":
        target[key] = min(previous, value)
        warnings.append(message + f"; se usó el menor: {target[key]!r}")
    elif conflict_policy == "first":
        warnings.append(message + f"; se conservó el primero: {previous!r}")
    else:
        raise ValueError(message)


# RECIBO_DOBLE: solo 444 y 831 manejan Room Temperature y salen en D+1; solo el
# 831 se parte hacia D+2 cuando la tienda lo requiere.
RECIBO_DOBLE_ROOM_TEMP_SOURCES: tuple[int, ...] = (444, 831)
RECIBO_DOBLE_SPLIT_SOURCE = 831
# SOTANO_CEDA: SKUs que en 811 y 834 salen en una TR (Bulk) aparte de la normal.
SOTANO_CEDA_SOURCES: tuple[int, ...] = (811, 834)
SOTANO_CEDA_SUFFIX = "SOTANO"
ROOM_TEMPERATURE = "Room Temperature"
# Marca (interna) de las líneas de Venom que van en el flujo regular.
VENOM_REGULAR_FLOW_COLUMN = "VENOM_REGULAR_FLOW"


def is_separate_venom_line(row: dict[str, Any]) -> bool:
    """Venom es una transferencia aparte (D+4), salvo en el flujo regular."""
    return "VENOM" in str(
        row.get("PLANNING_REASON", "")
    ).upper() and not row.get(VENOM_REGULAR_FLOW_COLUMN)


def read_cap_recibo_sheet(
    worksheet,
    default_store_capacity_m3: float,
    warnings: list[str],
) -> tuple[dict[int, float], dict[int, float]]:
    """Lee CAP_RECIBO: capacidad por tienda y, opcional, el límite por recibo.

    Columnas por encabezado: WH_ID, CAPACIDAD (o CAP, el nombre anterior) y
    LIMITE (opcional). ORIGINAL, DIFERENCIA y cualquier otra se ignoran.

    El LIMITE es el máximo de m³ (pallets) por recibo en D+1 y reemplaza a la
    antigua hoja RECIBO_DOBLE. Solo entran al flujo de recibo doble las tiendas
    con LIMITE menor que su CAPACIDAD; LIMITE vacío o igual a la capacidad
    significa que no pasan por ese flujo. Un LIMITE mayor que la capacidad, o
    cero con capacidad positiva, es un error.

    Devuelve (capacidad por tienda, límite por tienda en recibo doble).
    """
    try:
        header_row, positions = find_header_row(worksheet, ["WH_ID", "CAPACIDAD"])
        capacity_column = positions["CAPACIDAD"]
    except ValueError:
        header_row, positions = find_header_row(worksheet, ["WH_ID", "CAP"])
        capacity_column = positions["CAP"]
    warehouse_column = positions["WH_ID"]
    limit_column = positions.get("LIMITE")

    store_capacity: dict[int, float] = {}
    raw_limits: dict[int, float] = {}
    for row_number, row in enumerate(
        worksheet.iter_rows(min_row=header_row + 1, values_only=True),
        start=header_row + 1,
    ):
        def cell(index: int | None):
            return row[index] if index is not None and index < len(row) else None

        raw_warehouse = cell(warehouse_column)
        raw_capacity = cell(capacity_column)
        raw_limit = cell(limit_column)
        if not any(
            clean_text(value) for value in (raw_warehouse, raw_capacity, raw_limit)
        ):
            continue
        warehouse = to_id(raw_warehouse, "CAP_RECIBO.WH_ID", True)
        if warehouse is None:
            continue
        capacity = to_float(raw_capacity, default_store_capacity_m3)
        if capacity < 0:
            raise ValueError(
                f"CAP_RECIBO: capacidad negativa para warehouse {warehouse}"
            )
        put_unique(
            store_capacity, warehouse, capacity, warnings, "CAP_RECIBO", "min"
        )
        if not clean_text(raw_limit):
            continue
        try:
            limit = float(
                raw_limit
                if isinstance(raw_limit, (int, float))
                else clean_text(raw_limit)
            )
        except (TypeError, ValueError):
            raise ValueError(
                f"CAP_RECIBO fila {row_number}: LIMITE inválido para "
                f"warehouse {warehouse}: {raw_limit!r}"
            ) from None
        if not math.isfinite(limit) or limit < 0:
            raise ValueError(
                f"CAP_RECIBO fila {row_number}: LIMITE inválido para "
                f"warehouse {warehouse}: {raw_limit!r}"
            )
        put_unique(raw_limits, warehouse, limit, warnings, "CAP_RECIBO.LIMITE", "min")

    limits: dict[int, float] = {}
    over_capacity: list[str] = []
    for warehouse, limit in sorted(raw_limits.items()):
        capacity = store_capacity.get(warehouse, default_store_capacity_m3)
        if limit > capacity + 1e-9:
            over_capacity.append(
                f"warehouse {warehouse}: LIMITE {limit:g} > CAPACIDAD {capacity:g}"
            )
        elif abs(limit - capacity) <= 1e-9:
            continue  # límite = capacidad: no hay recibo doble
        elif limit <= 0:
            raise ValueError(
                f"CAP_RECIBO: LIMITE debe ser mayor que 0 cuando la capacidad es "
                f"positiva (warehouse {warehouse}: capacidad {capacity:g})"
            )
        else:
            limits[warehouse] = limit
    if over_capacity:
        raise ValueError(
            "CAP_RECIBO: el LIMITE por recibo no puede superar la CAPACIDAD. "
            + "; ".join(over_capacity)
        )
    return store_capacity, limits


# Zonas PRE MERMA de COPÉRNICO (ZonaPiso): saldo que aún no se descuenta del
# sistema. Se bloquean en cualquier bodega, igual que LOST.
PRE_MERMA_ZONES: tuple[str, ...] = ("MOP", "MOR")


def copernico_is_usable(location: Any, warehouse: int | None = None) -> bool:
    """Replica las fórmulas históricas de ubicación y USABLE?."""
    value = clean_text(location).upper()
    if value.startswith("Z"):
        return True
    if value == "CANCELADOS":
        return False
    if value.startswith("RECIBO_"):
        return True
    # REGEXEXTRACT("(.)(.)(.)(..)(.)(..)") requiere al menos 8 caracteres.
    return len(value) >= 8


def copernico_csv_dialect(header_line: str) -> type[csv.Dialect]:
    """Dialecto de COPÉRNICO: separador detectado en el encabezado (coma, punto y
    coma o tabulador) y comilla doble estándar; nunca la comilla simple."""
    counts = {delimiter: header_line.count(delimiter) for delimiter in (",", ";", "\t")}
    delimiter = max(counts, key=counts.get) if any(counts.values()) else ","
    return type("CopernicoDialect", (csv.excel,), {"delimiter": delimiter})


def load_copernico_unusable_csv(
    paths: Path | Iterable[Path],
) -> tuple[
    dict[tuple[int, int], float],
    dict[tuple[int, int], str],
    dict[str, Any],
]:
    """Resuelve saldo no usable y storage por Bodega + producto."""
    path_list = [paths] if isinstance(paths, Path) else list(paths)
    if not path_list:
        raise ValueError("COPÉRNICO: no se proporcionó ningún archivo CSV")

    header_aliases = {
        "Bodega": {"BODEGA", "WAREHOUSE ID", "WAREHOUSE_ID"},
        "EAN": {"EAN", "PRODUCT ID", "PRODUCT_ID"},
        "Ubicacion": {"UBICACION", "UBICACIÓN", "LOCATION"},
        "Saldo": {"SALDO", "STOCK", "QUANTITY"},
        "ZonaPiso": {"ZONAPISO", "ZONA PISO", "FLOOR ZONE", "FLOOR_ZONE"},
    }

    def normalized_csv_header(value: Any) -> str:
        folded = "".join(
            character
            for character in unicodedata.normalize("NFKD", clean_text(value))
            if not unicodedata.combining(character)
        )
        return re.sub(r"\s+", " ", folded.replace("_", " ")).strip().upper()

    normalized_aliases = {
        canonical: {normalized_csv_header(alias) for alias in aliases}
        for canonical, aliases in header_aliases.items()
    }
    unusable_stock: dict[tuple[int, int], float] = defaultdict(float)
    unusable_by_reason: dict[str, dict[tuple[int, int], float]] = {
        "LOST": defaultdict(float),
        # Zonas PRE MERMA (MOP, MOR): saldo que todavía no se ha descontado
        # del sistema. Se bloquean igual que LOST, pero se identifican aparte.
        "MOP": defaultdict(float),
        "MOR": defaultdict(float),
        "CANCELADOS": defaultdict(float),
        # RECIBO_* ya no es un motivo de exclusión (ver copernico_is_usable)
        # — se quitó esta llave porque nunca vuelve a poblarse.
        "ZONA_856": defaultdict(float),  # BIN/DIF/RC/zona vacía o desconocida
    }
    storage_balances_856: dict[tuple[int, int], dict[str, float]] = defaultdict(
        lambda: defaultdict(float)
    )
    total_rows = 0
    source_rows = 0
    unusable_rows = 0
    warehouse_856_rows = 0
    warehouse_856_ignored_mrm_rows = 0
    warehouse_856_unknown_zone_rows = 0
    warehouse_856_unknown_zones: Counter[str] = Counter()
    lost_zone_rows = 0
    lost_zone_units = 0.0
    lost_zone_warehouses: set[int] = set()
    pre_merma_rows = {zone: 0 for zone in PRE_MERMA_ZONES}
    pre_merma_units = {zone: 0.0 for zone in PRE_MERMA_ZONES}
    pre_merma_warehouses: dict[str, set[int]] = {
        zone: set() for zone in PRE_MERMA_ZONES
    }
    files_processed = 0
    row_count_mismatches: list[dict[str, Any]] = []

    for path in path_list:
        with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as handle:
            # Formato fijo: solo se detecta el separador (en el encabezado). El
            # csv.Sniffer adivinaba la comilla simple como entrecomillado porque
            # las descripciones de producto traen apóstrofes, y eso fusionaba o
            # desalineaba filas sin avisar.
            dialect = copernico_csv_dialect(handle.readline())
            handle.seek(0)
            reader = csv.DictReader(handle, dialect=dialect)
            file_rows = 0
            if reader.fieldnames is None:
                raise ValueError(
                    f"COPÉRNICO ({path.name}): el CSV no contiene encabezados"
                )

            normalized_fields = {
                normalized_csv_header(field_name): field_name
                for field_name in reader.fieldnames
                if clean_text(field_name)
            }
            field_lookup: dict[str, str] = {}
            missing: list[str] = []
            for canonical, aliases in normalized_aliases.items():
                match = next(
                    (
                        normalized_fields[alias]
                        for alias in aliases
                        if alias in normalized_fields
                    ),
                    None,
                )
                if match is None and canonical != "ZonaPiso":
                    missing.append(canonical)
                elif match is not None:
                    field_lookup[canonical] = match
            if missing:
                raise ValueError(
                    f"COPÉRNICO ({path.name}): faltan columnas obligatorias: "
                    + ", ".join(missing)
                )
            # ZonaPiso es opcional para bodegas distintas de 856 (se exige más
            # abajo, por fila, solo cuando la bodega es 856).
            zone_field = field_lookup.get("ZonaPiso")

            for row_number, row in enumerate(reader, start=2):
                total_rows += 1
                file_rows += 1
                warehouse = to_id(
                    row.get(field_lookup["Bodega"]),
                    f"COPÉRNICO ({path.name}) fila {row_number}.Bodega",
                    allow_none=True,
                )
                sku = to_id(
                    row.get(field_lookup["EAN"]),
                    f"COPÉRNICO ({path.name}) fila {row_number}.EAN",
                    allow_none=True,
                )
                if warehouse is None or sku is None:
                    continue
                source_rows += 1
                balance = max(
                    to_float(row.get(field_lookup["Saldo"]), 0.0),
                    0.0,
                )
                floor_zone = (
                    clean_text(row.get(zone_field)).upper() if zone_field else ""
                )

                # ZonaPiso = LOST excluye el saldo sin importar la bodega,
                # igual que CANCELADOS en Ubicacion.
                if floor_zone == "LOST":
                    lost_zone_rows += 1
                    lost_zone_units += balance
                    lost_zone_warehouses.add(warehouse)
                    unusable_rows += 1
                    unusable_stock[(warehouse, sku)] += balance
                    unusable_by_reason["LOST"][(warehouse, sku)] += balance
                    if warehouse == 856:
                        warehouse_856_rows += 1
                    continue

                # ZonaPiso = MOP / MOR: zonas pre merma, aún no descontadas del
                # sistema. Se excluyen en cualquier bodega y se reportan aparte.
                if floor_zone in PRE_MERMA_ZONES:
                    pre_merma_rows[floor_zone] += 1
                    pre_merma_units[floor_zone] += balance
                    pre_merma_warehouses[floor_zone].add(warehouse)
                    unusable_rows += 1
                    unusable_stock[(warehouse, sku)] += balance
                    unusable_by_reason[floor_zone][(warehouse, sku)] += balance
                    if warehouse == 856:
                        warehouse_856_rows += 1
                    continue

                if warehouse == 856:
                    warehouse_856_rows += 1
                    if zone_field is None:
                        raise ValueError(
                            f"COPÉRNICO ({path.name}): contiene filas de Bodega "
                            "856 pero no incluye la columna ZonaPiso"
                        )
                    storage_by_zone = {
                        # 856 migró ambiente de E a D. Se conserva E para
                        # archivos históricos durante la transición.
                        "D": "Room Temperature",
                        "E": "Room Temperature",
                        "RCC": "Freezer",
                        "RR": "Refrigerated",
                    }
                    if floor_zone == "MRM":
                        # Este saldo ya fue descontado en STOCK_DISPONIBLE_FINAL.
                        warehouse_856_ignored_mrm_rows += 1
                        continue
                    if floor_zone in storage_by_zone:
                        storage_balances_856[(warehouse, sku)][
                            storage_by_zone[floor_zone]
                        ] += balance
                        continue

                    # BIN, DIF y RC no son inventario pickeable. Una zona vacía
                    # o desconocida también se excluye de forma conservadora.
                    unusable_rows += 1
                    unusable_stock[(warehouse, sku)] += balance
                    unusable_by_reason["ZONA_856"][(warehouse, sku)] += balance
                    if floor_zone not in {"BIN", "DIF", "RC"}:
                        warehouse_856_unknown_zone_rows += 1
                        warehouse_856_unknown_zones[floor_zone or "<VACIA>"] += 1
                    continue

                if copernico_is_usable(row.get(field_lookup["Ubicacion"]), warehouse):
                    continue
                unusable_rows += 1
                unusable_stock[(warehouse, sku)] += balance
                ubicacion_value = clean_text(
                    row.get(field_lookup["Ubicacion"])
                ).upper()
                if ubicacion_value == "CANCELADOS":
                    unusable_by_reason["CANCELADOS"][(warehouse, sku)] += balance
                else:
                    unusable_by_reason.setdefault(
                        "OTRO_NO_USABLE", defaultdict(float)
                    )[(warehouse, sku)] += balance
        # Verificación: filas leídas vs líneas de datos del archivo. Si no
        # coinciden, el CSV se leyó mal (comillas sin cerrar, saltos de línea
        # dentro de una celda) y el descuento por ubicación y el storage del
        # 856 pueden estar incompletos.
        with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as handle:
            physical_rows = max(
                sum(1 for line in handle if line.strip(" \r\n\t")) - 1, 0
            )
        if physical_rows != file_rows:
            row_count_mismatches.append(
                {"file": path.name, "read": file_rows, "lines": physical_rows}
            )
        files_processed += 1

    storage_overrides: dict[tuple[int, int], str] = {}
    storage_conflicts: list[dict[str, Any]] = []
    for key, balances in sorted(storage_balances_856.items()):
        selected_storage = sorted(
            balances,
            key=lambda storage: (-balances[storage], storage),
        )[0]
        storage_overrides[key] = selected_storage
        positive_environments = {
            storage: quantity
            for storage, quantity in balances.items()
            if quantity > 0
        }
        if len(positive_environments) > 1:
            storage_conflicts.append(
                {
                    "warehouse": key[0],
                    "sku": key[1],
                    "selected_storage": selected_storage,
                    "balances": dict(sorted(positive_environments.items())),
                }
            )

    warehouses = sorted({warehouse for warehouse, _ in unusable_stock})
    summary = {
        "files_processed": files_processed,
        "total_rows": total_rows,
        "source_rows": source_rows,
        "unusable_rows": unusable_rows,
        "unusable_warehouse_skus": len(unusable_stock),
        "unusable_warehouses": warehouses,
        "unusable_units": sum(unusable_stock.values()),
        "row_count_mismatches": row_count_mismatches,
        "storage_overrides_856": len(storage_overrides),
        "storage_conflicts_856": storage_conflicts,
        "warehouse_856_rows": warehouse_856_rows,
        "warehouse_856_ignored_mrm_rows": warehouse_856_ignored_mrm_rows,
        "warehouse_856_unknown_zone_rows": warehouse_856_unknown_zone_rows,
        "warehouse_856_unknown_zones": dict(warehouse_856_unknown_zones),
        "lost_zone_rows": lost_zone_rows,
        "lost_zone_units": lost_zone_units,
        "lost_zone_warehouses": sorted(lost_zone_warehouses),
        "pre_merma_rows": dict(pre_merma_rows),
        "pre_merma_units": dict(pre_merma_units),
        "pre_merma_warehouses": {
            zone: sorted(items) for zone, items in pre_merma_warehouses.items()
        },
        # Saldo no usable, desglosado por motivo específico — para el
        # breakdown detallado ("CORTE POR COPÉRNICO LOST/CANCELADOS/RECIBO").
        "unusable_by_reason": {
            reason: dict(by_key) for reason, by_key in unusable_by_reason.items()
        },
    }
    return dict(unusable_stock), storage_overrides, summary


@dataclass
class Catalogs:
    volume_m3: dict[int, float]
    blocked_products: set[int]
    route_cost_blocks: set[tuple[int, int]]
    store_priority: dict[int, int]
    # Clasificación referencial por (warehouse origen, SKU).
    high_value: dict[tuple[int, int], str]
    rackeados_444: set[int]
    store_capacity: dict[int, float]
    copernico_unusable_444: dict[int, float]
    unavailable_stock: dict[tuple[int, int], float]
    stock_base: dict[tuple[int, int], float]
    golden_infaltables: set[tuple[int, str]]
    stores: dict[int, dict[str, str]]
    storage: dict[int, str]
    warnings: list[str]
    storage_override_by_origin: dict[tuple[int, int], str] = field(
        default_factory=dict
    )
    origin_storage_override_enabled: bool = False
    copernico_unusable_by_warehouse: dict[tuple[int, int], float] = field(
        default_factory=dict
    )
    copernico_storage_by_warehouse: dict[tuple[int, int], str] = field(
        default_factory=dict
    )
    kvi_products: set[tuple[int, int]] = field(default_factory=set)
    excluded_products: set[int] = field(default_factory=set)
    infaltable_products: set[tuple[int, int]] = field(default_factory=set)
    golden_products: set[tuple[int, int]] = field(default_factory=set)
    anchor_products: set[tuple[int, int]] = field(default_factory=set)
    owner_stock: dict[tuple[int, int, str], int] = field(default_factory=dict)
    # SCHEDULE: (WAREHOUSE_ID destino, ORIGEN) -> días permitidos normalizados.
    schedule_days: dict[tuple[int, int], frozenset[str]] = field(
        default_factory=dict
    )
    # SCHEDULE con STORAGE_TYPE: (destino, origen, storage_type) -> días.
    schedule_days_by_storage: dict[tuple[int, int, str], frozenset[str]] = field(
        default_factory=dict
    )
    # Restricción manual temporal de CODEC: {tienda destino -> storages que
    # no puede recibir}. Aplica a todos los engines.
    blocked_storages_by_destination: dict[int, frozenset[str]] = field(
        default_factory=dict
    )
    # Toggle de CODEC "Bloquear envíos fuera de frecuencia". Apagado por
    # default para no alterar corridas existentes.
    schedule_block_enabled: bool = False
    # Toggle de CODEC para el bloqueo regional explícito (hoja
    # BLOQUEOS_FORANEAS, CDMX→GDL/MTY).
    regional_block_enabled: bool = True
    # Día de hoy normalizado igual que SCHEDULE.DAYS (p. ej. LUNES).
    run_weekday_norm: str = ""
    # Saldo no usable de COPÉRNICO por motivo específico: "LOST", "MOP", "MOR",
    # "CANCELADOS",
    # "ZONA_856", "OTRO_NO_USABLE" -> {(warehouse, sku): unidades}.
    copernico_unusable_by_reason: dict[str, dict[tuple[int, int], float]] = field(
        default_factory=dict
    )
    # SKUs de la hoja BLOQUEOS (columna PRODUCT_ID) que nunca se envían a
    # ningún lugar, mantenidos directamente por negocio en DATA_TRANSFERS.
    globally_blocked_skus: set[int] = field(default_factory=set)
    # RECIBO_DOBLE: tienda -> máximo de m³ (pallets) por transferencia en D+1.
    # Solo las tiendas listadas pasan por la partición del 831 a D+2.
    recibo_doble: dict[int, float] = field(default_factory=dict)
    # SOTANO_CEDA (hoja opcional, columna PRODUCT_ID): en 811 y 834 estos SKUs
    # salen en un Bulk separado del normal.
    sotano_ceda_skus: set[int] = field(default_factory=set)
    # FARMA bloquea únicamente una combinación destino-SKU. La hoja viene de
    # IMPORTRANGE y puede no estar disponible temporalmente (#REF! en A2).
    farma_block_pairs: set[tuple[int, int]] = field(default_factory=set)
    # PILOTO contiene tiendas cuyo máximo absoluto es la recomendación de
    # Fountain9. Naked sí puede ejecutar esa recomendación; ningún engine
    # posterior puede generar volumen adicional para estos destinos.
    pilot_store_ids: set[int] = field(default_factory=set)
    # Catálogo maestro de producto (hoja DATA), por SYNC_ID -> nombre y
    # categoría.
    product_catalog: dict[int, dict[str, str]] = field(default_factory=dict)
    # STOCK.INCOMING_TR (opcional): unidades en tránsito hacia (warehouse,
    # sku).
    incoming_stock: dict[tuple[int, int], float] = field(default_factory=dict)
    # Sales Weighted Availability: cuánto SWA país se ganaría si esta
    # tienda-SKU sale del quiebre (hoja SWA, SWA_POTENTIAL_GAIN_COUNTRY).
    swa_potential_gain: dict[tuple[int, int], float] = field(default_factory=dict)


def load_catalogs(
    path: Path,
    config: Config,
    *,
    copernico_csv_path: Path | Iterable[Path] | None = None,
) -> Catalogs:
    warnings: list[str] = []
    copernico_paths: list[Path] = (
        [copernico_csv_path]
        if isinstance(copernico_csv_path, Path)
        else list(copernico_csv_path or [])
    )
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        volume_m3: dict[int, float] = {}
        for row in iter_sheet_records(
            workbook, "VOLUMETRIA", ["SKU", "PALLETS"]
        ):
            sku = to_id(row["SKU"], "VOLUMETRIA.SKU", allow_none=True)
            if sku is None:
                continue
            volume = to_float(row["PALLETS"], config.default_m3_per_unit)
            if volume <= 0:
                warnings.append(
                    f"VOLUMETRIA: SKU {sku} tiene volumen {volume}; se usó default "
                    f"{config.default_m3_per_unit}"
                )
                volume = config.default_m3_per_unit
            put_unique(volume_m3, sku, volume, warnings, "VOLUMETRIA", "first")

        blocked_products = {
            to_id(row["SKU"], "BLOQUEOS_FORANEAS.SKU")
            for row in iter_sheet_records(workbook, "BLOQUEOS_FORANEAS", ["SKU"])
        }

        # Lista de exclusión global mantenida directamente por negocio en
        # DATA_TRANSFERS: cualquier SKU aquí nunca se envía a ningún lugar, en
        # ningún engine.
        globally_blocked_skus = {
            to_id(row["PRODUCT_ID"], "BLOQUEOS.PRODUCT_ID", True)
            for row in iter_sheet_records(workbook, "BLOQUEOS", ["PRODUCT_ID"])
        }
        globally_blocked_skus.discard(None)

        # FARMA ahora se publica por Aleph. Se lee con el mismo detector de
        # encabezados que las demás hojas Aleph (la cabecera puede estar debajo
        # de los metadatos de la consulta).
        farma_block_pairs: set[tuple[int, int]] = set()
        for row in iter_sheet_records(
            workbook, "FARMA", ["WAREHOUSE_ID", "PRODUCT_ID"]
        ):
            destination = to_id(row["WAREHOUSE_ID"], "FARMA.WAREHOUSE_ID", True)
            sku = to_id(row["PRODUCT_ID"], "FARMA.PRODUCT_ID", True)
            if destination is not None and sku is not None:
                farma_block_pairs.add((destination, sku))

        route_cost_blocks: set[tuple[int, int]] = set()
        for row in iter_sheet_records(
            workbook, "RUTA_COSTOS", ["Destination", "Catalog ID"]
        ):
            destination = to_id(row["Destination"], "RUTA_COSTOS.Destination", True)
            sku = to_id(row["Catalog ID"], "RUTA_COSTOS.Catalog ID", True)
            if destination is not None and sku is not None:
                route_cost_blocks.add((destination, sku))

        store_priority: dict[int, int] = {}
        for row in iter_sheet_records(
            workbook, "PRIORIDAD", ["WAREHOUSE_ID", "PRIORIDAD"]
        ):
            warehouse = to_id(row["WAREHOUSE_ID"], "PRIORIDAD.WAREHOUSE_ID", True)
            if warehouse is None:
                continue
            priority = int(round(to_float(row["PRIORIDAD"], 100)))
            put_unique(store_priority, warehouse, priority, warnings, "PRIORIDAD", "min")

        high_value: dict[tuple[int, int], str] = {}
        for source, sheet_name in ((444, "444_HV"), (831, "831_HV")):
            for row in iter_sheet_records(
                workbook,
                sheet_name,
                ["EAN", "Category"],
            ):
                # En estas hojas EAN representa PRODUCT_ID.
                sku = to_id(row["EAN"], f"{sheet_name}.EAN", True)
                if sku is not None:
                    category = clean_text(row["Category"]) or "HV"
                    put_unique(
                        high_value,
                        (source, sku),
                        category,
                        warnings,
                        sheet_name,
                        "first",
                    )

        # Se conserva el soporte para una futura reactivación, pero esta hoja ya
        # no es obligatoria ni participa mientras no exista y no se habilite.
        storage_override_by_origin: dict[tuple[int, int], str] = {}
        if "OVER_ORIGEN_STORAGE" in workbook.sheetnames:
            for row in iter_sheet_records(
                workbook,
                "OVER_ORIGEN_STORAGE",
                ["WAREHOUSE_ID", "PRODUCT_ID", "STORAGE_TYPE"],
            ):
                source = to_id(
                    row["WAREHOUSE_ID"],
                    "OVER_ORIGEN_STORAGE.WAREHOUSE_ID",
                    True,
                )
                sku = to_id(
                    row["PRODUCT_ID"],
                    "OVER_ORIGEN_STORAGE.PRODUCT_ID",
                    True,
                )
                storage_type = clean_text(row["STORAGE_TYPE"])
                if source is not None and sku is not None and storage_type:
                    put_unique(
                        storage_override_by_origin,
                        (source, sku),
                        storage_type,
                        warnings,
                        "OVER_ORIGEN_STORAGE",
                        "first",
                    )

        rackeados_444: set[int] = set()
        for row in iter_sheet_records(workbook, "RACKEADOS", ["WHS", "SYNC"]):
            warehouse = to_id(row["WHS"], "RACKEADOS.WHS", True)
            sku = to_id(row["SYNC"], "RACKEADOS.SYNC", True)
            if warehouse == 444 and sku is not None:
                rackeados_444.add(sku)

        if "CAP_RECIBO" not in workbook.sheetnames:
            raise ValueError("Falta la pestaña obligatoria 'CAP_RECIBO'")
        # CAP_RECIBO trae la capacidad y, en LIMITE, el máximo por recibo que
        # antes vivía en la hoja RECIBO_DOBLE (esa hoja ya no se lee).
        store_capacity, recibo_doble = read_cap_recibo_sheet(
            workbook["CAP_RECIBO"],
            config.default_store_capacity_m3,
            warnings,
        )

        sotano_ceda_skus: set[int] = set()
        if "SOTANO_CEDA" in workbook.sheetnames:
            sotano_ceda_skus = {
                to_id(row["PRODUCT_ID"], "SOTANO_CEDA.PRODUCT_ID", True)
                for row in iter_sheet_records(
                    workbook, "SOTANO_CEDA", ["PRODUCT_ID"]
                )
            }
            sotano_ceda_skus.discard(None)

        if copernico_paths:
            (
                copernico_unusable_by_warehouse,
                copernico_storage_by_warehouse,
                copernico_summary,
            ) = (
                load_copernico_unusable_csv(copernico_paths)
            )
            copernico_unusable_by_reason = copernico_summary.get(
                "unusable_by_reason", {}
            )
            copernico_unusable_444 = {
                sku: quantity
                for (warehouse, sku), quantity in (
                    copernico_unusable_by_warehouse.items()
                )
                if warehouse == 444
            }
            warehouse_text = ", ".join(
                map(str, copernico_summary["unusable_warehouses"])
            ) or "sin bodegas con saldo no usable"
            files_text = (
                f"{copernico_summary['files_processed']:,} archivo(s), "
                if copernico_summary.get("files_processed", 1) != 1
                else ""
            )
            warnings.append(
                "COPÉRNICO CSV: se procesaron "
                f"{files_text}"
                f"{copernico_summary['total_rows']:,} filas; "
                f"{copernico_summary['unusable_rows']:,} ubicaciones no usables de "
                f"{copernico_summary['unusable_warehouse_skus']:,} combinaciones "
                f"bodega-SKU descontaron "
                f"{copernico_summary['unusable_units']:,.0f} unidades. "
                f"Bodegas afectadas: {warehouse_text}. "
                f"Overrides de storage 856: "
                f"{copernico_summary['storage_overrides_856']:,}."
            )
            for mismatch in copernico_summary["row_count_mismatches"]:
                warnings.append(
                    f"COPÉRNICO {mismatch['file']}: se leyeron {mismatch['read']:,} "
                    f"filas pero el archivo tiene {mismatch['lines']:,} líneas de "
                    "datos. Revisa comillas o saltos de línea dentro de las celdas: "
                    "el descuento por ubicación y el storage del 856 podrían estar "
                    "incompletos."
                )
            if copernico_summary["warehouse_856_unknown_zone_rows"]:
                warnings.append(
                    "COPÉRNICO 856: se excluyeron "
                    f"{copernico_summary['warehouse_856_unknown_zone_rows']:,} "
                    "filas con ZonaPiso vacía o desconocida. Valores: "
                    + ", ".join(
                        f"{zone} ({count:,})"
                        for zone, count in sorted(
                            copernico_summary["warehouse_856_unknown_zones"].items()
                        )
                    )
                    + "."
                )
            if copernico_summary["lost_zone_rows"]:
                lost_warehouse_text = ", ".join(
                    map(str, copernico_summary["lost_zone_warehouses"])
                ) or "sin bodegas"
                warnings.append(
                    "COPÉRNICO CSV: se excluyeron "
                    f"{copernico_summary['lost_zone_rows']:,} filas con "
                    f"ZonaPiso = LOST ({copernico_summary['lost_zone_units']:,.0f} "
                    f"unidades) sin importar la bodega. Bodegas afectadas: "
                    f"{lost_warehouse_text}."
                )
            for pre_merma_zone in PRE_MERMA_ZONES:
                if not copernico_summary["pre_merma_rows"].get(pre_merma_zone):
                    continue
                pre_merma_warehouse_text = ", ".join(
                    map(
                        str,
                        copernico_summary["pre_merma_warehouses"][pre_merma_zone],
                    )
                ) or "sin bodegas"
                warnings.append(
                    "COPÉRNICO CSV: se excluyeron "
                    f"{copernico_summary['pre_merma_rows'][pre_merma_zone]:,} filas "
                    f"de zona PRE MERMA {pre_merma_zone} "
                    f"({copernico_summary['pre_merma_units'][pre_merma_zone]:,.0f} "
                    "unidades aún no descontadas del sistema) sin importar la "
                    f"bodega. Bodegas afectadas: {pre_merma_warehouse_text}."
                )
            if copernico_summary["storage_conflicts_856"]:
                warnings.append(
                    "COPÉRNICO 856: "
                    f"{len(copernico_summary['storage_conflicts_856']):,} SKUs "
                    "aparecieron con saldo usable en más de un ambiente; se usó "
                    "el ambiente con mayor saldo."
                )
        else:
            # COPÉRNICO es un insumo opcional cargado por el usuario. Si no se
            # proporciona, no se descuenta inventario por ubicaciones no pickeables
            # y la hoja histórica COPERNICO de DATA_TRANSFERS no participa.
            copernico_unusable_444 = {}
            copernico_unusable_by_warehouse = {}
            copernico_storage_by_warehouse = {}
            copernico_unusable_by_reason = {}

        unavailable_stock: dict[tuple[int, int], float] = defaultdict(float)
        for row in iter_sheet_records(
            workbook,
            "NO_DISPONIBLE",
            ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK"],
        ):
            warehouse = to_id(row["WAREHOUSE_ID"], "NO_DISPONIBLE.WAREHOUSE_ID", True)
            sku = to_id(row["PRODUCT_ID"], "NO_DISPONIBLE.PRODUCT_ID", True)
            if warehouse is not None and sku is not None:
                unavailable_stock[(warehouse, sku)] += max(to_float(row["STOCK"]), 0.0)

        stock_required = ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK_DISPONIBLE_FINAL"]
        _, stock_header_positions = find_header_row(workbook["STOCK"], stock_required)
        # El nombre real en DATA_TRANSFERS es INCOMING_TR (transferencias en
        # camino); INCOMING se conserva como alias por compatibilidad.
        incoming_column = next(
            (
                alias
                for alias in STOCK_INCOMING_COLUMN_ALIASES
                if normalize_header(alias) in stock_header_positions
            ),
            None,
        )
        has_incoming_column = incoming_column is not None
        stock_selected = list(stock_required)
        if has_incoming_column:
            stock_selected.append(incoming_column)
        has_owner_column = normalize_header("OWNER_NAME") in stock_header_positions
        if has_owner_column:
            stock_selected.append("OWNER_NAME")

        stock_base: dict[tuple[int, int], float] = {}
        incoming_stock: dict[tuple[int, int], float] = defaultdict(float)
        owner_stock: dict[tuple[int, int, str], int] = defaultdict(int)
        for row in iter_sheet_records(
            workbook, "STOCK", stock_required, stock_selected
        ):
            warehouse = to_id(row["WAREHOUSE_ID"], "STOCK.WAREHOUSE_ID", True)
            sku = to_id(row["PRODUCT_ID"], "STOCK.PRODUCT_ID", True)
            if warehouse is None or sku is None:
                continue
            stock = max(to_float(row["STOCK_DISPONIBLE_FINAL"]), 0.0)
            put_unique(stock_base, (warehouse, sku), stock, warnings, "STOCK", "min")
            if has_incoming_column:
                incoming_stock[(warehouse, sku)] += max(
                    to_float(row.get(incoming_column)), 0.0
                )
            owner = normalize_header(row.get("OWNER_NAME"))
            quantity = int(
                math.floor(
                    max(to_float(row["STOCK_DISPONIBLE_FINAL"], 0.0), 0.0)
                    + 1e-9
                )
            )
            if (
                warehouse in OWNER_SPLIT_SOURCES
                and sku is not None
                and owner
                and quantity > 0
            ):
                owner_stock[(warehouse, sku, owner)] += quantity

        # Campo legado conservado vacío para compatibilidad de objetos Catalogs.
        golden_infaltables: set[tuple[int, str]] = set()
        infaltable_products: set[tuple[int, int]] = set()
        golden_products: set[tuple[int, int]] = set()
        anchor_products: set[tuple[int, int]] = set()
        for row in iter_sheet_records(
            workbook,
            "GOLDEN_INFALTABLES_ANCHOR",
            [
                "WAREHOUSE_ID",
                "PRODUCT_ID_SYNC",
                "IS_INFALTABLE",
                "IS_GOLDEN",
                "IS_ANCHOR",
            ],
        ):
            destination = to_id(
                row["WAREHOUSE_ID"],
                "GOLDEN_INFALTABLES_ANCHOR.WAREHOUSE_ID",
                True,
            )
            sku = to_id(
                row["PRODUCT_ID_SYNC"],
                "GOLDEN_INFALTABLES_ANCHOR.PRODUCT_ID_SYNC",
                True,
            )
            if destination is None or sku is None:
                continue

            def active_flag(value: Any) -> bool:
                return clean_text(value).upper() in {
                    "1", "TRUE", "VERDADERO", "YES", "SI", "SÍ", "Y",
                }

            key = (destination, sku)
            if active_flag(row["IS_INFALTABLE"]):
                infaltable_products.add(key)
            if active_flag(row["IS_GOLDEN"]):
                golden_products.add(key)
            if active_flag(row["IS_ANCHOR"]):
                anchor_products.add(key)

        kvi_products: set[tuple[int, int]] = set()
        for row in iter_sheet_records(
            workbook,
            "KVI",
            ["WAREHOUSE_ID", "PRODUCT_ID", "KVI"],
        ):
            warehouse = to_id(row["WAREHOUSE_ID"], "KVI.WAREHOUSE_ID", True)
            sku = to_id(row["PRODUCT_ID"], "KVI.PRODUCT_ID", True)
            kvi_flag = clean_text(row["KVI"]).upper()
            is_kvi = kvi_flag not in {"0", "FALSE", "FALSO", "NO", "N"}
            if warehouse is not None and sku is not None and is_kvi:
                kvi_products.add((warehouse, sku))

        stores: dict[int, dict[str, str]] = {}
        for row in iter_sheet_records(
            workbook,
            "TIENDA",
            ["CITY", "WAREHOUSE_ID", "WAREHOUSE_NAME"],
        ):
            warehouse = to_id(row["WAREHOUSE_ID"], "TIENDA.WAREHOUSE_ID", True)
            if warehouse is None:
                continue
            value = {
                "city": clean_text(row["CITY"]),
                "city_norm": normalize_city(row["CITY"]),
                "warehouse_name": clean_text(row["WAREHOUSE_NAME"]),
            }
            put_unique(stores, warehouse, value, warnings, "TIENDA", "error")

        # PILOTO es deliberadamente una lista de una sola columna. Se acepta
        # WAREHOUSE_ID (formato operativo esperado) y, como respaldo, el
        # nombre de tienda para que una edición manual no abra la puerta a un
        # envío equivocado. Valores desconocidos quedan advertidos y no se
        # aplican como piloto.
        pilot_store_ids: set[int] = set()
        if "PILOTO" in workbook.sheetnames:
            pilot_sheet = workbook["PILOTO"]
            stores_by_name = {
                normalize_header(info.get("warehouse_name", "")): warehouse
                for warehouse, info in stores.items()
                if normalize_header(info.get("warehouse_name", ""))
            }
            for row_number, values in enumerate(
                pilot_sheet.iter_rows(min_row=2, max_col=1, values_only=True),
                start=2,
            ):
                raw_value = values[0] if values else None
                if not clean_text(raw_value):
                    continue
                try:
                    destination = to_id(raw_value, f"PILOTO fila {row_number}", True)
                except ValueError:
                    destination = stores_by_name.get(normalize_header(raw_value))
                if destination is None or destination not in stores:
                    warnings.append(
                        f"PILOTO fila {row_number}: tienda {raw_value!r} no existe en TIENDA; se ignoró."
                    )
                    continue
                pilot_store_ids.add(destination)

        # Cada par destino-origen de SCHEDULE es independiente y opcional; la
        # ausencia de la hoja en sí no bloquea la carga (ver iter_schedule_records).
        schedule_days: dict[tuple[int, int], frozenset[str]] = {}
        schedule_days_by_storage: dict[tuple[int, int, str], frozenset[str]] = {}
        for row in iter_schedule_records(workbook):
            destination = to_id(row["WAREHOUSE_ID"], "SCHEDULE.WAREHOUSE_ID", True)
            origin = to_id(row["ORIGEN"], "SCHEDULE.ORIGEN", True)
            if destination is None or origin is None:
                continue
            days_raw = clean_text(row["DAYS"])
            if not days_raw:
                continue
            days_set = frozenset(
                token
                for token in (
                    normalize_weekday(part) for part in days_raw.split(",")
                )
                if token
            )
            if not days_set:
                continue
            key = (destination, origin)
            storage_type = clean_text(row.get("STORAGE_TYPE"))
            if storage_type:
                typed_key = (destination, origin, storage_type.casefold())
                schedule_days_by_storage[typed_key] = (
                    schedule_days_by_storage.get(typed_key, frozenset()) | days_set
                )
                # The generic map is also maintained as a union so the store
                # universe can still be built before a SKU is known.
                schedule_days[key] = schedule_days.get(key, frozenset()) | days_set
            elif key in schedule_days and schedule_days[key] != days_set:
                warnings.append(
                    f"SCHEDULE: WAREHOUSE_ID {destination} + ORIGEN {origin} "
                    "aparece más de una vez con días distintos; se combinaron "
                    "todos los días indicados en sus filas."
                )
                schedule_days[key] = schedule_days[key] | days_set
            else:
                schedule_days[key] = days_set

        # Catálogo maestro de producto (hoja DATA): nombre y categoría por
        # SYNC_ID, solo para reportes — nunca participa en asignación.
        product_catalog: dict[int, dict[str, str]] = {}
        storage: dict[int, str] = {}
        for row in iter_product_catalog_records(workbook):
            sku = to_id(row["SYNC_ID"], "DATA.SYNC_ID", True)
            if sku is None:
                continue
            info = {
                "PRODUCT_NAME": clean_text(row.get("PRODUCT_NAME")),
                "MACROCATEGORY_NAME": clean_text(row.get("MACROCATEGORY_NAME")),
                "CATEGORY_NAME": clean_text(row.get("CATEGORY_NAME")),
                "SUBCATEGORY_NAME": clean_text(row.get("SUBCATEGORY_NAME")),
            }
            if sku in product_catalog:
                if product_catalog[sku] != info and len(warnings) < 200:
                    warnings.append(
                        f"DATA: SYNC_ID {sku} aparece más de una vez con "
                        "datos distintos; se conservó la primera fila."
                    )
                continue
            product_catalog[sku] = info
            storage[sku] = clean_text(row.get("TEMPERATURE_NAME")) or "UNKNOWN"

        swa_potential_gain: dict[tuple[int, int], float] = {}
        for row in iter_swa_records(workbook):
            swa_warehouse = to_id(row["WAREHOUSE_ID"], "SWA.WAREHOUSE_ID", True)
            swa_sku = to_id(row["PRODUCT_ID"], "SWA.PRODUCT_ID", True)
            if swa_warehouse is None or swa_sku is None:
                continue
            swa_value = to_float(row.get("SWA_POTENTIAL_GAIN_COUNTRY"))
            swa_key = (swa_warehouse, swa_sku)
            if swa_key in swa_potential_gain:
                # Misma tienda-SKU repetida: se conserva el mayor, nunca se
                # suma (el valor representa un porcentaje de ganancia, no
                # una cantidad acumulable).
                swa_potential_gain[swa_key] = max(
                    swa_potential_gain[swa_key], swa_value
                )
            else:
                swa_potential_gain[swa_key] = swa_value
    finally:
        workbook.close()

    run_weekday_norm = SPANISH_WEEKDAYS_BY_INDEX[
        datetime.now(ZoneInfo(config.timezone)).date().weekday()
    ]

    for origin in config.origin_warehouses:
        if origin not in stores:
            raise ValueError(
                f"El origen {origin} no existe en TIENDA; no puedo evaluar bloqueos regionales"
            )

        return Catalogs(
        volume_m3=volume_m3,
        blocked_products=blocked_products,
        route_cost_blocks=route_cost_blocks,
        store_priority=store_priority,
        high_value=high_value,
        rackeados_444=rackeados_444,
        store_capacity=store_capacity,
        copernico_unusable_444=dict(copernico_unusable_444),
        unavailable_stock=dict(unavailable_stock),
        stock_base=stock_base,
        golden_infaltables=golden_infaltables,
        stores=stores,
        storage=storage,
        warnings=warnings,
        copernico_unusable_by_warehouse=dict(
            copernico_unusable_by_warehouse
        ),
        copernico_storage_by_warehouse=dict(
            copernico_storage_by_warehouse
        ),
        kvi_products=kvi_products,
        storage_override_by_origin=storage_override_by_origin,
        infaltable_products=infaltable_products,
        golden_products=golden_products,
        anchor_products=anchor_products,
        owner_stock=dict(owner_stock),
            schedule_days=schedule_days,
            schedule_days_by_storage=schedule_days_by_storage,
        run_weekday_norm=run_weekday_norm,
        copernico_unusable_by_reason=copernico_unusable_by_reason,
        globally_blocked_skus=globally_blocked_skus,
        recibo_doble=recibo_doble,
        sotano_ceda_skus=sotano_ceda_skus,
        farma_block_pairs=farma_block_pairs,
        pilot_store_ids=pilot_store_ids,
        product_catalog=product_catalog,
        swa_potential_gain=swa_potential_gain,
        incoming_stock=dict(incoming_stock),
    )


def source_value_category(catalogs: Catalogs, source: int, sku: int) -> str:
    """Devuelve la categoría de valor aplicable al origen real de la línea."""
    return catalogs.high_value.get((source, sku), "REGULAR")


def source_storage_type(catalogs: Catalogs, source: int, sku: int) -> str:
    """Resuelve STORAGE por origen cuando el override está habilitado.

    444 y 831 son CEDIS de ambiente para fines operativos: cualquier SKU que
    salga de ellos se publica y agenda como ``Room Temperature``. Esto se
    evalúa antes de overrides de COPÉRNICO o de catálogo.
    """
    if source in {444, 831}:
        return "Room Temperature"
    copernico_storage = clean_text(
        catalogs.copernico_storage_by_warehouse.get((source, sku))
    )
    if copernico_storage:
        return copernico_storage
    if catalogs.origin_storage_override_enabled:
        override = clean_text(
            catalogs.storage_override_by_origin.get((source, sku))
        )
        if override:
            return override
    storage_type = clean_text(catalogs.storage.get(sku))
    if not storage_type or storage_type.upper() in {"UNKNOWN", "N/A", "NULL"}:
        return "Room Temperature"
    return storage_type


def product_priority_profile(
    catalogs: Catalogs,
    destination: int,
    sku: int,
) -> dict[str, Any]:
    """Clasifica tienda-SKU con jerarquía INFALTABLE > GOLDEN > ANCHOR."""
    key = (destination, sku)
    is_infaltable = key in catalogs.infaltable_products
    is_golden = key in catalogs.golden_products
    is_anchor = key in catalogs.anchor_products
    if is_infaltable:
        product_type, rank = "INFALTABLE", 0
    elif is_golden:
        product_type, rank = "GOLDEN", 1
    elif is_anchor:
        product_type, rank = "ANCHOR", 2
    elif key in catalogs.kvi_products:
        product_type, rank = "KVI", 3
    else:
        product_type, rank = "REGULAR", 4
    return {
        "is_infaltable": is_infaltable,
        "is_golden": is_golden,
        "is_anchor": is_anchor,
        "is_kvi": key in catalogs.kvi_products,
        "type": product_type,
        "rank": rank,
    }


def allocation_value_summary(
    catalogs: Catalogs,
    allocations: Iterable[tuple[int, int]],
    sku: int,
) -> str:
    """Resume VALUE en una fila de reporte que puede utilizar varios orígenes."""
    used_sources = [source for source, quantity in allocations if quantity > 0]
    if not used_sources:
        return "REGULAR"
    values = [source_value_category(catalogs, source, sku) for source in used_sources]
    if len(set(values)) == 1:
        return values[0]
    return " | ".join(
        f"{source}:{source_value_category(catalogs, source, sku)}"
        for source in used_sources
    )


def allocation_storage_summary(
    catalogs: Catalogs,
    allocations: Iterable[tuple[int, int]],
    sku: int,
    fallback_sources: Iterable[int] = (),
) -> str:
    """Resume STORAGE para un caso atendido desde uno o varios orígenes.

    Sin unidades asignadas, ``fallback_sources`` (los orígenes de la corrida)
    permite que la zona de COPÉRNICO también mande en el reporte."""
    used_sources = [source for source, quantity in allocations if quantity > 0]
    if not used_sources:
        for source in fallback_sources:
            if clean_text(catalogs.copernico_storage_by_warehouse.get((source, sku))):
                return source_storage_type(catalogs, source, sku)
        return source_storage_type(catalogs, 0, sku)
    values = [source_storage_type(catalogs, source, sku) for source in used_sources]
    if len(set(values)) == 1:
        return values[0]
    return " | ".join(
        f"{source}:{source_storage_type(catalogs, source, sku)}"
        for source in used_sources
    )


def detect_fountain9_store_outliers(
    consolidated: dict[tuple[int, int], dict[str, Any]],
    catalogs: Catalogs,
) -> dict[str, Any]:
    """Deprecado: detección de tiendas con cobertura F9 anómala (eliminada); stub inerte."""
    return {
        "enabled": False,
        "stores_evaluated": 0,
        "median_lines": 0.0,
        "threshold": 0,
        "store_ids": [],
        "stores": [],
        "details": [],
        "stores_excluded": 0,
        "requirements_excluded": 0,
    }


# ---- Lectura y preparación del requerimiento diario --------------------

PLAN_REQUIRED_COLUMNS = [
    "Warehouseid",
    "SKU ID",
    "Current Inventory",
    "Predicted Demand for selected duration",
    "Predicted Opening Inventory",
    "Replenishment Quantity for Plan Duration (MOV)",
]


@dataclass
class PlanReadResult:
    rows: list[dict[str, Any]]
    warnings: list[str]
    input_row_count: int
    duplicate_row_count: int
    duplicate_key_count: int
    conflicting_duplicate_key_count: int


def duplicate_selection_score(row: dict[str, Any], config: Config) -> tuple[Any, ...]:
    """Escoge la versión más exigente sin sumar dos veces el mismo requerimiento."""
    target, _ = calculate_target_quantity(row, config)
    shortfall = row["PREDICTED_DEMAND"] - row["PREDICTED_OPENING_INVENTORY"]
    return (
        target,
        row["MOV_ORIGINAL"],
        shortfall,
        row["PREDICTED_DEMAND"],
        -row["PREDICTED_OPENING_INVENTORY"],
        -row["INPUT_ROW"],
    )


def read_plan_csv(path: Path, config: Config) -> PlanReadResult:
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as handle:
        sample = handle.read(8192)
        handle.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        reader = csv.DictReader(handle, dialect=dialect)
        if reader.fieldnames is None:
            raise ValueError("El CSV diario no contiene encabezados")
        field_lookup = {normalize_header(name): name for name in reader.fieldnames}
        missing = [
            name for name in PLAN_REQUIRED_COLUMNS if normalize_header(name) not in field_lookup
        ]
        if missing:
            raise ValueError(f"El CSV diario no contiene las columnas obligatorias: {missing}")

        consolidated: dict[tuple[int, int], dict[str, Any]] = {}
        input_row_count = 0
        for input_row, raw in enumerate(reader, start=2):
            input_row_count += 1
            destination = to_id(
                raw[field_lookup[normalize_header("Warehouseid")]],
                f"CSV fila {input_row}.Warehouseid",
            )
            sku = to_id(
                raw[field_lookup[normalize_header("SKU ID")]],
                f"CSV fila {input_row}.SKU ID",
            )
            key = (destination, sku)

            def get(column: str) -> Any:
                return raw.get(field_lookup.get(normalize_header(column), ""), "")

            candidate = {
                "INPUT_ROW": input_row,
                "WAREHOUSE_DESTINATION": destination,
                "RETAIL_ID": sku,
                "SKU_NAME": clean_text(get("SKU Name")),
                "CSV_WAREHOUSE_NAME": clean_text(get("Warehouse Name")),
                "CURRENT_INVENTORY": to_float(get("Current Inventory")),
                "PREDICTED_DEMAND": to_float(
                    get("Predicted Demand for selected duration")
                ),
                "PREDICTED_OPENING_INVENTORY": to_float(
                    get("Predicted Opening Inventory")
                ),
                "MOV_ORIGINAL": to_float(
                    get("Replenishment Quantity for Plan Duration (MOV)")
                ),
            }
            signature = (
                candidate["CURRENT_INVENTORY"],
                candidate["PREDICTED_DEMAND"],
                candidate["PREDICTED_OPENING_INVENTORY"],
                candidate["MOV_ORIGINAL"],
            )
            if key not in consolidated:
                consolidated[key] = {
                    "chosen": candidate,
                    "count": 1,
                    "row_numbers": [input_row],
                    "signatures": {signature},
                }
                continue

            entry = consolidated[key]
            entry["count"] += 1
            if len(entry["row_numbers"]) < 20:
                entry["row_numbers"].append(input_row)
            entry["signatures"].add(signature)
            if duplicate_selection_score(candidate, config) > duplicate_selection_score(
                entry["chosen"], config
            ):
                entry["chosen"] = candidate

    rows: list[dict[str, Any]] = []
    duplicate_key_count = 0
    conflicting_key_count = 0
    conflicting_examples: list[str] = []
    for key, entry in consolidated.items():
        record = dict(entry["chosen"])
        count = int(entry["count"])
        conflict = len(entry["signatures"]) > 1
        if count > 1:
            duplicate_key_count += 1
        if conflict:
            conflicting_key_count += 1
            if len(conflicting_examples) < 10:
                conflicting_examples.append(str(key))
        displayed_rows = ",".join(str(value) for value in entry["row_numbers"])
        if count > len(entry["row_numbers"]):
            displayed_rows += ",..."
        record.update(
            {
                "INPUT_DUPLICATE_COUNT": count,
                "INPUT_ROWS_MERGED": displayed_rows,
                "INPUT_DUPLICATE_CONFLICT": conflict,
            }
        )
        rows.append(record)

    duplicate_row_count = input_row_count - len(rows)
    warnings: list[str] = []
    if duplicate_row_count:
        warning = (
            f"CSV: se consolidaron {duplicate_row_count:,} filas repetidas. "
            f"Llaves destino-SKU afectadas: {duplicate_key_count:,}. No se sumaron: se eligió "
            "la fila que genera la mayor cantidad objetivo."
        )
        if conflicting_key_count:
            warning += (
                f" Llaves con métricas distintas: {conflicting_key_count:,}; "
                f"ejemplos: {', '.join(conflicting_examples)}."
            )
        warnings.append(warning)

    return PlanReadResult(
        rows=rows,
        warnings=warnings,
        input_row_count=input_row_count,
        duplicate_row_count=duplicate_row_count,
        duplicate_key_count=duplicate_key_count,
        conflicting_duplicate_key_count=conflicting_key_count,
    )


def calculate_target_quantity(row: dict[str, Any], config: Config) -> tuple[int, str]:
    mov = row["MOV_ORIGINAL"]
    demand = row["PREDICTED_DEMAND"]
    opening = row["PREDICTED_OPENING_INVENTORY"]
    if mov > 0:
        floor = config.minimum_positive_quantity if config.raise_small_roq_to_minimum else 1
        return max(int(math.ceil(mov)), floor), "MOV_MINIMO_3"
    if math.isclose(demand, 0.0, abs_tol=1e-9) and math.isclose(
        opening, 0.0, abs_tol=1e-9
    ):
        return config.minimum_positive_quantity, "HARDCODE_4_CERO_TOTAL"
    if opening < demand:
        return config.minimum_positive_quantity, "HARDCODE_3_INVENTARIO_MENOR_DEMANDA"
    return 0, "SIN_DEMANDA"


# ---- Motor de asignación ------------------------------------------------

def source_stock_components(catalogs: Catalogs, source: int, sku: int, *, owner_totals=None) -> dict[str, Any]:
    base = max(catalogs.stock_base.get((source, sku), 0.0), 0.0)
    unavailable = max(catalogs.unavailable_stock.get((source, sku), 0.0), 0.0)
    # Si el SKU no aparece en absoluto en COPÉRNICO para este origen (ni
    # como usable ni como no-usable), se considera sin ninguna restricción:
    # el .get(..., 0.0) por default ya cubre exactamente ese caso.
    copernico_unusable = max(
        catalogs.copernico_unusable_by_warehouse.get((source, sku), 0.0),
        0.0,
    )
    rackeado = source == 444 and sku in catalogs.rackeados_444
    adjusted = max(base - unavailable - copernico_unusable, 0.0)
    owner_total: int | None = None
    if source in OWNER_SPLIT_SOURCES:
        owner_total = owner_totals.get((source, sku), 0) if owner_totals is not None else sum(
            quantity
            for (owner_source, owner_sku, _), quantity in catalogs.owner_stock.items()
            if owner_source == source and owner_sku == sku
        )
        # STOCK sigue siendo el techo mandante. OWNER solamente identifica qué
        # parte de ese inventario pertenece a cada razón social.
        adjusted = min(adjusted, float(owner_total))
    if rackeado or sku in catalogs.excluded_products:
        adjusted = 0.0
    return {
        "base": base,
        "unavailable": unavailable,
        "copernico_unusable": copernico_unusable,
        "rackeado": rackeado,
        "owner_total": owner_total,
        "adjusted": int(math.floor(adjusted + 1e-9)),
    }


def operational_route_key(row: dict[str, Any]) -> tuple[int, int, int, bool]:
    """La entrega de Venom (+4) es un pedido distinto de la entrega normal."""
    return (
        int(row["WAREHOUSE_SOURCE"]),
        int(row["WAREHOUSE_DESTINATION"]),
        int(row["RETAIL_ID"]),
        "VENOM" in str(row.get("PLANNING_REASON", "")).upper(),
    )


def operational_task_key(row: dict[str, Any]) -> tuple[int, int, int, bool, str]:
    return (*operational_route_key(row), str(row.get("OWNER_NAME", "")))


def apply_owner_inventory_partition(
    result: "PlanningResult",
    catalogs: Catalogs,
    config: Config,
) -> dict[str, Any]:
    """Separa asignaciones de 425/856 sin mezclar owners ni romper max_tasks."""
    if getattr(result, "owner_partition_applied", False):
        return {"applied": False, "tasks_added": 0, "units_cut_task_cap": 0}

    original_rows = list(result.allocation_rows)
    explicit_tasks = {
        operational_task_key(r)
        for r in original_rows if r.get("OWNER_NAME") or r["WAREHOUSE_SOURCE"] not in OWNER_SPLIT_SOURCES
    }
    explicit_routes = {key[:4] for key in explicit_tasks}
    pending_routes = {
        operational_route_key(r)
        for r in original_rows if r["WAREHOUSE_SOURCE"] in OWNER_SPLIT_SOURCES and not r.get("OWNER_NAME")
    } - explicit_routes
    extra_task_budget = max(config.max_tasks - len(explicit_tasks) - len(pending_routes), 0)
    remaining = {
        key: int(quantity) for key, quantity in catalogs.owner_stock.items()
    }
    partitioned: list[dict[str, Any]] = []
    tasks_added = 0
    units_cut = 0
    owner_lines: Counter[tuple[int, str]] = Counter()

    for original in original_rows:
        source = int(original["WAREHOUSE_SOURCE"])
        sku = int(original["RETAIL_ID"])
        requested = int(original.get("QUANTITY", 0) or 0)
        if source not in OWNER_SPLIT_SOURCES:
            row = dict(original)
            row["OWNER_NAME"] = ""
            partitioned.append(row)
            continue

        reserved_owner = original.get("OWNER_NAME")
        if reserved_owner:
            remaining[(source, sku, reserved_owner)] -= requested
            partitioned.append(dict(original))
            owner_lines[(source, reserved_owner)] += 1
            continue

        route = operational_route_key(original)
        pools = [(owner, quantity) for (src, product, owner), quantity in remaining.items()
                 if src == source and product == sku and quantity > 0]
        pools.sort(key=lambda item: ((*route, item[0]) not in explicit_tasks,
                                      item[1] < requested, -item[1], item[0]))
        chunks = []
        pending = requested
        for owner, available in pools:
            task_key = (*route, owner)
            if task_key not in explicit_tasks:
                if route in pending_routes:
                    pending_routes.remove(route)
                elif extra_task_budget > 0 or original.get("TASK_BYPASS", False):
                    extra_task_budget = max(extra_task_budget - 1, 0)
                    tasks_added += 1
                else:
                    continue
                explicit_tasks.add(task_key)
            quantity = min(pending, available)
            if quantity > 0:
                chunks.append((owner, quantity))
                pending -= quantity
            if pending <= 0:
                break

        assigned = 0
        for owner, quantity in chunks:
            if quantity <= 0:
                continue
            row = dict(original)
            row["QUANTITY"] = int(quantity)
            row["OWNER_NAME"] = owner
            partitioned.append(row)
            remaining[(source, sku, owner)] -= int(quantity)
            owner_lines[(source, owner)] += 1
            assigned += int(quantity)
        units_cut += max(requested - assigned, 0)

    result.allocation_rows = partitioned
    result.tasks_used = len({
        operational_task_key(r)
        for r in partitioned if int(r.get("QUANTITY", 0)) > 0
    })
    setattr(result, "owner_partition_applied", True)

    if units_cut:
        remaining_by_source_key: Counter[tuple[int, int, int, bool]] = Counter()
        for allocation in partitioned:
            remaining_by_source_key[
                (
                    int(allocation["WAREHOUSE_DESTINATION"]),
                    int(allocation["RETAIL_ID"]),
                    int(allocation["WAREHOUSE_SOURCE"]),
                    "VENOM" in str(allocation.get("PLANNING_REASON", "")).upper(),
                )
            ] += int(allocation["QUANTITY"])

        # Puede haber más de un renglón de reporte para el mismo tienda-SKU
        # (por ejemplo Naked + Shalashaska).
        for row in result.base_rows:
            destination = int(row["WAREHOUSE_DESTINATION"])
            sku = int(row["RETAIL_ID"])
            is_venom = "VENOM" in str(row.get("TIPO_DE_CORTE", "")).upper()
            source_parts = []
            assigned = 0
            for source in config.origin_warehouses:
                previous_source = int(row.get(f"ASIGNADO_{source}", 0) or 0)
                available = remaining_by_source_key[
                    (destination, sku, source, is_venom)
                ]
                quantity = min(previous_source, available)
                remaining_by_source_key[(destination, sku, source, is_venom)] -= quantity
                row[f"ASIGNADO_{source}"] = quantity
                assigned += quantity
                if quantity:
                    source_parts.append(f"{source}:{quantity}")

            previous = int(row.get("CANTIDAD_ASIGNADA", 0) or 0)
            if previous == assigned:
                continue
            target = int(row.get("CANTIDAD_OBJETIVO", 0) or 0)
            row["CANTIDAD_ASIGNADA"] = assigned
            row["CANTIDAD_FALTANTE"] = max(target - assigned, 0)
            row["M3_ASIGNADO"] = assigned * float(
                row.get("M3_POR_UNIDAD", 0) or 0
            )
            row["ORIGENES_USADOS"] = " | ".join(source_parts)
            if target > 0 and assigned < target:
                row["TIPO_DE_CORTE"] = (
                    "OK PARCIAL - CORTE POR CAPACIDAD DE TAREAS"
                    if assigned > 0
                    else "CORTE POR CAPACIDAD DE TAREAS"
                )
                row["DETALLE_MOTIVO"] = (
                    "La separación obligatoria por owner requería otra tarea y "
                    "se respetó el límite global configurado."
                )

        m3_per_key = {
            (int(row["WAREHOUSE_DESTINATION"]), int(row["RETAIL_ID"])): float(
                row.get("M3_POR_UNIDAD", 0) or 0
            )
            for row in result.base_rows
        }
        m3_by_destination: Counter[int] = Counter()
        for allocation in partitioned:
            if "VENOM" in str(allocation.get("PLANNING_REASON", "")):
                continue
            destination = int(allocation["WAREHOUSE_DESTINATION"])
            sku = int(allocation["RETAIL_ID"])
            m3_by_destination[destination] += (
                int(allocation["QUANTITY"])
                * m3_per_key.get((destination, sku), 0.0)
            )
        for capacity_row in result.capacity_rows:
            destination = int(capacity_row["WAREHOUSE_DESTINATION"])
            used = float(m3_by_destination.get(destination, 0.0))
            capacity = float(capacity_row.get("CAPACIDAD_M3", 0) or 0)
            capacity_row["M3_CONTABILIZADO_CAPACIDAD"] = used
            capacity_row["M3_TOTAL_ASIGNADO_INCLUYE_GOLDEN"] = used
            capacity_row["CAPACIDAD_CERRADA"] = used >= capacity - 1e-9
            capacity_row["CAPACIDAD_SUPERADA_POR_LINEA"] = used > capacity + 1e-9

    if units_cut:
        result.warnings.append(
            "OWNER: se recortaron "
            f"{units_cut:,} unidades porque separar inventario por owner habría "
            "rebasado el límite global de tareas o faltaba stock identificable."
        )
    return {
        "applied": True,
        "tasks_added": tasks_added,
        "units_cut_task_cap": units_cut,
        "owner_lines": {
            f"{source}-{owner}": count
            for (source, owner), count in sorted(owner_lines.items())
        },
    }


def is_regional_block(
    catalogs: Catalogs,
    source: int,
    destination: int,
    sku: int,
    destination_city_norm: str,
    is_golden_infaltable: bool,
) -> bool:
    """Devuelve si una ruta queda bloqueada por una restricción territorial.

    Los CEDIS locales se validan primero y siempre.  El bloqueo configurable
    de ``BLOQUEOS_FORANEAS`` sólo controla las restricciones de SKU desde
    CDMX, nunca la plaza que puede atender un CEDIS local.
    """
    if source == destination:
        return True
    allowed_cities = LOCAL_CEDIS_ALLOWED_CITIES.get(source)
    if allowed_cities is not None:
        return destination_city_norm not in allowed_cities
    if not catalogs.regional_block_enabled:
        return False
    source_city_norm = catalogs.stores[source]["city_norm"]
    restricted_product = sku in catalogs.blocked_products
    return (
        restricted_product
        and source_city_norm == CDMX
        and destination_city_norm in FOREIGN_DESTINATION_CITIES
    )


def is_schedule_blocked(
    catalogs: Catalogs, source: int, destination: int, sku: int | None = None
) -> bool:
    """Bloquea según SCHEDULE, usando la fila del STORAGE_TYPE del SKU."""
    if not catalogs.schedule_block_enabled:
        return False
    allowed_days = None
    if sku is not None:
        storage_type = source_storage_type(catalogs, source, sku).casefold()
        allowed_days = catalogs.schedule_days_by_storage.get(
            (destination, source, storage_type)
        )
    if not allowed_days:
        allowed_days = catalogs.schedule_days.get((destination, source))
    if not allowed_days:
        return False
    return catalogs.run_weekday_norm not in allowed_days


def is_storage_blocked(
    catalogs: Catalogs, source: int, destination: int, sku: int | None = None
) -> bool:
    """True si CODEC bloqueó el storage real de ese origen para la tienda.

    El storage se resuelve por origen, por lo que respeta los overrides de
    COPÉRNICO y la regla fija de ambiente para 444/831.
    """
    if sku is None:
        return False
    blocked = catalogs.blocked_storages_by_destination.get(destination, frozenset())
    if not blocked:
        return False
    return source_storage_type(catalogs, source, sku).casefold() in blocked


def is_delivery_blocked(
    catalogs: Catalogs, source: int, destination: int, sku: int | None = None
) -> bool:
    """Restricciones de entrega por frecuencia o storage de tienda."""
    return is_schedule_blocked(catalogs, source, destination, sku) or is_storage_blocked(
        catalogs, source, destination, sku
    )


# Etiquetas cortas para el TIPO_DE_CORTE detallado de COPÉRNICO. Deben
# combinar con las claves de ``Catalogs.copernico_unusable_by_reason``.
COPERNICO_REASON_LABELS: dict[str, str] = {
    "LOST": "LOST",
    "MOP": "PRE MERMA MOP",
    "MOR": "PRE MERMA MOR",
    "CANCELADOS": "CANCELADOS",
    "ZONA_856": "ZONA 856",
    "OTRO_NO_USABLE": "OTRO",
}


def dominant_copernico_reason(
    catalogs: Catalogs, sku: int, sources: Iterable[int]
) -> str | None:
    """Motivo de COPÉRNICO que explica la mayor parte del saldo no usable de un SKU en
    los orígenes dados.
    """
    source_list = tuple(sources)
    totals: dict[str, float] = {}
    for reason, by_key in catalogs.copernico_unusable_by_reason.items():
        amount = sum(by_key.get((source, sku), 0.0) for source in source_list)
        if amount > 0:
            totals[reason] = amount
    if not totals:
        return None
    dominant = max(totals, key=totals.get)
    return COPERNICO_REASON_LABELS.get(dominant, dominant)


@dataclass
class PlanningResult:
    base_rows: list[dict[str, Any]]
    allocation_rows: list[dict[str, Any]]
    capacity_rows: list[dict[str, Any]]
    warnings: list[str]
    tasks_used: int
    max_tasks: int


def plan_transfers(
    plan_rows: list[dict[str, Any]],
    catalogs: Catalogs,
    config: Config,
    initial_result: PlanningResult | None = None,
) -> PlanningResult:
    prepared: list[dict[str, Any]] = []
    for row in plan_rows:
        destination = row["WAREHOUSE_DESTINATION"]
        sku = row["RETAIL_ID"]
        if sku in catalogs.excluded_products:
            continue
        store = catalogs.stores.get(destination)
        city = store["city"] if store else ""
        city_norm = store["city_norm"] if store else ""
        warehouse_name = (
            store["warehouse_name"]
            if store
            else row.get("CSV_WAREHOUSE_NAME", "")
        )
        if row.get("FORCED_TARGET") is not None:
            target = max(int(row["FORCED_TARGET"]), 0)
            demand_rule = str(row.get("FORCED_RULE", "FOUNTAIN9_DOI"))
        else:
            target, demand_rule = calculate_target_quantity(row, config)
        priority_profile = product_priority_profile(catalogs, destination, sku)
        is_infaltable = priority_profile["is_infaltable"]
        is_golden = priority_profile["is_golden"]
        is_anchor = priority_profile["is_anchor"]
        is_kvi = priority_profile["is_kvi"]
        enriched = CompactRow(row)
        enriched.update(
            {
                "CITY": city,
                "CITY_NORMALIZED": city_norm,
                "WAREHOUSE_NAME": warehouse_name,
                "PRIORIDAD_TIENDA": catalogs.store_priority.get(destination, 100),
                "ES_MANUAL_FORECAST_ZERO": bool(
                    row.get("ES_MANUAL_FORECAST_ZERO", False)
                ),
                "ES_INFALTABLE": is_infaltable,
                "ES_GOLDEN": is_golden,
                "ES_ANCHOR": is_anchor,
                "TIPO_PRIORIDAD_PRODUCTO": priority_profile["type"],
                "RANGO_PRIORIDAD_PRODUCTO": priority_profile["rank"],
                "ES_GOLDEN_INFALTABLE": is_infaltable or is_golden,
                "ES_KVI": is_kvi,
                "ES_STOCKOUT": row["CURRENT_INVENTORY"] <= 0,
                "M3_POR_UNIDAD": catalogs.volume_m3.get(
                    sku, config.default_m3_per_unit
                ),
                "STORAGE": catalogs.storage.get(sku, "UNKNOWN"),
                "VALUE": "POR ORIGEN",
                "CANTIDAD_OBJETIVO": target,
                "REGLA_DEMANDA": demand_rule,
                "SIN_RUTA_COSTOS": (destination, sku)
                in catalogs.route_cost_blocks,
            }
        )
        prepared.append(enriched)

    # El límite de tareas es global y cada combinación origen-destino-SKU que
    # se abre consume una. Cuando el presupuesto podría agotarse, el orden de
    # la primera pasada debe capturar primero el mayor SWA país: una entrega a
    # una tienda-SKU en quiebre captura todo su valor, no sólo una fracción.
    # Sin riesgo de corte preservamos exactamente la jerarquía operativa
    # histórica (bucket, prioridad de tienda, DOI y DOH).
    existing_tasks = int(initial_result.tasks_used) if initial_result else 0
    potential_task_cases = {
        (row["WAREHOUSE_DESTINATION"], row["RETAIL_ID"])
        for row in prepared
        if int(row.get("CANTIDAD_OBJETIVO", 0) or 0) > 0
    }
    prioritize_swa_for_task_cut = (
        existing_tasks + len(potential_task_cases) > config.max_tasks
    )
    del potential_task_cases
    task_swa_warning = (
        "Límite de tareas potencialmente restrictivo: la asignación base "
        "se ordenó por SWA potencial descendente antes de aplicar el corte."
    )
    if prioritize_swa_for_task_cut and task_swa_warning not in catalogs.warnings:
        catalogs.warnings.append(task_swa_warning)

    def task_cut_swa(row: dict[str, Any]) -> float:
        if not prioritize_swa_for_task_cut:
            return 0.0
        key = (row["WAREHOUSE_DESTINATION"], row["RETAIL_ID"])
        # Debe usar el stock real de DATA_TRANSFERS, igual que el reporte SWA,
        # no el inventario reportado por Fountain9.
        if catalogs.stock_base.get(key, 0.0) > 0:
            return 0.0
        return float(catalogs.swa_potential_gain.get(key, 0.0) or 0.0)

    prepared.sort(
        key=lambda row: (
            -task_cut_swa(row),
            row["RANGO_PRIORIDAD_PRODUCTO"],
            row["PRIORIDAD_TIENDA"],
            float(row.get("DOI", float("inf"))),
            float(row.get("DOH", float("inf"))),
            row["WAREHOUSE_DESTINATION"],
            row["RETAIL_ID"],
            row["INPUT_ROW"],
        )
    )

    stock_info_cache: dict[tuple[int, int], dict[str, Any]] = {}
    stock_remaining: dict[tuple[int, int], int] = {}

    def get_stock_info(source: int, sku: int) -> dict[str, Any]:
        key = (source, sku)
        if key not in stock_info_cache:
            info = source_stock_components(catalogs, source, sku)
            stock_info_cache[key] = info
            stock_remaining[key] = info["adjusted"]
        return stock_info_cache[key]

    cap_used_normal: dict[int, float] = defaultdict(float)
    actual_m3_by_store: dict[int, float] = defaultdict(float)
    cap_closed: dict[int, bool] = defaultdict(bool)
    cap_crossed_by_line: dict[int, bool] = defaultdict(bool)
    tasks_used = 0
    base_rows: list[dict[str, Any]] = []
    allocation_rows: list[dict[str, Any]] = []
    if initial_result is not None:
        base_rows = list(initial_result.base_rows)
        allocation_rows = list(initial_result.allocation_rows)
        tasks_used = int(initial_result.tasks_used)
        for allocation in allocation_rows:
            source = int(allocation["WAREHOUSE_SOURCE"])
            destination = int(allocation["WAREHOUSE_DESTINATION"])
            sku = int(allocation["RETAIL_ID"])
            quantity = int(allocation.get("QUANTITY", 0) or 0)
            if quantity <= 0:
                continue
            get_stock_info(source, sku)
            stock_remaining[(source, sku)] = max(
                stock_remaining[(source, sku)] - quantity, 0
            )
            m3 = catalogs.volume_m3.get(sku, config.default_m3_per_unit)
            cap_used_normal[destination] += quantity * m3
            actual_m3_by_store[destination] += quantity * m3
            if cap_used_normal[destination] >= store_capacity_limit_m3(
                catalogs, config, destination
            ) - 1e-9:
                cap_closed[destination] = True
    owner_remaining = dict(catalogs.owner_stock)
    task_keys = set()
    for allocation in allocation_rows:
        source, destination, sku = (int(allocation[k]) for k in ("WAREHOUSE_SOURCE", "WAREHOUSE_DESTINATION", "RETAIL_ID"))
        owner = str(allocation.get("OWNER_NAME", ""))
        task_keys.add((source, destination, sku, owner))
        if owner:
            owner_remaining[(source, sku, owner)] = owner_remaining.get((source, sku, owner), 0) - int(allocation["QUANTITY"])

    def reserve_candidates(candidates, destination, sku):
        nonlocal tasks_used
        chunks = []
        for source, requested in candidates:
            if source in OWNER_SPLIT_SOURCES:
                pools = [(owner, qty) for (src, product, owner), qty in owner_remaining.items()
                         if src == source and product == sku and qty > 0]
                pools.sort(key=lambda item: (
                    (source, destination, sku, item[0]) not in task_keys,
                    item[1] < requested, -item[1], item[0]))
            else:
                pools = [("", requested)]
            pending = requested
            for owner, available in pools:
                key = (source, destination, sku, owner)
                if key not in task_keys and tasks_used >= config.max_tasks:
                    continue
                quantity = min(pending, available)
                if quantity <= 0:
                    continue
                if key not in task_keys:
                    tasks_used += 1
                    task_keys.add(key)
                if owner:
                    owner_remaining[(source, sku, owner)] -= quantity
                chunks.append((source, quantity, owner))
                pending -= quantity
                if pending <= 0:
                    break
        return chunks

    deferred_stock_rows: list[tuple[dict[str, Any], dict[str, Any]]] = []

    for planning_order, row in enumerate(prepared, start=1):
        # Sorting is finished. The current row (and any deferred row) retains
        # its own reference; do not keep all enriched rows alive until export.
        prepared[planning_order - 1] = None
        destination = row["WAREHOUSE_DESTINATION"]
        sku = row["RETAIL_ID"]
        target = row["CANTIDAD_OBJETIVO"]
        city = row["CITY"]
        city_norm = row["CITY_NORMALIZED"]
        is_golden = row["ES_GOLDEN"]
        m3_per_unit = row["M3_POR_UNIDAD"]
        capacity = catalogs.store_capacity.get(
            destination, config.default_store_capacity_m3
        )
        capacity_limit = store_capacity_limit_m3(catalogs, config, destination)
        cap_before = cap_used_normal[destination]
        task_before = tasks_used

        origin_info: dict[int, dict[str, Any]] = {}
        origin_before: dict[int, int] = {}
        regional_blocks: dict[int, bool] = {}
        schedule_blocks: dict[int, bool] = {}
        storage_blocks: dict[int, bool] = {}
        for source in config.origin_warehouses:
            info = get_stock_info(source, sku)
            origin_info[source] = info
            origin_before[source] = stock_remaining[(source, sku)]
            regional_blocks[source] = is_regional_block(
                catalogs,
                source,
                destination,
                sku,
                city_norm,
                is_golden,
            )
            schedule_blocks[source] = is_schedule_blocked(catalogs, source, destination, sku)
            storage_blocks[source] = is_storage_blocked(catalogs, source, destination, sku)

        allocations: list[tuple[int, int]] = []
        candidate_allocations: list[tuple[int, int]] = []
        tipo_corte = ""
        detalle_motivo = ""
        passes_capacity = True
        passes_tasks = True
        stock_insufficient = False
        capacity_target = 0

        forced_source = row.get("FORCED_SOURCE")
        # Naked conserva la cantidad/destino/SKU definidos por Fountain9,
        # pero consume los orígenes configurados en el CODEC en su orden.
        # La fuente Fountain9 queda como referencia para auditoría. El resto
        # de usos históricos de FORCED_SOURCE conserva el origen estricto.
        prioritize_codec_sources = bool(row.get("SOURCE_PRIORITY_CODEC", False))
        # Fountain9 puede traer un source vacío o que ya no existe. Eso no
        # invalida la necesidad: en ese caso la línea vuelve al conjunto
        # completo de orígenes y se cubre desde cualquier stock utilizable.
        forced_source_valid = forced_source in config.origin_warehouses
        is_forced = (
            not prioritize_codec_sources
            and "FORCED_SOURCE" in row
            and forced_source_valid
        )
        allow_partial = bool(row.get("ALLOW_PARTIAL", False))
        eligible_sources = (
            (int(forced_source),)
            if is_forced and forced_source_valid
            else config.origin_warehouses
        )

        if target <= 0:
            tipo_corte = "SIN DEMANDA"
            detalle_motivo = "MOV cero y no activa reglas de hardcode"
        elif not city_norm:
            tipo_corte = "ERROR DE DATOS"
            detalle_motivo = "El warehouse destino no existe en TIENDA"
            passes_capacity = False
            passes_tasks = False
        elif row["SIN_RUTA_COSTOS"]:
            tipo_corte = "SIN RUTA DE COSTOS"
            detalle_motivo = "Destino-SKU listado en RUTA_COSTOS"
            passes_capacity = False
            passes_tasks = False
        elif cap_closed[destination]:
            tipo_corte = "CORTE POR CAPACIDAD DE TIENDA"
            detalle_motivo = (
                f"La tienda alcanzó {capacity:.6f} m3 en una línea anterior"
            )
            passes_capacity = False
        else:
            capacity_remaining_m3 = max(capacity_limit - cap_before, 0.0)
            if m3_per_unit > 0:
                capacity_units = int(
                    math.floor((capacity_remaining_m3 / m3_per_unit) + 1e-9)
                )
            else:
                capacity_units = target
            capacity_target = min(target, max(capacity_units, 0))
            capacity_limited = capacity_target < target
            remaining_candidate = capacity_target
            for source in eligible_sources:
                if regional_blocks[source] or schedule_blocks[source] or storage_blocks[source]:
                    continue
                available = stock_remaining[(source, sku)]
                quantity = min(remaining_candidate, available)
                if quantity > 0:
                    candidate_allocations.append((source, quantity))
                    remaining_candidate -= quantity
                if remaining_candidate <= 0:
                    break

            # Una necesidad que no puede cubrirse completa con el stock
            # elegible remanente no debe consumir inventario.
            stock_insufficient = remaining_candidate > 0
            if stock_insufficient and not allow_partial:
                candidate_allocations = []

            chunks = reserve_candidates(candidate_allocations, destination, sku)
            allocations = [(source, quantity) for source, quantity, owner in chunks]
            passes_tasks = sum(q for _, q in allocations) == sum(q for _, q in candidate_allocations)

            for source, quantity, owner in chunks:
                stock_remaining[(source, sku)] -= quantity
                allocation_rows.append(
                    {
                        "WAREHOUSE_DESTINATION": destination,
                        "WAREHOUSE_SOURCE": source,
                        "RETAIL_ID": sku,
                        "QUANTITY": int(quantity),
                        "OWNER_NAME": owner,
                        "PLANNED_DATE": "",
                        "ROUTE": 1,
                        "DELIVERY_PRIORITY": 1,
                        "CITY": city,
                        "STORAGE": source_storage_type(catalogs, source, sku),
                        "VALUE": source_value_category(catalogs, source, sku),
                    }
                )

            assigned = sum(quantity for _, quantity in allocations)
            candidate_total = sum(quantity for _, quantity in candidate_allocations)
            missing = target - assigned
            blocked_stock = sum(
                origin_before[source]
                for source in eligible_sources
                if regional_blocks[source]
            )
            schedule_blocked_stock = sum(
                origin_before[source]
                for source in eligible_sources
                if schedule_blocks[source] and not regional_blocks[source]
                and not storage_blocks[source]
            )
            storage_blocked_stock = sum(
                origin_before[source]
                for source in eligible_sources
                if storage_blocks[source] and not regional_blocks[source]
            )
            # Unidades excluidas por COPÉRNICO (ubicación no usable, LOST,
            # etc.) en orígenes que de otra forma serían elegibles.
            copernico_unusable_stock = sum(
                origin_info[source].get("copernico_unusable", 0)
                for source in eligible_sources
                if not regional_blocks[source]
                and not schedule_blocks[source]
                and not storage_blocks[source]
            )
            copernico_reason = (
                dominant_copernico_reason(
                    catalogs,
                    sku,
                    (
                        source
                        for source in eligible_sources
                        if not regional_blocks[source]
                        and not schedule_blocks[source]
                        and not storage_blocks[source]
                    ),
                )
                if copernico_unusable_stock > 0
                else None
            )
            copernico_tipo_suffix = (
                f" {copernico_reason}" if copernico_reason else ""
            )

            if assigned > 0:
                actual_m3 = assigned * m3_per_unit
                actual_m3_by_store[destination] += actual_m3
                cap_used_normal[destination] += actual_m3
                if cap_used_normal[destination] >= capacity_limit - 1e-9:
                    cap_closed[destination] = True

            if assigned >= target:
                tipo_corte = "OK"
                detalle_motivo = "Demanda cubierta completamente"
            elif assigned > 0 and not passes_tasks:
                tipo_corte = "OK PARCIAL - CORTE POR CAPACIDAD DE TAREAS"
                detalle_motivo = f"Asignadas {assigned} de {target}; límite global de tareas"
            elif (
                assigned > 0
                and capacity_limited
                and assigned >= capacity_target
            ):
                tipo_corte = "OK PARCIAL - CORTE POR CAPACIDAD DE TIENDA"
                detalle_motivo = (
                    f"Asignadas {assigned} de {target}; se agotó la capacidad "
                    f"restante de {capacity_remaining_m3:.6f} m3"
                )
                passes_capacity = False
            elif assigned > 0 and blocked_stock > 0:
                tipo_corte = "OK PARCIAL - BLOQUEO REGIONAL"
                detalle_motivo = f"Asignadas {assigned} de {target}; stock bloqueado CDMX→GDL/MTY"
            elif assigned > 0 and schedule_blocked_stock > 0:
                tipo_corte = "OK PARCIAL - BLOQUEO POR FRECUENCIA"
                detalle_motivo = (
                    f"Asignadas {assigned} de {target}; parte del stock está en "
                    f"un origen sin envío programado hoy ({WEEKDAY_DISPLAY_NAMES.get(catalogs.run_weekday_norm, catalogs.run_weekday_norm)}) "
                    "según SCHEDULE"
                )
            elif assigned > 0 and storage_blocked_stock > 0:
                tipo_corte = "OK PARCIAL - BLOQUEO POR STORAGE"
                detalle_motivo = (
                    f"Asignadas {assigned} de {target}; parte del stock quedó "
                    "bloqueada por la restricción de storage de CODEC"
                )
            elif assigned > 0 and copernico_unusable_stock > 0:
                tipo_corte = f"OK PARCIAL - CORTE POR COPÉRNICO{copernico_tipo_suffix}"
                detalle_motivo = (
                    f"Asignadas {assigned} de {target}; "
                    f"{copernico_unusable_stock:.0f} unidades adicionales quedaron "
                    f"excluidas por COPÉRNICO ({copernico_reason or 'ubicación no usable'}) en "
                    "los orígenes configurados"
                )
            elif assigned > 0:
                tipo_corte = "OK PARCIAL - CORTE POR STOCK"
                detalle_motivo = f"Asignadas {assigned} de {target}; stock permitido insuficiente"
            elif candidate_total > 0 and not passes_tasks:
                tipo_corte = "CORTE POR CAPACIDAD DE TAREAS"
                detalle_motivo = "No quedaron tareas disponibles"
            elif capacity_limited and capacity_target <= 0:
                tipo_corte = "CORTE POR CAPACIDAD DE TIENDA"
                detalle_motivo = "No queda capacidad de recibo para una unidad adicional"
                passes_capacity = False
            elif blocked_stock > 0:
                tipo_corte = "BLOQUEO REGIONAL"
                detalle_motivo = "El stock disponible está en un origen CDMX bloqueado para GDL/MTY"
            elif schedule_blocked_stock > 0:
                tipo_corte = "BLOQUEO POR FRECUENCIA"
                detalle_motivo = (
                    "El stock disponible está en un origen sin envío programado "
                    f"hoy ({WEEKDAY_DISPLAY_NAMES.get(catalogs.run_weekday_norm, catalogs.run_weekday_norm)}) "
                    "según SCHEDULE"
                )
            elif storage_blocked_stock > 0:
                tipo_corte = "BLOQUEO POR STORAGE"
                detalle_motivo = (
                    "El storage de los orígenes disponibles está bloqueado para "
                    "esta tienda desde CODEC"
                )
            elif copernico_unusable_stock > 0:
                tipo_corte = f"CORTE POR COPÉRNICO{copernico_tipo_suffix}"
                diagnostics = ["COPERNICO_NO_USABLE"]
                if origin_info.get(444, {}).get("rackeado"):
                    diagnostics.append("RACKEADO_444")
                suffix = f" ({', '.join(diagnostics)})" if len(diagnostics) > 1 else ""
                detalle_motivo = (
                    f"{copernico_unusable_stock:.0f} unidades excluidas por "
                    f"COPÉRNICO ({copernico_reason or 'ubicación no usable'}) en los orígenes "
                    "configurados; sin ese descuento habría stock elegible"
                    + suffix
                )
            else:
                tipo_corte = "CORTE POR STOCK"
                diagnostics: list[str] = []
                if origin_info.get(444, {}).get("rackeado"):
                    diagnostics.append("RACKEADO_444")
                if any(
                    info.get("copernico_unusable", 0) > 0
                    for info in origin_info.values()
                ):
                    diagnostics.append("COPERNICO_NO_USABLE")
                if any(info["unavailable"] > 0 for info in origin_info.values()):
                    diagnostics.append("NO_DISPONIBLE")
                suffix = f" ({', '.join(diagnostics)})" if diagnostics else ""
                eligible_remaining = sum(
                    origin_before[source]
                    for source in eligible_sources
                    if not regional_blocks[source] and not schedule_blocks[source]
                )
                if stock_insufficient and eligible_remaining > 0:
                    detalle_motivo = (
                        f"Stock elegible remanente {eligible_remaining} menor que "
                        f"la cantidad requerida {capacity_target}; no se consumió "
                        "para permitir atender prioridades posteriores"
                        + suffix
                    )
                else:
                    detalle_motivo = (
                        "Sin stock permitido en los orígenes configurados" + suffix
                    )

        assigned_by_origin = {source: 0 for source in config.origin_warehouses}
        for source, quantity in allocations:
            assigned_by_origin[source] += quantity
        assigned_total = sum(assigned_by_origin.values())
        m3_assigned = assigned_total * m3_per_unit
        cap_after = cap_used_normal[destination]

        if "CAPACIDAD DE TIENDA" in tipo_corte:
            passes_capacity = False

        report_row: dict[str, Any] = CompactRow({
            "ORDEN_PLANIFICACION": planning_order,
            "FILA_INPUT": row["INPUT_ROW"],
            "FILAS_INPUT_CONSOLIDADAS": row.get("INPUT_ROWS_MERGED", str(row["INPUT_ROW"])),
            "CANTIDAD_FILAS_INPUT": row.get("INPUT_DUPLICATE_COUNT", 1),
            "DUPLICADO_CONFLICTIVO": row.get("INPUT_DUPLICATE_CONFLICT", False),
            "WAREHOUSE_DESTINATION": destination,
            "WAREHOUSE_NAME": row["WAREHOUSE_NAME"],
            "CITY": city,
            "RETAIL_ID": sku,
            "SKU_NAME": row.get("SKU_NAME", ""),
            "F9_SOURCE": row.get("FORCED_SOURCE"),
            "MB_TOTAL_TARGET": row.get("MB_TOTAL_TARGET", 0),
            "PREDICTED_OPENING_INVENTORY": row["PREDICTED_OPENING_INVENTORY"],
            "PREDICTED_DEMAND": row["PREDICTED_DEMAND"],
            "CURRENT_INVENTORY": row["CURRENT_INVENTORY"],
            "MOV_ORIGINAL": row["MOV_ORIGINAL"],
            "REGLA_DEMANDA": row["REGLA_DEMANDA"],
            "CANTIDAD_OBJETIVO": target,
            "CANTIDAD_ASIGNADA": assigned_total,
            "CANTIDAD_FALTANTE": max(target - assigned_total, 0),
            "ES_INFALTABLE": row["ES_INFALTABLE"],
            "ES_GOLDEN": row["ES_GOLDEN"],
            "ES_ANCHOR": row["ES_ANCHOR"],
            "TIPO_PRIORIDAD_PRODUCTO": row["TIPO_PRIORIDAD_PRODUCTO"],
            "RANGO_PRIORIDAD_PRODUCTO": row["RANGO_PRIORIDAD_PRODUCTO"],
            "ES_GOLDEN_INFALTABLE": row["ES_GOLDEN_INFALTABLE"],
            "ES_KVI": row["ES_KVI"],
            "PRIORIDAD_TIENDA": row["PRIORIDAD_TIENDA"],
            "ES_STOCKOUT": row["ES_STOCKOUT"],
            "SIN_RUTA_COSTOS": row["SIN_RUTA_COSTOS"],
            "M3_POR_UNIDAD": m3_per_unit,
            "M3_OBJETIVO": target * m3_per_unit,
            "M3_ASIGNADO": m3_assigned,
            "CAPACIDAD_TIENDA_M3": capacity,
            "M3_CAPACIDAD_ANTES": cap_before,
            "M3_CAPACIDAD_DESPUES": cap_after,
            "EXCEDE_CAPACIDAD_EN_ESTA_LINEA": (
                assigned_total > 0 and cap_after > capacity + 1e-9
            ),
            "PASA_CAPACIDAD": passes_capacity,
            "TAREAS_ANTES": task_before,
            "TAREAS_GENERADAS": tasks_used - task_before,
            "TAREAS_ACUMULADAS": tasks_used,
            "PASA_TAREAS": passes_tasks,
            "ORIGENES_USADOS": " | ".join(
                f"{source}:{quantity}" for source, quantity in allocations
            ),
            "STORAGE": allocation_storage_summary(
                catalogs, allocations, sku, config.origin_warehouses
            ),
            "VALUE": allocation_value_summary(catalogs, allocations, sku),
            "TIPO_DE_CORTE": tipo_corte,
            "DETALLE_MOTIVO": detalle_motivo,
        })

        for source in config.origin_warehouses:
            info = origin_info[source]
            report_row.update(
                {
                    f"STOCK_BASE_{source}": info["base"],
                    f"NO_DISPONIBLE_{source}": info["unavailable"],
                    f"COPERNICO_NO_USABLE_{source}": info["copernico_unusable"],
                    f"RACKEADO_{source}": info["rackeado"],
                    f"STOCK_INICIAL_AJUSTADO_{source}": info["adjusted"],
                    f"STOCK_ANTES_{source}": origin_before[source],
                    f"BLOQUEO_REGIONAL_{source}": regional_blocks[source],
                    f"BLOQUEO_FRECUENCIA_{source}": schedule_blocks[source],
                    f"BLOQUEO_STORAGE_{source}": storage_blocks[source],
                    f"VALUE_{source}": source_value_category(catalogs, source, sku),
                    f"STORAGE_{source}": source_storage_type(catalogs, source, sku),
                    f"ASIGNADO_{source}": assigned_by_origin[source],
                    f"STOCK_REMANENTE_{source}": stock_remaining[(source, sku)],
                }
            )
        base_rows.append(compact_report_keys(report_row))

        if (
            stock_insufficient
            and assigned_total == 0
            and capacity_target > 0
            and not allow_partial
        ):
            deferred_stock_rows.append((row, report_row))

    # Segunda pasada: una vez atendidas todas las necesidades que cabían
    # completas, el stock todavía remanente vuelve a las tiendas diferidas en
    # su orden original de prioridad.
    for row, report_row in deferred_stock_rows:
        destination = row["WAREHOUSE_DESTINATION"]
        sku = row["RETAIL_ID"]
        target = row["CANTIDAD_OBJETIVO"]
        m3_per_unit = row["M3_POR_UNIDAD"]
        capacity = store_capacity_limit_m3(catalogs, config, destination)
        capacity_before = cap_used_normal[destination]
        capacity_remaining_m3 = max(capacity - capacity_before, 0.0)
        if m3_per_unit > 0:
            capacity_units = int(
                math.floor((capacity_remaining_m3 / m3_per_unit) + 1e-9)
            )
        else:
            capacity_units = target
        second_pass_target = min(target, max(capacity_units, 0))
        if second_pass_target <= 0:
            continue

        second_pass_before: dict[int, int] = {}
        second_pass_blocks: dict[int, bool] = {}
        second_pass_schedule_blocks: dict[int, bool] = {}
        second_pass_storage_blocks: dict[int, bool] = {}
        candidates: list[tuple[int, int]] = []
        remaining = second_pass_target
        for source in config.origin_warehouses:
            second_pass_before[source] = stock_remaining[(source, sku)]
            blocked = is_regional_block(
                catalogs,
                source,
                destination,
                sku,
                row["CITY_NORMALIZED"],
                row["ES_GOLDEN"],
            )
            schedule_blocked = is_schedule_blocked(catalogs, source, destination, sku)
            storage_blocked = is_storage_blocked(catalogs, source, destination, sku)
            second_pass_blocks[source] = blocked
            second_pass_schedule_blocks[source] = schedule_blocked
            second_pass_storage_blocks[source] = storage_blocked
            if blocked or schedule_blocked or storage_blocked:
                continue
            quantity = min(remaining, stock_remaining[(source, sku)])
            if quantity > 0:
                candidates.append((source, quantity))
                remaining -= quantity

        task_before_second_pass = tasks_used
        chunks = reserve_candidates(candidates, destination, sku)
        second_allocations = [(source, quantity) for source, quantity, owner in chunks]
        if not second_allocations:
            continue

        assigned_by_origin = {
            source: 0 for source in config.origin_warehouses
        }
        for source, quantity, owner in chunks:
            stock_remaining[(source, sku)] -= quantity
            assigned_by_origin[source] += quantity
            allocation_rows.append(
                {
                    "WAREHOUSE_DESTINATION": destination,
                    "WAREHOUSE_SOURCE": source,
                    "RETAIL_ID": sku,
                    "QUANTITY": int(quantity),
                    "OWNER_NAME": owner,
                    "PLANNED_DATE": "",
                    "ROUTE": 1,
                    "DELIVERY_PRIORITY": 1,
                    "CITY": row["CITY"],
                    "STORAGE": source_storage_type(catalogs, source, sku),
                    "VALUE": source_value_category(catalogs, source, sku),
                }
            )

        assigned = sum(quantity for _, quantity in second_allocations)
        assigned_m3 = assigned * m3_per_unit
        cap_used_normal[destination] += assigned_m3
        actual_m3_by_store[destination] += assigned_m3
        capacity_after = cap_used_normal[destination]
        if capacity_after >= capacity - 1e-9:
            cap_closed[destination] = True

        task_limited = sum(q for _, q in second_allocations) < sum(q for _, q in candidates)
        capacity_limited = second_pass_target < target
        blocked_stock = sum(
            second_pass_before[source]
            for source in config.origin_warehouses
            if second_pass_blocks[source]
        )
        schedule_blocked_stock = sum(
            second_pass_before[source]
            for source in config.origin_warehouses
            if second_pass_schedule_blocks[source]
            and not second_pass_blocks[source]
            and not second_pass_storage_blocks[source]
        )
        storage_blocked_stock = sum(
            second_pass_before[source]
            for source in config.origin_warehouses
            if second_pass_storage_blocks[source] and not second_pass_blocks[source]
        )
        copernico_unusable_stock = sum(
            source_stock_components(catalogs, source, sku)["copernico_unusable"]
            for source in config.origin_warehouses
            if not second_pass_blocks[source]
            and not second_pass_schedule_blocks[source]
            and not second_pass_storage_blocks[source]
        )
        copernico_reason = (
            dominant_copernico_reason(
                catalogs,
                sku,
                (
                    source
                    for source in config.origin_warehouses
                    if not second_pass_blocks[source]
                    and not second_pass_schedule_blocks[source]
                    and not second_pass_storage_blocks[source]
                ),
            )
            if copernico_unusable_stock > 0
            else None
        )
        if task_limited:
            tipo_corte = "OK PARCIAL - CORTE POR CAPACIDAD DE TAREAS"
            detalle_motivo = (
                f"Segunda pasada: asignadas {assigned} de {target}; "
                "se alcanzó el límite global de tareas"
            )
        elif capacity_limited and assigned >= second_pass_target:
            tipo_corte = "OK PARCIAL - CORTE POR CAPACIDAD DE TIENDA"
            detalle_motivo = (
                f"Segunda pasada: asignadas {assigned} de {target}; "
                "se agotó la capacidad restante de la tienda"
            )
        elif blocked_stock > 0:
            tipo_corte = "OK PARCIAL - BLOQUEO REGIONAL"
            detalle_motivo = (
                f"Segunda pasada: asignadas {assigned} de {target}; parte del "
                "stock permanece bloqueada por la regla regional explícita"
            )
        elif schedule_blocked_stock > 0:
            tipo_corte = "OK PARCIAL - BLOQUEO POR FRECUENCIA"
            detalle_motivo = (
                f"Segunda pasada: asignadas {assigned} de {target}; parte del "
                "stock está en un origen sin envío programado hoy según SCHEDULE"
            )
        elif storage_blocked_stock > 0:
            tipo_corte = "OK PARCIAL - BLOQUEO POR STORAGE"
            detalle_motivo = (
                f"Segunda pasada: asignadas {assigned} de {target}; parte del "
                "stock está bloqueada por la restricción de storage de CODEC"
            )
        elif copernico_unusable_stock > 0:
            tipo_corte = (
                "OK PARCIAL - CORTE POR COPÉRNICO"
                + (f" {copernico_reason}" if copernico_reason else "")
            )
            detalle_motivo = (
                f"Segunda pasada: asignadas {assigned} de {target}; "
                f"{copernico_unusable_stock:.0f} unidades adicionales excluidas "
                f"por COPÉRNICO ({copernico_reason or 'ubicación no usable'})"
            )
        else:
            tipo_corte = "OK PARCIAL - CORTE POR STOCK"
            detalle_motivo = (
                f"Segunda pasada: asignadas {assigned} de {target} con el stock "
                "remanente después de atender las solicitudes completas"
            )

        report_row.update(
            {
                "CANTIDAD_ASIGNADA": assigned,
                "CANTIDAD_FALTANTE": max(target - assigned, 0),
                "M3_ASIGNADO": assigned_m3,
                "M3_CAPACIDAD_ANTES": capacity_before,
                "M3_CAPACIDAD_DESPUES": capacity_after,
                "EXCEDE_CAPACIDAD_EN_ESTA_LINEA": False,
                "PASA_CAPACIDAD": not capacity_limited,
                "TAREAS_ANTES": task_before_second_pass,
                "TAREAS_GENERADAS": tasks_used - task_before_second_pass,
                "TAREAS_ACUMULADAS": tasks_used,
                "PASA_TAREAS": not task_limited,
                "ORIGENES_USADOS": " | ".join(
                    f"{source}:{quantity}"
                    for source, quantity in second_allocations
                ),
                "VALUE": allocation_value_summary(
                    catalogs,
                    second_allocations,
                    sku,
                ),
                "STORAGE": allocation_storage_summary(
                    catalogs,
                    second_allocations,
                    sku,
                    config.origin_warehouses,
                ),
                "TIPO_DE_CORTE": tipo_corte,
                "DETALLE_MOTIVO": detalle_motivo,
            }
        )
        for source in config.origin_warehouses:
            report_row.update(
                {
                    f"STOCK_ANTES_{source}": second_pass_before[source],
                    f"BLOQUEO_REGIONAL_{source}": second_pass_blocks[source],
                    f"BLOQUEO_FRECUENCIA_{source}": second_pass_schedule_blocks[
                        source
                    ],
                    f"VALUE_{source}": source_value_category(catalogs, source, sku),
                    f"STORAGE_{source}": source_storage_type(catalogs, source, sku),
                    f"ASIGNADO_{source}": assigned_by_origin[source],
                    f"STOCK_REMANENTE_{source}": stock_remaining[(source, sku)],
                }
            )

    capacity_rows: list[dict[str, Any]] = []
    destinations = sorted({row["WAREHOUSE_DESTINATION"] for row in base_rows})
    for destination in destinations:
        store = catalogs.stores.get(destination, {})
        capacity_rows.append(
            {
                "WAREHOUSE_DESTINATION": destination,
                "WAREHOUSE_NAME": store.get("warehouse_name", ""),
                "CITY": store.get("city", ""),
                "CAPACIDAD_M3": catalogs.store_capacity.get(
                    destination, config.default_store_capacity_m3
                ),
                "M3_CONTABILIZADO_CAPACIDAD": cap_used_normal[destination],
                "M3_TOTAL_ASIGNADO_INCLUYE_GOLDEN": actual_m3_by_store[destination],
                "CAPACIDAD_CERRADA": cap_closed[destination],
                "CAPACIDAD_SUPERADA_POR_LINEA": cap_crossed_by_line[destination],
            }
        )

    return PlanningResult(
        base_rows=base_rows,
        allocation_rows=allocation_rows,
        capacity_rows=capacity_rows,
        warnings=catalogs.warnings,
        tasks_used=tasks_used,
        max_tasks=config.max_tasks,
    )


# ---- Outputs --------------------------------------------------------------

def write_csv(path: Path, rows: list[dict[str, Any]], columns: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def enrich_rows_with_product_info(
    rows: list[dict[str, Any]],
    catalogs: Catalogs,
    sku_field: str = "RETAIL_ID",
    destination_field: str = "WAREHOUSE_DESTINATION",
) -> None:
    """Agrega PRODUCT_NAME, CATEGORY_NAME y SWA_POTENTIAL_GAIN_COUNTRY a cada fila; el
    SWA es informativo por fila (no sumar sin deduplicar por destino-SKU).
    """
    for row in rows:
        sku = row.get(sku_field)
        info = catalogs.product_catalog.get(sku, {}) if sku is not None else {}
        row["PRODUCT_NAME"] = info.get("PRODUCT_NAME", "")
        row["CATEGORY_NAME"] = info.get("CATEGORY_NAME", "")
        destination = row.get(destination_field)
        swa_key = (destination, sku) if destination is not None and sku is not None else None
        row["SWA_POTENTIAL_GAIN_COUNTRY"] = (
            catalogs.swa_potential_gain.get(swa_key, 0.0) if swa_key else 0.0
        )


def planned_date_for_storage(storage: Any, run_date: date) -> str:
    """Fecha de entrega obligatoria para Bulk, serializada como texto Excel.

    Room Temperature = D+1, Refrigerated = D+2 y Freezer = D+3. Cualquier
    storage vacío/no reconocido se trata conservadoramente como ambiente.
    El CSV ya transporta la fecha como texto; no se antepone apóstrofo porque
    DispatchTrack lo interpreta como un carácter literal e invalida el campo.
    """
    storage_norm = clean_text(storage).casefold()
    offset = 3 if "freez" in storage_norm else 2 if "refriger" in storage_norm else 1
    return (run_date + timedelta(days=offset)).strftime("%d-%m-%Y")


def apply_recibo_doble_split(
    rows: list[dict[str, Any]],
    catalogs: Catalogs,
    run_date: date,
) -> tuple[list[dict[str, Any]], list[str]]:
    """Mueve a D+2 las líneas más voluminosas del 831 en tiendas de RECIBO_DOBLE.

    Solo cambia ``PLANNED_DATE`` (nunca cantidades). El 444 siempre sale
    completo en D+1 y no se parte. Por tienda se suma lo que llega en D+1 del
    444 y del 831; si pasa el máximo, el 831 conserva en D+1 como mucho
    ``máximo - total del 444`` y el resto (líneas completas, de mayor a menor
    volumen) pasa a D+2. Devuelve (resumen por tienda partida, advertencias).
    """
    summary: list[dict[str, Any]] = []
    notes: list[str] = []
    if not catalogs.recibo_doble:
        return summary, notes
    day_one = (run_date + timedelta(days=1)).strftime("%d-%m-%Y")
    day_two = (run_date + timedelta(days=2)).strftime("%d-%m-%Y")
    eps = 1e-9

    total_444: dict[int, float] = defaultdict(float)
    lines_831: dict[int, dict[tuple[int, bool], list[dict[str, Any]]]] = defaultdict(
        lambda: defaultdict(list)
    )
    for row in rows:
        destination = row.get("WAREHOUSE_DESTINATION")
        if destination not in catalogs.recibo_doble:
            continue
        if str(row.get("PLANNED_DATE", "")) != day_one:
            continue
        source = row.get("WAREHOUSE_SOURCE")
        if source == 444:
            total_444[destination] += float(row.get("TOTAL_M3", 0.0) or 0.0)
        elif source == RECIBO_DOBLE_SPLIT_SOURCE:
            line_key = (int(row["RETAIL_ID"]), is_separate_venom_line(row))
            lines_831[destination][line_key].append(row)

    for destination in sorted(lines_831):
        limit = catalogs.recibo_doble[destination]
        sent_444 = total_444.get(destination, 0.0)
        lines = {
            key: (sum(float(r.get("TOTAL_M3", 0.0) or 0.0) for r in group), group)
            for key, group in lines_831[destination].items()
        }
        sent_831 = sum(volume for volume, _ in lines.values())
        if sent_444 + sent_831 <= limit + eps:
            continue
        budget = max(limit - sent_444, 0.0)
        remaining = sent_831
        moved_lines = 0
        for key, (volume, group) in sorted(
            lines.items(), key=lambda item: (-item[1][0], item[0])
        ):
            if remaining <= budget + eps:
                break
            for row in group:
                row["PLANNED_DATE"] = day_two
            remaining -= volume
            moved_lines += 1
        moved_volume = sent_831 - max(remaining, 0.0)
        item = {
            "TIENDA": destination,
            "MAXIMO_RECIBO_DOBLE": limit,
            "M3_444_D1": round(sent_444, 6),
            "M3_831_TOTAL": round(sent_831, 6),
            "M3_831_D1": round(max(remaining, 0.0), 6),
            "M3_831_D2": round(moved_volume, 6),
            "LINEAS_831_D1": len(lines) - moved_lines,
            "LINEAS_831_D2": moved_lines,
            "FECHA_D1": day_one,
            "FECHA_D2": day_two,
        }
        summary.append(item)
        if sent_444 > limit + eps:
            notes.append(
                f"RECIBO_DOBLE tienda {destination}: el 444 solo envía "
                f"{sent_444:,.3f} m³ en D+1 y supera el máximo de {limit:g}; "
                "el 444 no se parte, así que todo el 831 pasó a D+2."
            )
        if moved_volume > limit + eps:
            notes.append(
                f"RECIBO_DOBLE tienda {destination}: el remanente del 831 en "
                f"D+2 ({moved_volume:,.3f} m³) supera el máximo de {limit:g}."
            )
    return summary, notes


def enrich_operational_bulk_rows(
    rows: list[dict[str, Any]],
    catalogs: Catalogs,
    run_date: date,
    default_m3_per_unit: float | None = None,
    venom_regular_flow: bool = False,
) -> None:
    """Completa las columnas operativas requeridas en cada línea de Bulk.

    La fecha, tienda, storage real por origen y volumetría se calculan al final
    de la corrida para que todos los engines, incluidos los que agregan líneas
    después de Naked, publiquen exactamente el mismo contrato de salida.
    """
    fallback_m3 = (
        CONFIG.default_m3_per_unit
        if default_m3_per_unit is None
        else float(default_m3_per_unit)
    )
    for row in rows:
        source = to_id(row.get("WAREHOUSE_SOURCE"), "Bulk.WAREHOUSE_SOURCE", True)
        destination = to_id(
            row.get("WAREHOUSE_DESTINATION"), "Bulk.WAREHOUSE_DESTINATION", True
        )
        sku = to_id(row.get("RETAIL_ID"), "Bulk.RETAIL_ID", True)
        quantity = max(to_float(row.get("QUANTITY"), 0.0), 0.0)
        store = catalogs.stores.get(destination, {}) if destination is not None else {}
        storage = (
            source_storage_type(catalogs, source, sku)
            if source is not None and sku is not None
            else clean_text(row.get("STORAGE")) or "Room Temperature"
        )
        if source in RECIBO_DOBLE_ROOM_TEMP_SOURCES:
            # 444 y 831 solo manejan Room Temperature (D+1), aunque el
            # catálogo marque refrigerado o congelado.
            storage = ROOM_TEMPERATURE
        m3_per_unit = (
            catalogs.volume_m3.get(sku, fallback_m3)
            if sku is not None
            else fallback_m3
        )
        row["WAREHOUSE_NAME"] = store.get("warehouse_name", "")
        row["STORAGE"] = storage
        row["TOTAL_M3"] = round(quantity * float(m3_per_unit), 6)
        # Venom es una reposición post-planeación: independientemente del
        # storage, se programa cuatro días después de la corrida. Las líneas
        # restantes conservan el calendario por storage.
        # Con venom_regular_flow (toggle de CODEC) Venom se suma a la
        # transferencia regular: misma fecha que el resto y misma línea.
        if "VENOM" in str(row.get("PLANNING_REASON", "")).upper() and not venom_regular_flow:
            row["PLANNED_DATE"] = (run_date + timedelta(days=4)).strftime("%d-%m-%Y")
        else:
            row["PLANNED_DATE"] = planned_date_for_storage(storage, run_date)
            if venom_regular_flow:
                row[VENOM_REGULAR_FLOW_COLUMN] = "VENOM" in str(
                    row.get("PLANNING_REASON", "")
                ).upper()


def excel_safe(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, float) and not math.isfinite(value):
        return ""
    return value


def write_rectangular_sheet(
    workbook,
    worksheet,
    headers: list[str],
    rows: Iterable[dict[str, Any]],
    header_format,
    boolean_format,
) -> int:
    worksheet.write_row(0, 0, headers, header_format)
    row_count = 0
    max_width = [len(header) for header in headers]
    for row_number, record in enumerate(rows, start=1):
        row_count += 1
        values = [excel_safe(record.get(header, "")) for header in headers]
        for column, value in enumerate(values):
            if isinstance(value, bool):
                worksheet.write_boolean(row_number, column, value, boolean_format)
            else:
                worksheet.write(row_number, column, value)
            max_width[column] = min(max(max_width[column], len(str(value))), 42)
    if row_count:
        worksheet.autofilter(0, 0, row_count, len(headers) - 1)
    worksheet.freeze_panes(1, 0)
    for column, width in enumerate(max_width):
        worksheet.set_column(column, column, max(width + 2, 10))
    return row_count


def planning_target_totals(rows: list[dict[str, Any]]) -> tuple[int, float]:
    """Cuenta la necesidad original una vez, sin sumar de nuevo el corte de Naked."""
    doi = Counter()
    full_target = Counter()
    volumes = {}
    units, m3 = 0, 0.0
    for row in rows:
        target = int(row.get("CANTIDAD_OBJETIVO", 0) or 0)
        if row.get("REGLA_DEMANDA") == "FOUNTAIN9_DOI" or row.get("MB_TOTAL_TARGET", 0):
            key = (row["WAREHOUSE_DESTINATION"], row["RETAIL_ID"])
            if row.get("REGLA_DEMANDA") == "FOUNTAIN9_DOI":
                doi[key] += target
            else:
                full_target[key] = max(full_target[key], int(row["MB_TOTAL_TARGET"]))
            volumes[key] = float(row.get("M3_POR_UNIDAD", 0) or 0)
        else:
            units += target
            m3 += float(row.get("M3_OBJETIVO", 0) or 0)
    for key in doi.keys() | full_target.keys():
        target = max(doi[key], full_target[key])
        units += target
        m3 += target * volumes[key]
    return units, m3


def write_planning_report(
    path: Path,
    result: PlanningResult,
    config: Config,
    run_date: date,
    input_filename: str,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(str(path), {"constant_memory": True})
    try:
        title_format = workbook.add_format(
            {
                "bold": True,
                "font_size": 16,
                "font_color": "#FFFFFF",
                "bg_color": "#222222",
                "align": "left",
                "valign": "vcenter",
            }
        )
        section_format = workbook.add_format(
            {"bold": True, "font_color": "#FFFFFF", "bg_color": "#FF5A5F"}
        )
        header_format = workbook.add_format(
            {
                "bold": True,
                "font_color": "#FFFFFF",
                "bg_color": "#333333",
                "border": 1,
                "text_wrap": True,
                "valign": "top",
            }
        )
        boolean_format = workbook.add_format({"align": "center"})
        integer_format = workbook.add_format({"num_format": "#,##0"})
        decimal_format = workbook.add_format({"num_format": "0.000000"})

        audit = getattr(result, "fountain9_audit", [])
        if audit:
            audit_headers = list(dict.fromkeys(key for row in audit for key in row))
            sheet = workbook.add_worksheet("AUDITORIA_FOUNTAIN9")
            for col, header in enumerate(audit_headers):
                sheet.write(0, col, header, header_format)
            for index, row in enumerate(audit, 1):
                for col, header in enumerate(audit_headers):
                    sheet.write(index, col, excel_safe(row.get(header, "")))
            sheet.freeze_panes(1, 0)
            sheet.autofilter(0, 0, len(audit), len(audit_headers) - 1)
            sheet.set_column(0, len(audit_headers) - 1, 24)

        status_counts = Counter(row["TIPO_DE_CORTE"] for row in result.base_rows)
        units_by_source = Counter()
        tasks_by_source = Counter()
        for row in result.allocation_rows:
            source = row["WAREHOUSE_SOURCE"]
            units_by_source[source] += row["QUANTITY"]
            tasks_by_source[source] += 1

        target_units, _ = planning_target_totals(result.base_rows)
        assigned_units = sum(row["CANTIDAD_ASIGNADA"] for row in result.base_rows)
        total_input_rows = sum(
            row.get("CANTIDAD_FILAS_INPUT", 1) for row in result.base_rows
        )
        duplicate_keys = sum(
            row.get("CANTIDAD_FILAS_INPUT", 1) > 1 for row in result.base_rows
        )
        conflicting_duplicate_keys = sum(
            bool(row.get("DUPLICADO_CONFLICTIVO", False)) for row in result.base_rows
        )
        metrics = [
            ("BUILD", getattr(result, "build", "")),
            ("FECHA_EJECUCION", run_date.strftime("%d-%m-%Y")),
            ("ARCHIVO_INPUT", input_filename),
            ("ORIGENES_CONFIGURADOS", ", ".join(map(str, config.origin_warehouses))),
            ("FILAS_CSV_INPUT", total_input_rows),
            ("REQUERIMIENTOS_UNICOS", len(result.base_rows)),
            ("FILAS_DUPLICADAS_CONSOLIDADAS", total_input_rows - len(result.base_rows)),
            ("LLAVES_DESTINO_SKU_DUPLICADAS", duplicate_keys),
            ("LLAVES_DUPLICADAS_CONFLICTIVAS", conflicting_duplicate_keys),
            (
                "REQUERIMIENTOS_CON_DEMANDA",
                sum(row["CANTIDAD_OBJETIVO"] > 0 for row in result.base_rows),
            ),
            ("UNIDADES_OBJETIVO", target_units),
            ("UNIDADES_ASIGNADAS", assigned_units),
            ("UNIDADES_FALTANTES", max(target_units - assigned_units, 0)),
            ("TAREAS_GENERADAS", result.tasks_used),
            ("MAX_TASKS", result.max_tasks),
            ("ADVERTENCIAS_DATOS", len(result.warnings)),
            (
                "CATALOGO_COMBINACIONES_LEIDAS",
                int(getattr(result, "catalog_universe_count", 0) or 0),
            ),
            (
                "CATALOGO_SANO_SIN_ENVIO",
                int(getattr(result, "catalog_healthy_count", 0) or 0),
            ),
        ]
        catalog_integrity = getattr(result, "catalog_integrity", {}) or {}
        metrics.extend(
            [
                ("CATALOGO_FILAS_LEIDAS", int(catalog_integrity.get("catalog_rows_read", 0) or 0)),
                ("CATALOGO_FILAS_VALIDAS", int(catalog_integrity.get("catalog_rows_valid", 0) or 0)),
                ("CATALOGO_FILAS_INVALIDAS", int(catalog_integrity.get("catalog_rows_invalid", 0) or 0)),
                ("CATALOGO_DUPLICADOS_CONSOLIDADOS", int(catalog_integrity.get("catalog_duplicate_pairs", 0) or 0)),
                ("CATALOGO_COMBINACIONES_UNICAS", int(catalog_integrity.get("catalog_unique_pairs", 0) or 0)),
            ]
        )

        summary = workbook.add_worksheet("RESUMEN")
        summary.hide_gridlines(2)
        summary.set_row(0, 28)
        summary.merge_range("A1:I1", "REPORTE DE PLANEACIÓN DE TRANSFERENCIAS", title_format)
        summary.write("A3", "MÉTRICAS", section_format)
        summary.write("D3", "TIPO DE CORTE", section_format)
        summary.write("G3", "ASIGNACIÓN POR SOURCE", section_format)
        for index, (metric, value) in enumerate(metrics, start=3):
            summary.write(index, 0, metric)
            summary.write(index, 1, value, integer_format if isinstance(value, int) else None)
        for index, (status, count) in enumerate(sorted(status_counts.items()), start=3):
            summary.write(index, 3, status)
            summary.write(index, 4, count, integer_format)
        for index, source in enumerate(config.origin_warehouses, start=3):
            summary.write(index, 6, source)
            summary.write(index, 7, tasks_by_source[source], integer_format)
            summary.write(index, 8, units_by_source[source], integer_format)
        summary.write(2, 7, "TAREAS", section_format)
        summary.write(2, 8, "UNIDADES", section_format)
        summary.set_column("A:A", 32)
        summary.set_column("B:B", 20)
        summary.set_column("D:D", 48)
        summary.set_column("E:E", 14)
        summary.set_column("G:I", 18)

        capacity_start = max(len(metrics), len(status_counts), len(config.origin_warehouses)) + 6
        summary.write(capacity_start, 0, "CAPACIDAD POR TIENDA", section_format)
        capacity_headers = list(result.capacity_rows[0]) if result.capacity_rows else []
        if capacity_headers:
            for col, header in enumerate(capacity_headers):
                summary.write(capacity_start + 1, col, header, header_format)
            for r_index, record in enumerate(result.capacity_rows, start=capacity_start + 2):
                for col, header in enumerate(capacity_headers):
                    value = record.get(header, "")
                    fmt = decimal_format if "M3" in header else None
                    summary.write(r_index, col, excel_safe(value), fmt)

        warning_start = capacity_start + len(result.capacity_rows) + 4
        summary.write(warning_start, 0, "ADVERTENCIAS DE CALIDAD", section_format)
        if result.warnings:
            for idx, warning in enumerate(result.warnings, start=warning_start + 1):
                summary.write(idx, 0, warning)
        else:
            summary.write(warning_start + 1, 0, "Sin advertencias")

        base = workbook.add_worksheet("BASE_TRANSFERS")
        base.hide_gridlines(2)
        base_headers = list(dict.fromkeys(k for row in result.base_rows for k in row))
        if base_headers:
            base_count = write_rectangular_sheet(
                workbook,
                base,
                base_headers,
                result.base_rows,
                header_format,
                boolean_format,
            )
            status_col = base_headers.index("TIPO_DE_CORTE")
            base.conditional_format(
                1,
                status_col,
                base_count,
                status_col,
                {
                    "type": "text",
                    "criteria": "begins with",
                    "value": "OK",
                    "format": workbook.add_format(
                        {"bg_color": "#C6EFCE", "font_color": "#006100"}
                    ),
                },
            )
            base.conditional_format(
                1,
                status_col,
                base_count,
                status_col,
                {
                    "type": "text",
                    "criteria": "containing",
                    "value": "CORTE",
                    "format": workbook.add_format(
                        {"bg_color": "#FFC7CE", "font_color": "#9C0006"}
                    ),
                },
            )

        # Las combinaciones sanas de CATALOGO se generan en streaming por el
        # pipeline. Antes quedaban sólo como CSV dentro del ZIP, por lo que
        # parecían "desaparecer" del reporte. Se incorporan como una pestaña
        # ligera y filtrable sin añadirlas a base_rows ni duplicar memoria.
        healthy_path_raw = getattr(result, "catalog_healthy_path", None)
        healthy_path = Path(healthy_path_raw) if healthy_path_raw else None
        if healthy_path and healthy_path.exists():
            healthy = workbook.add_worksheet("CATALOGO_SANO")
            healthy.hide_gridlines(2)
            with healthy_path.open("r", encoding="utf-8-sig", newline="") as handle:
                reader = csv.DictReader(handle)
                headers = list(reader.fieldnames or [])
                if headers:
                    write_rectangular_sheet(
                        workbook,
                        healthy,
                        headers,
                        reader,
                        header_format,
                        boolean_format,
                    )

        detail = workbook.add_worksheet("DETALLE_ASIGNACION")
        detail.hide_gridlines(2)
        write_rectangular_sheet(
            workbook,
            detail,
            OWNER_REPORT_COLUMNS,
            result.allocation_rows,
            header_format,
            boolean_format,
        )
    finally:
        workbook.close()


def consolidate_operational_rows(rows):
    grouped = {}
    for row in rows:
        # Venom es una transferencia independiente: aun cuando comparta
        # origen, destino y SKU con otro engine debe conservar su propia línea
        # operativa y su PLANNED_DATE +4.
        is_venom = is_separate_venom_line(row)
        key = (
            row["WAREHOUSE_SOURCE"],
            row["WAREHOUSE_DESTINATION"],
            row["RETAIL_ID"],
            is_venom,
        )
        if key not in grouped:
            grouped[key] = dict(row)
        else:
            for column in ("PLANNED_DATE", "ROUTE", "DELIVERY_PRIORITY", "STORAGE", "OWNER_NAME"):
                if str(grouped[key].get(column, "")) != str(row.get(column, "")):
                    raise ValueError(f"Bulk incompatible en {key}: {column}")
            grouped[key]["QUANTITY"] += row["QUANTITY"]
    return list(grouped.values())


def create_output_files(
    result: PlanningResult,
    config: Config,
    run_date: date,
    input_filename: str,
    output_dir: Path,
) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    report_path = output_dir / f"Reporte_Planeacion_{run_date:%d-%m-%Y}.xlsx"
    write_planning_report(report_path, result, config, run_date, input_filename)
    paths = [report_path]

    rows_by_source: dict[int, list[dict[str, Any]]] = defaultdict(list)
    for row in result.allocation_rows:
        rows_by_source[row["WAREHOUSE_SOURCE"]].append(row)

    for source in config.origin_warehouses:
        rows = rows_by_source.get(source, [])
        if not rows:
            continue
        if source in OWNER_SPLIT_SOURCES:
            rows_by_owner: dict[str, list[dict[str, Any]]] = defaultdict(list)
            for row in rows:
                owner = normalize_header(row.get("OWNER_NAME"))
                if owner:
                    rows_by_owner[owner].append(row)
            for owner, owner_rows in sorted(rows_by_owner.items()):
                path = output_dir / (
                    f"BulkCD_{source}_{safe_filename(owner)}.csv"
                )
                write_csv(path, consolidate_operational_rows(owner_rows), OUTPUT_COLUMNS)
                paths.append(path)
        else:
            path = output_dir / f"BulkCD_{source}.csv"
            write_csv(path, consolidate_operational_rows(rows), OUTPUT_COLUMNS)
            paths.append(path)
    return paths

