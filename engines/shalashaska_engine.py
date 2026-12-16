"""Shalashaska Engine — evacuación de inventario próximo a caducar.

Posición: después de Naked, antes de Solidus.
Entrada: POR_MERMAR (origen-SKU con vencimiento próximo), SHARE_VENTAS y ADU de CATALOGO.
Salida: filas de asignación del remanente a las tiendas planeadas ese día,
repartido por SHARE_VENTAS.
Regla clave: respeta stock, capacidad y tareas globales; POR_MERMAR no se usa
como stock mandante.
"""

from __future__ import annotations

from collections import Counter
from datetime import date, datetime
from pathlib import Path
from typing import Any
import math

import openpyxl

import modelo_abasto as engine


SHALASHASKA_REASON = "EVACUACIÓN · SHALASHASKA ENGINE"
SHALASHASKA_CUT = "ENVIADOS POR SHALASHASKA ENGINE"

# Categorías (CATEGORY_NAME de la hoja DATA) que Shalashaska no envía salvo que
# CODEC las permita. Se compara el nombre completo, sin acentos ni mayúsculas;
# acepta el plural.
SENSITIVE_CATEGORIES: frozenset[str] = frozenset({"HUEVO"})

# Origen -> ciudad (normalizada) que siempre queda activa si el origen está
# seleccionado: evita mandar merma próxima a caducar a ciudades lejanas.
FORCED_CITY_BY_ORIGIN: dict[int, str] = {
    444: engine.CDMX, 811: engine.CDMX, 831: engine.CDMX, 834: engine.CDMX,
    425: engine.GDL,
    856: engine.MTY, 49: engine.MTY,
}


def shalashaska_forced_cities(origins: tuple[int, ...] | list[int]) -> set[str]:
    """Ciudades (CDMX/GDL/MTY) que no pueden desactivarse según los orígenes."""
    return {FORCED_CITY_BY_ORIGIN[o] for o in origins if o in FORCED_CITY_BY_ORIGIN}


def fold_category(value: Any) -> str:
    """Nombre de categoría sin acentos, en mayúsculas y sin espacios sobrantes."""
    import unicodedata

    raw = "" if value is None else str(value)
    folded = "".join(
        ch for ch in unicodedata.normalize("NFKD", raw) if not unicodedata.combining(ch)
    )
    return " ".join(folded.upper().split())


def is_sensitive_category(category: Any, sensitive: frozenset[str]) -> bool:
    name = fold_category(category)
    return bool(name) and (name in sensitive or (name.endswith("S") and name[:-1] in sensitive))


def empty_shalashaska_summary(enabled: bool) -> dict[str, Any]:
    return {
        "enabled": enabled,
        "candidate_origin_skus": 0,
        "origin_skus_sent": 0,
        "origin_skus_fully_evacuated": 0,
        "tasks_before": 0,
        "tasks_added": 0,
        "tasks_after": 0,
        "units_reported": 0,
        "units_at_risk": 0,
        "units_eligible_after_stock": 0,
        "units_evacuated": 0,
        "units_not_evacuated": 0,
        "units_capped_by_stock": 0,
        "value_at_risk": 0.0,
        "value_protected": 0.0,
        "m3_added": 0.0,
        "stores": 0,
        "products": 0,
        "skipped_origin_not_selected": 0,
        "skipped_excluded_sku": 0,
        "skipped_no_store": 0,
        "skipped_no_adu": 0,
        "skipped_no_capacity": 0,
        "skipped_task_limit": 0,
        "skipped_regional_block": 0,
        "skipped_schedule_block": 0,
        "skipped_city_not_allowed": 0,
        "skipped_sensitive_category": 0,
        "units_sensitive_excluded": 0,
        "sensitive_unclassified": 0,
        "units_held_back_by_fraction": 0,
        "stores_without_positive_roq": 0,
        # Tope por tienda (lo que alcanza a vender antes de caducar / DOH máximo).
        "skipped_sell_through_cap": 0,
        "units_not_placed": 0,
        "units_not_placed_task_limited": 0,
        "skus_truncated_by_tasks": 0,
        "max_doh_per_store": None,
        "max_store_share": None,
        "task_limited_max_doh": None,
        "skus_capped_by_task_doh": 0,
        "units_held_by_concentration_cap": 0,
        "allowed_cities": [],
        "evacuation_fraction": 1.0,
    }


def _parse_date(value: Any, field_name: str) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = engine.clean_text(value)
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"{field_name}: fecha inválida {value!r}")


def load_expiring_inventory(database_path: Path) -> list[dict[str, Any]]:
    """Lee y consolida POR_MERMAR por origen-SKU sin usarla como stock mandante."""
    workbook = openpyxl.load_workbook(database_path, read_only=True, data_only=True)
    try:
        if "POR_MERMAR" not in workbook.sheetnames:
            raise ValueError(
                "Shalashaska Engine requiere la pestaña POR_MERMAR con las columnas "
                "WAREHOUSE_ID, PRODUCT_ID, STOCK_AVAILABLE, VALUE_STOCK, "
                "ARRIVAL_DATE y EXPIRATION_DATE."
            )
        consolidated: dict[tuple[int, int], dict[str, Any]] = {}
        for row in engine.iter_sheet_records(
            workbook,
            "POR_MERMAR",
            [
                "WAREHOUSE_ID",
                "PRODUCT_ID",
                "STOCK_AVAILABLE",
                "VALUE_STOCK",
                "ARRIVAL_DATE",
                "EXPIRATION_DATE",
            ],
        ):
            source = engine.to_id(
                row["WAREHOUSE_ID"], "POR_MERMAR.WAREHOUSE_ID", True
            )
            sku = engine.to_id(row["PRODUCT_ID"], "POR_MERMAR.PRODUCT_ID", True)
            if source is None or sku is None:
                continue
            stock = max(int(math.floor(engine.to_float(row["STOCK_AVAILABLE"], 0.0))), 0)
            if stock <= 0:
                continue
            value = max(engine.to_float(row["VALUE_STOCK"], 0.0), 0.0)
            arrival = _parse_date(row["ARRIVAL_DATE"], "POR_MERMAR.ARRIVAL_DATE")
            expiration = _parse_date(
                row["EXPIRATION_DATE"], "POR_MERMAR.EXPIRATION_DATE"
            )
            key = (source, sku)
            if key not in consolidated:
                consolidated[key] = {
                    "WAREHOUSE_SOURCE": source,
                    "RETAIL_ID": sku,
                    "STOCK_AVAILABLE": 0,
                    "VALUE_STOCK": 0.0,
                    "ARRIVAL_DATE": arrival,
                    "EXPIRATION_DATE": expiration,
                    "LOTS": 0,
                }
            item = consolidated[key]
            item["STOCK_AVAILABLE"] += stock
            item["VALUE_STOCK"] += value
            item["ARRIVAL_DATE"] = min(item["ARRIVAL_DATE"], arrival)
            item["EXPIRATION_DATE"] = min(item["EXPIRATION_DATE"], expiration)
            item["LOTS"] += 1
        return list(consolidated.values())
    finally:
        workbook.close()


def _priority_key(option: dict[str, Any]) -> tuple[Any, ...]:
    return (
        option["product_priority_rank"],
        0 if math.isfinite(option["current_doh"]) else 1,
        option["current_doh"],
        option["priority"],
        -option["share"],
        option["destination"],
    )


def _level_doh(
    total: int,
    options: list[dict[str, Any]],
    capacity_left: dict[int, int],
    target_doh: float,
) -> Counter[int]:
    """Reparte unidades una a una hacia el menor DOH hasta el objetivo seguro."""
    allocations: Counter[int] = Counter()
    remaining = int(total)
    while remaining > 0:
        eligible = [
            option
            for option in options
            if option["adu"] > 0
            and capacity_left[option["destination"]] > 0
            and (
                option["current_inventory"]
                + allocations[option["destination"]]
            )
            / option["adu"]
            < target_doh - 1e-9
        ]
        if not eligible:
            break
        selected = min(
            eligible,
            key=lambda option: (
                (
                    option["current_inventory"]
                    + allocations[option["destination"]]
                )
                / option["adu"],
                *_priority_key(option),
            ),
        )
        destination = selected["destination"]
        allocations[destination] += 1
        capacity_left[destination] -= 1
        remaining -= 1
    return allocations


def _share_distribution(
    total: int,
    options: list[dict[str, Any]],
    capacity_left: dict[int, int],
) -> Counter[int]:
    """Distribuye remanentes por share con enteros y reasignación de residuos."""
    allocations: Counter[int] = Counter()
    remaining = int(total)
    while remaining > 0:
        active = [
            option
            for option in options
            if capacity_left[option["destination"]] > 0
        ]
        if not active:
            break
        total_weight = sum(max(option["share"], 0.0) for option in active)
        if total_weight <= 0:
            weights = {option["destination"]: 1.0 for option in active}
            total_weight = float(len(active))
        else:
            weights = {
                option["destination"]: max(option["share"], 0.0)
                for option in active
            }
        raw = {
            option["destination"]: remaining
            * weights[option["destination"]]
            / total_weight
            for option in active
        }
        placed = 0
        for option in active:
            destination = option["destination"]
            quantity = min(
                int(math.floor(raw[destination] + 1e-12)),
                capacity_left[destination],
            )
            if quantity > 0:
                allocations[destination] += quantity
                capacity_left[destination] -= quantity
                placed += quantity
        remaining -= placed
        if remaining <= 0:
            break
        ranked = sorted(
            active,
            key=lambda option: (
                -(raw.get(option["destination"], 0.0) % 1),
                *_priority_key(option),
            ),
        )
        progressed = False
        for option in ranked:
            if remaining <= 0:
                break
            destination = option["destination"]
            if capacity_left[destination] <= 0:
                continue
            allocations[destination] += 1
            capacity_left[destination] -= 1
            remaining -= 1
            progressed = True
        if not progressed:
            break
    return allocations


def apply_shalashaska_engine(
    result,
    catalogs,
    config: engine.Config,
    expiring_rows: list[dict[str, Any]],
    catalog_adu: dict[tuple[int, int], float],
    closed_store_ids: set[int],
    blocked_cities: tuple[str, ...],
    store_shares: dict[int, float],
    *,
    run_date: date,
    target_doh: float,
    reason_column: str = "PLANNING_REASON",
    allowed_cities: set[str] | None = None,
    allowed_cities_by_source: dict[int, set[str]] | None = None,
    planned_destinations: set[int] | None = None,
    non_natural_keys: set[tuple[int, int]] | None = None,
    evacuation_fraction: float = 1.0,
    excluded_categories: frozenset[str] = frozenset(),
    max_doh_per_store: float | None = None,
    no_adu_max_units: int = 3,
    max_store_share: float | None = None,
    task_limited_max_doh: float | None = None,
) -> dict[str, Any]:
    """Evacúa inventario próximo a caducar sin rebasar restricciones globales.

    allowed_cities: compatibilidad para llamadas anteriores; ciudades a las que
    puede enviar si no se recibe una regla por origen (None = todas).
    allowed_cities_by_source: ciudades permitidas para cada origen de merma.
    planned_destinations: universo diario de tiendas. Si se recibe, una tienda
    es candidata por estar planeada hoy, sin exigir que tenga el mismo SKU ni
    una transferencia previa desde el mismo origen.
    non_natural_keys: compatibilidad para el comportamiento anterior, donde
    mínimos/hardcodes no abrían una ruta para merma.
    evacuation_fraction: porción de la merma reportada que se envía (1.0 = toda).
    excluded_categories: categorías sensibles que no se envían.
    max_doh_per_store: tope por tienda. Cada tienda recibe como máximo lo que
    vende en min(max_doh_per_store, días a caducidad − 1) menos su posición
    (stock + planeado + incoming). None desactiva el tope. Lo que no cabe se
    queda en el origen y se reporta (units_not_placed); nunca se concentra en
    las pocas tiendas que sobreviven a un corte por tareas.
    no_adu_max_units: tope para tiendas sin ADU (descontando su posición).
    max_store_share: tope de concentración. Ninguna tienda recibe más de esta
    fracción de las unidades evacuables de un SKU, salvo que haya tan pocas
    tiendas elegibles que se necesite más para repartirlo (mínimo 1/N con N
    tiendas elegibles). Se calcula sobre las tiendas elegibles ANTES de recortar
    por tareas, así un corte por tareas no puede volcar todo el SKU en la
    tienda que sobrevive. None desactiva el tope.
    task_limited_max_doh: solo cuando un SKU se corta por tareas, ninguna tienda
    recibe más de lo que cubre este DOH (ADU × DOH − inventario − incoming; sin
    ADU, no_adu_max_units). Con pocas tareas el % por tienda aún permite miles de
    piezas en un destino; este tope es absoluto. Lo que no cabe se queda en el
    origen y se reporta. None lo desactiva.
    """
    if target_doh <= 0:
        raise ValueError("Shalashaska: el DOH objetivo debe ser mayor a cero.")
    if not 0 < evacuation_fraction <= 1:
        raise ValueError("Shalashaska: la fracción de evacuación debe estar en (0, 1].")
    summary = empty_shalashaska_summary(True)
    summary["tasks_before"] = result.tasks_used
    summary["evacuation_fraction"] = float(evacuation_fraction)
    summary["max_doh_per_store"] = max_doh_per_store
    summary["max_store_share"] = max_store_share
    summary["task_limited_max_doh"] = task_limited_max_doh
    summary["allowed_cities"] = sorted(allowed_cities) if allowed_cities is not None else []
    non_natural_keys = non_natural_keys or set()
    # Trazabilidad: una fila por origen-SKU reportado en POR_MERMAR, con el
    # motivo por el que no se envió (o no se envió completo).
    trace: dict[tuple[int, int], dict[str, Any]] = {}

    blocked_city_set = set(blocked_cities)

    consumed_stock: Counter[tuple[int, int]] = Counter()
    planned_incoming: Counter[tuple[int, int]] = Counter()
    routed_destinations_by_source: dict[int, set[int]] = {
        source: set() for source in config.origin_warehouses
    }
    for allocation in result.allocation_rows:
        consumed_stock[
            (int(allocation["WAREHOUSE_SOURCE"]), int(allocation["RETAIL_ID"]))
        ] += int(allocation["QUANTITY"])
        planned_incoming[
            (int(allocation["WAREHOUSE_DESTINATION"]), int(allocation["RETAIL_ID"]))
        ] += int(allocation["QUANTITY"])
        source = int(allocation["WAREHOUSE_SOURCE"])
        destination = int(allocation["WAREHOUSE_DESTINATION"])
        allocation_key = (destination, int(allocation["RETAIL_ID"]))
        if (
            planned_destinations is None
            and allocation_key in non_natural_keys
            and "SOLIDUS" not in str(allocation.get(reason_column, ""))
        ):
            # Un mínimo (hardcode) no da derecho a recibir merma: la tienda debe
            # tener un ROQ positivo de Fountain9.
            summary["stores_without_positive_roq"] += 1
            continue
        city_norm = catalogs.stores.get(destination, {}).get("city_norm", "")
        source_cities = (
            allowed_cities_by_source.get(source)
            if allowed_cities_by_source is not None
            else allowed_cities
        )
        if source_cities is not None and city_norm not in source_cities:
            summary["skipped_city_not_allowed"] += 1
            continue
        if (
            source in routed_destinations_by_source
            and destination not in closed_store_ids
            and city_norm not in blocked_city_set
        ):
            routed_destinations_by_source[source].add(destination)

    # La merma no se limita a la misma ruta/SKU que abrió Fountain9: cualquier
    # tienda que ya se planea hoy puede recibirla. El fallback preserva la
    # conducta anterior para integraciones que aún no pasan el universo diario.
    destination_universe = (
        set(planned_destinations)
        if planned_destinations is not None
        else set().union(*routed_destinations_by_source.values())
    )

    candidates: list[dict[str, Any]] = []
    for row in expiring_rows:
        source = int(row["WAREHOUSE_SOURCE"])
        sku = int(row["RETAIL_ID"])
        risk_units = int(row["STOCK_AVAILABLE"])
        summary["units_reported"] += risk_units
        trace_row = {
            "WAREHOUSE_SOURCE": source,
            "RETAIL_ID": sku,
            "UNIDADES_EN_RIESGO": risk_units,
            "VALOR_EN_RIESGO": round(float(row["VALUE_STOCK"]), 2),
            "FECHA_LLEGADA": row["ARRIVAL_DATE"].isoformat(),
            "FECHA_CADUCIDAD": row["EXPIRATION_DATE"].isoformat(),
            "DIAS_A_CADUCIDAD": (row["EXPIRATION_DATE"] - run_date).days,
            "UNIDADES_ELEGIBLES": 0,
            "UNIDADES_PLANEADAS": 0,
            "TIENDAS_ELEGIBLES": 0,
            "LIMITADO_POR_TAREAS": False,
            "TOPE_DOH_POR_TAREAS": False,
            "TOPE_POR_TIENDA_U": "",
            "MOTIVO_NO_ENVIO": "",
        }
        trace[(source, sku)] = trace_row
        if source not in config.origin_warehouses:
            summary["skipped_origin_not_selected"] += 1
            trace_row["MOTIVO_NO_ENVIO"] = "ORIGEN_NO_SELECCIONADO"
            continue
        if sku in catalogs.excluded_products:
            summary["skipped_excluded_sku"] += 1
            trace_row["MOTIVO_NO_ENVIO"] = "SKU_EXCLUIDO"
            continue
        if excluded_categories:
            category = catalogs.product_catalog.get(sku, {}).get("CATEGORY_NAME", "")
            if not fold_category(category):
                summary["sensitive_unclassified"] += 1
            elif is_sensitive_category(category, excluded_categories):
                summary["skipped_sensitive_category"] += 1
                summary["units_sensitive_excluded"] += risk_units
                trace_row["MOTIVO_NO_ENVIO"] = "CATEGORIA_SENSIBLE"
                continue
        summary["units_at_risk"] += risk_units
        summary["value_at_risk"] += float(row["VALUE_STOCK"])
        stock_info = engine.source_stock_components(catalogs, source, sku)
        remaining_stock = max(
            int(stock_info["adjusted"]) - consumed_stock[(source, sku)], 0
        )
        sendable_units = int(math.floor(risk_units * evacuation_fraction + 1e-9))
        summary["units_held_back_by_fraction"] += risk_units - sendable_units
        eligible_units = min(sendable_units, remaining_stock)
        summary["units_capped_by_stock"] += max(sendable_units - eligible_units, 0)
        trace_row["UNIDADES_ELEGIBLES"] = eligible_units
        if eligible_units <= 0:
            trace_row["MOTIVO_NO_ENVIO"] = (
                "FRACCION_EVACUACION" if sendable_units <= 0 else "SIN_STOCK_EN_ORIGEN"
            )
            continue
        candidate = dict(row)
        priority_rank = 4
        for destination in destination_universe:
            if destination in closed_store_ids:
                continue
            store = catalogs.stores.get(destination)
            if not store:
                continue
            city_norm = store.get("city_norm", "")
            source_cities = (
                allowed_cities_by_source.get(source)
                if allowed_cities_by_source is not None
                else allowed_cities
            )
            if source_cities is not None and city_norm not in source_cities:
                continue
            priority_profile = engine.product_priority_profile(
                catalogs,
                destination,
                sku,
            )
            is_golden = priority_profile["is_golden"]
            if engine.is_regional_block(
                catalogs, source, destination, sku, city_norm, is_golden
            ):
                continue
            if engine.is_delivery_blocked(catalogs, source, destination, sku):
                continue
            priority_rank = min(priority_rank, priority_profile["rank"])
        candidate.update(
            {
                "ELIGIBLE_UNITS": eligible_units,
                "STOCK_INFO": stock_info,
                "STOCK_REMAINING": remaining_stock,
                "PRIORITY_RANK": priority_rank,
                "TRACE": trace_row,
            }
        )
        candidates.append(candidate)

    candidates.sort(
        key=lambda row: (
            row["PRIORITY_RANK"],
            row["EXPIRATION_DATE"],
            -float(row["VALUE_STOCK"]),
            row["ARRIVAL_DATE"],
            config.origin_warehouses.index(row["WAREHOUSE_SOURCE"]),
            row["RETAIL_ID"],
        )
    )
    summary["candidate_origin_skus"] = len(candidates)
    summary["units_eligible_after_stock"] = sum(
        row["ELIGIBLE_UNITS"] for row in candidates
    )

    capacity_by_store = {
        row["WAREHOUSE_DESTINATION"]: row for row in result.capacity_rows
    }
    existing_allocations = {
        (
            int(row["WAREHOUSE_SOURCE"]),
            int(row["WAREHOUSE_DESTINATION"]),
            int(row["RETAIL_ID"]),
        ): row
        for row in result.allocation_rows
    }
    stores_sent: set[int] = set()
    products_sent: set[int] = set()
    next_order = len(result.base_rows) + 1

    for candidate in candidates:
        source = candidate["WAREHOUSE_SOURCE"]
        sku = candidate["RETAIL_ID"]
        available = int(candidate["ELIGIBLE_UNITS"])
        if available <= 0:
            continue
        trace_row = candidate["TRACE"]
        m3_per_unit = catalogs.volume_m3.get(sku, config.default_m3_per_unit)
        options: list[dict[str, Any]] = []
        for destination in destination_universe:
            if destination == source:
                continue
            if destination in closed_store_ids:
                continue
            store = catalogs.stores.get(destination)
            if not store or (destination, sku) in catalogs.route_cost_blocks:
                continue
            city_norm = store.get("city_norm", "")
            source_cities = (
                allowed_cities_by_source.get(source)
                if allowed_cities_by_source is not None
                else allowed_cities
            )
            if source_cities is not None and city_norm not in source_cities:
                summary["skipped_city_not_allowed"] += 1
                continue
            priority_profile = engine.product_priority_profile(
                catalogs,
                destination,
                sku,
            )
            is_golden = priority_profile["is_golden"]
            is_kvi = priority_profile["is_kvi"]
            if engine.is_regional_block(
                catalogs, source, destination, sku, city_norm, is_golden
            ):
                summary["skipped_regional_block"] += 1
                continue
            if engine.is_delivery_blocked(catalogs, source, destination, sku):
                summary["skipped_schedule_block"] += 1
                continue

            capacity = catalogs.store_capacity.get(
                destination, config.default_store_capacity_m3
            )
            capacity_limit = engine.store_capacity_limit_m3(catalogs, config, destination)
            capacity_row = capacity_by_store.get(destination)
            used_m3 = (
                float(capacity_row["M3_CONTABILIZADO_CAPACIDAD"])
                if capacity_row
                else 0.0
            )
            remaining_m3 = max(capacity_limit - used_m3, 0.0)
            capacity_units = (
                int(math.floor((remaining_m3 / m3_per_unit) + 1e-9))
                if m3_per_unit > 0
                else available
            )
            if capacity_units <= 0:
                continue
            days_to_expiry_option = max((candidate["EXPIRATION_DATE"] - run_date).days, 1)

            # Una ruta que ya sale del origen no se invalida por falta de
            # CATALOGO/ADU.
            adu = max(float(catalog_adu.get((destination, sku), 0.0)), 0.0)
            current_inventory = max(
                float(catalogs.stock_base.get((destination, sku), 0.0)), 0.0
            ) + planned_incoming[(destination, sku)] + max(
                float(catalogs.incoming_stock.get((destination, sku), 0.0)), 0.0
            )
            current_doh = current_inventory / adu if adu > 0 else math.inf
            allocation_key = (source, destination, sku)
            if adu > 0:
                doh_units = int(
                    math.ceil(
                        max(adu * float(task_limited_max_doh or 0) - current_inventory, 0.0)
                        - 1e-9
                    )
                )
            else:
                doh_units = int(max(no_adu_max_units - math.floor(current_inventory), 0))
            if max_doh_per_store is not None:
                horizon_days = min(
                    float(max_doh_per_store), max(days_to_expiry_option - 1, 1)
                )
                if adu > 0:
                    absorb_units = int(
                        math.ceil(max(adu * horizon_days - current_inventory, 0.0) - 1e-9)
                    )
                else:
                    absorb_units = int(
                        max(no_adu_max_units - math.floor(current_inventory), 0)
                    )
                if absorb_units <= 0:
                    summary["skipped_sell_through_cap"] += 1
                    continue
                capacity_units = min(capacity_units, absorb_units)
            options.append(
                {
                    "destination": destination,
                    "store": store,
                    "is_golden": is_golden,
                    "is_infaltable": priority_profile["is_infaltable"],
                    "is_anchor": priority_profile["is_anchor"],
                    "is_kvi": is_kvi,
                    "product_priority_type": priority_profile["type"],
                    "product_priority_rank": priority_profile["rank"],
                    "priority": catalogs.store_priority.get(destination, 100),
                    "share": max(store_shares.get(destination, 0.0), 0.0),
                    "adu": adu,
                    "current_inventory": current_inventory,
                    "current_doh": current_doh,
                    "capacity": capacity,
                    "capacity_units": capacity_units,
                    "doh_units": doh_units,
                    "existing_task": allocation_key in existing_allocations,
                }
            )

        trace_row["TIENDAS_ELEGIBLES"] = len(options)
        if not options:
            summary["skipped_no_store"] += 1
            summary["units_not_placed"] += available
            trace_row["MOTIVO_NO_ENVIO"] = "SIN_TIENDA_ELEGIBLE"
            continue
        options.sort(key=_priority_key)
        existing_options = [option for option in options if option["existing_task"]]
        new_options = [option for option in options if not option["existing_task"]]
        task_slots = max(config.max_tasks - result.tasks_used, 0)
        truncated_by_tasks = len(new_options) > task_slots
        doh_cap_active = truncated_by_tasks and task_limited_max_doh is not None

        def _absorb(option):
            units = int(option["capacity_units"])
            return min(units, int(option["doh_units"])) if doh_cap_active else units

        if truncated_by_tasks:
            # Tareas escasas: se abren primero las tiendas que absorben más
            # unidades por tarea (prioridad como desempate), en vez de las
            # primeras por prioridad. Con tope DOH, una tienda que ya no
            # absorbe nada no gasta una tarea.
            if doh_cap_active:
                new_options = [o for o in new_options if _absorb(o) > 0]
                summary["skus_capped_by_task_doh"] += 1
            new_options.sort(key=lambda option: (-_absorb(option), *_priority_key(option)))
            summary["skus_truncated_by_tasks"] += 1
        selected_options = existing_options + new_options[:task_slots]
        trace_row["LIMITADO_POR_TAREAS"] = bool(truncated_by_tasks)
        trace_row["TOPE_DOH_POR_TAREAS"] = bool(doh_cap_active)
        if not selected_options:
            trace_row["MOTIVO_NO_ENVIO"] = "SIN_TAREAS_DISPONIBLES"
            summary["skipped_task_limit"] += 1
            summary["units_not_placed"] += available
            summary["units_not_placed_task_limited"] += available
            continue

        concentration_cap = None
        if max_store_share is not None and options:
            concentration_cap = max(
                int(math.ceil(available * float(max_store_share) - 1e-9)),
                int(math.ceil(available / len(options) - 1e-9)),
                1,
            )
        trace_row["TOPE_POR_TIENDA_U"] = (
            concentration_cap if concentration_cap is not None else ""
        )
        capacity_left = {
            option["destination"]: (
                min(_absorb(option), concentration_cap)
                if concentration_cap is not None
                else _absorb(option)
            )
            for option in selected_options
        }
        days_to_expiry = max((candidate["EXPIRATION_DATE"] - run_date).days, 1)
        safe_target_doh = min(target_doh, max(days_to_expiry - 1, 1))
        demand_allocations = _level_doh(
            available, selected_options, capacity_left, safe_target_doh
        )
        assigned_by_demand = sum(demand_allocations.values())

        # El remanente se evacúa por SHARE_VENTAS aun con una sola ruta
        # elegible.
        share_allocations = _share_distribution(
            available - assigned_by_demand, selected_options, capacity_left
        )
        planned = Counter(demand_allocations)
        planned.update(share_allocations)
        planned = Counter(
            {destination: quantity for destination, quantity in planned.items() if quantity > 0}
        )
        if not planned:
            trace_row["MOTIVO_NO_ENVIO"] = "SIN_CAPACIDAD_EN_TIENDAS"
            summary["skipped_no_capacity"] += 1
            summary["units_not_placed"] += available
            if truncated_by_tasks:
                summary["units_not_placed_task_limited"] += available
            continue

        option_by_destination = {
            option["destination"]: option for option in selected_options
        }
        assigned_total = 0
        candidate_tasks = 0
        for destination, quantity in planned.items():
            option = option_by_destination[destination]
            allocation_key = (source, destination, sku)
            allocation = existing_allocations.get(allocation_key)
            if allocation is None:
                if result.tasks_used >= config.max_tasks:
                    break
                allocation = {
                    "WAREHOUSE_DESTINATION": destination,
                    "WAREHOUSE_SOURCE": source,
                    "RETAIL_ID": sku,
                    "QUANTITY": int(quantity),
                    "PLANNED_DATE": "",
                    "ROUTE": 1,
                    "DELIVERY_PRIORITY": 1,
                    "CITY": option["store"].get("city", ""),
                    "STORAGE": engine.source_storage_type(catalogs, source, sku),
                    "VALUE": engine.source_value_category(catalogs, source, sku),
                    reason_column: SHALASHASKA_REASON,
                }
                result.allocation_rows.append(allocation)
                existing_allocations[allocation_key] = allocation
                result.tasks_used += 1
                candidate_tasks += 1
                is_new_task = True
            else:
                contribution = dict(allocation)
                contribution["QUANTITY"] = int(quantity)
                contribution[reason_column] = SHALASHASKA_REASON
                contribution.pop("OWNER_NAME", None)
                result.allocation_rows.append(contribution)
                is_new_task = False

            quantity = int(quantity)
            assigned_total += quantity
            planned_incoming[(destination, sku)] += quantity
            assigned_m3 = quantity * m3_per_unit
            capacity_row = capacity_by_store.get(destination)
            if capacity_row is None:
                capacity_row = {
                    "WAREHOUSE_DESTINATION": destination,
                    "WAREHOUSE_NAME": option["store"].get("warehouse_name", ""),
                    "CITY": option["store"].get("city", ""),
                    "CAPACIDAD_M3": option["capacity"],
                    "M3_CONTABILIZADO_CAPACIDAD": 0.0,
                    "M3_TOTAL_ASIGNADO_INCLUYE_GOLDEN": 0.0,
                    "CAPACIDAD_CERRADA": False,
                    "CAPACIDAD_SUPERADA_POR_LINEA": False,
                }
                result.capacity_rows.append(capacity_row)
                capacity_by_store[destination] = capacity_row
            cap_before = float(capacity_row["M3_CONTABILIZADO_CAPACIDAD"])
            cap_after = cap_before + assigned_m3
            capacity_row["M3_CONTABILIZADO_CAPACIDAD"] = cap_after
            capacity_row["M3_TOTAL_ASIGNADO_INCLUYE_GOLDEN"] = (
                float(capacity_row["M3_TOTAL_ASIGNADO_INCLUYE_GOLDEN"])
                + assigned_m3
            )
            capacity_row["CAPACIDAD_CERRADA"] = (
                cap_after >= float(capacity_row["CAPACIDAD_M3"]) - 1e-9
            )

            stock_info = candidate["STOCK_INFO"]
            stock_after = candidate["STOCK_REMAINING"] - assigned_total
            base_row = {
                "ORDEN_PLANIFICACION": next_order,
                "FILA_INPUT": "POR_MERMAR",
                "FILAS_INPUT_CONSOLIDADAS": "POR_MERMAR",
                "CANTIDAD_FILAS_INPUT": 0,
                "DUPLICADO_CONFLICTIVO": False,
                "WAREHOUSE_DESTINATION": destination,
                "WAREHOUSE_NAME": option["store"].get("warehouse_name", ""),
                "CITY": option["store"].get("city", ""),
                "RETAIL_ID": sku,
                "SKU_NAME": "",
                "PREDICTED_OPENING_INVENTORY": option["current_inventory"],
                "PREDICTED_DEMAND": 0,
                "ADU_CATALOGO": option["adu"],
                "CURRENT_INVENTORY": option["current_inventory"],
                "MOV_ORIGINAL": 0,
                "REGLA_DEMANDA": "SHALASHASKA_ENGINE",
                "CANTIDAD_OBJETIVO": quantity,
                "CANTIDAD_ASIGNADA": quantity,
                "CANTIDAD_FALTANTE": 0,
                "ES_INFALTABLE": option["is_infaltable"],
                "ES_GOLDEN": option["is_golden"],
                "ES_ANCHOR": option["is_anchor"],
                "TIPO_PRIORIDAD_PRODUCTO": option["product_priority_type"],
                "RANGO_PRIORIDAD_PRODUCTO": option["product_priority_rank"],
                "ES_GOLDEN_INFALTABLE": (
                    option["is_infaltable"] or option["is_golden"]
                ),
                "ES_KVI": option["is_kvi"],
                "PRIORIDAD_TIENDA": option["priority"],
                "ES_STOCKOUT": option["current_inventory"] <= 0,
                "SIN_RUTA_COSTOS": False,
                "M3_POR_UNIDAD": m3_per_unit,
                "M3_OBJETIVO": assigned_m3,
                "M3_ASIGNADO": assigned_m3,
                "CAPACIDAD_TIENDA_M3": option["capacity"],
                "M3_CAPACIDAD_ANTES": cap_before,
                "M3_CAPACIDAD_DESPUES": cap_after,
                "EXCEDE_CAPACIDAD_EN_ESTA_LINEA": False,
                "PASA_CAPACIDAD": True,
                "TAREAS_ANTES": result.tasks_used - int(is_new_task),
                "TAREAS_GENERADAS": int(is_new_task),
                "TAREAS_ACUMULADAS": result.tasks_used,
                "PASA_TAREAS": True,
                "ORIGENES_USADOS": f"{source}:{quantity}",
                "STORAGE": engine.source_storage_type(catalogs, source, sku),
                "VALUE": engine.source_value_category(catalogs, source, sku),
                "TIPO_DE_CORTE": SHALASHASKA_CUT,
                "DETALLE_MOTIVO": (
                    "Inventario próximo a caducar distribuido por necesidad, DOH "
                    "y share de ventas entre rutas que ya salían desde el origen."
                ),
                "POR_MERMAR_ORIGEN": int(candidate["STOCK_AVAILABLE"]),
                "OBJETIVO_EVACUACION_ORIGEN": int(available),
                "VALOR_POR_MERMAR": float(candidate["VALUE_STOCK"]),
                "FECHA_LLEGADA": candidate["ARRIVAL_DATE"].isoformat(),
                "FECHA_CADUCIDAD": candidate["EXPIRATION_DATE"].isoformat(),
                "DOH_OBJETIVO_EVACUACION": safe_target_doh,
            }
            for configured_source in config.origin_warehouses:
                configured_info = (
                    stock_info
                    if configured_source == source
                    else engine.source_stock_components(catalogs, configured_source, sku)
                )
                configured_remaining = max(
                    int(configured_info["adjusted"])
                    - consumed_stock[(configured_source, sku)]
                    - (assigned_total if configured_source == source else 0),
                    0,
                )
                base_row.update(
                    {
                        f"STOCK_BASE_{configured_source}": configured_info["base"],
                        f"NO_DISPONIBLE_{configured_source}": configured_info["unavailable"],
                        f"COPERNICO_NO_USABLE_{configured_source}": configured_info["copernico_unusable"],
                        f"RACKEADO_{configured_source}": configured_info["rackeado"],
                        f"STOCK_INICIAL_AJUSTADO_{configured_source}": configured_info["adjusted"],
                        f"STOCK_ANTES_{configured_source}": configured_remaining
                        + (quantity if configured_source == source else 0),
                        f"BLOQUEO_REGIONAL_{configured_source}": False,
                        f"ASIGNADO_{configured_source}": quantity
                        if configured_source == source
                        else 0,
                        f"STOCK_REMANENTE_{configured_source}": configured_remaining,
                    }
                )
            result.base_rows.append(engine.compact_report_keys(base_row))
            next_order += 1
            stores_sent.add(destination)

        unplaced = max(available - assigned_total, 0)
        trace_row["UNIDADES_PLANEADAS"] = assigned_total
        if unplaced:
            trace_row["MOTIVO_NO_ENVIO"] = (
                "LIMITE_DE_TAREAS_Y_TOPES" if truncated_by_tasks
                else "TOPE_POR_TIENDA_O_CAPACIDAD"
            )
            summary["units_not_placed"] += unplaced
            if truncated_by_tasks:
                summary["units_not_placed_task_limited"] += unplaced
        if assigned_total > 0:
            consumed_stock[(source, sku)] += assigned_total
            summary["origin_skus_sent"] += 1
            summary["origin_skus_fully_evacuated"] += int(assigned_total >= available)
            summary["tasks_added"] += candidate_tasks
            summary["units_evacuated"] += assigned_total
            summary["m3_added"] += assigned_total * m3_per_unit
            protected_ratio = assigned_total / max(int(candidate["STOCK_AVAILABLE"]), 1)
            summary["value_protected"] += min(
                float(candidate["VALUE_STOCK"]) * protected_ratio,
                float(candidate["VALUE_STOCK"]),
            )
            products_sent.add(sku)

    result.capacity_rows.sort(key=lambda row: row["WAREHOUSE_DESTINATION"])
    summary["tasks_after"] = result.tasks_used
    summary["units_not_evacuated"] = max(
        summary["units_at_risk"] - summary["units_evacuated"], 0
    )
    summary["m3_added"] = round(summary["m3_added"], 2)
    summary["value_at_risk"] = round(summary["value_at_risk"], 2)
    summary["value_protected"] = round(summary["value_protected"], 2)
    summary["stores"] = len(stores_sent)
    summary["products"] = len(products_sent)
    summary["trace_rows"] = list(trace.values())
    return summary
