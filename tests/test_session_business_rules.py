"""Pruebas de los ajustes de negocio."""

import io
from types import SimpleNamespace

from tests._streamlit_stub import install as _install_streamlit_stub

_install_streamlit_stub()

import modelo_abasto as engine  # noqa: E402
import modules.les_enfants_terribles as m  # noqa: E402


# --- Exclusión global de SKUs vía hoja BLOQUEOS de DATA_TRANSFERS --------

def test_globally_blocked_skus_read_from_bloqueos_sheet(tmp_path):
    """La hoja BLOQUEOS (columna PRODUCT_ID) alimenta
    catalogs.globally_blocked_skus, independiente del bloqueo regional
    (que ahora vive en BLOQUEOS_FORANEAS)."""
    import openpyxl

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def add(name, headers, rows):
        ws = wb.create_sheet(name)
        ws.append(headers)
        for r in rows:
            ws.append(r)

    add("VOLUMETRIA", ["SKU", "PALLETS"], [])
    add("BLOQUEOS_FORANEAS", ["SKU"], [])
    add("BLOQUEOS", ["PRODUCT_ID"], [[92462], [92463], [9151], [85919], [79837]])
    add("RUTA_COSTOS", ["Destination", "Catalog ID"], [])
    add("PRIORIDAD", ["WAREHOUSE_ID", "PRIORIDAD"], [])
    add("444_HV", ["EAN", "Category"], [])
    add("831_HV", ["EAN", "Category"], [])
    add("RACKEADOS", ["WHS", "SYNC"], [])
    add("CAP_RECIBO", ["WH_ID", "CAP"], [])
    add("CATALOGO", ["WAREHOUSE_ID", "PRODUCT_ID", "ADU"], [])
    add("KVI", ["WAREHOUSE_ID", "PRODUCT_ID", "KVI"], [])
    add("SHARE_VENTAS", ["WAREHOUSE_ID", "SHARE"], [])
    add("NO_DISPONIBLE", ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK"], [])
    add("POR_MERMAR", ["WAREHOUSE_ID","PRODUCT_ID","STOCK_AVAILABLE","VALUE_STOCK","ARRIVAL_DATE","EXPIRATION_DATE"], [])
    add("STOCK", ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK_DISPONIBLE_FINAL"], [])
    add("OWNER", ["WAREHOUSE_ID", "PRODUCT_ID", "OWNER_NAME", "STOCK_DISPONIBLE_FINAL"], [])
    add("INSUMOS", ["WAREHOUSE_DESTINATION","WAREHOUSE_SOURCE","RETAIL_ID","QUANTITY","PLANNED_DATE","ROUTE","DELIVERY_PRIORITY"], [])
    add("GOLDEN_INFALTABLES_ANCHOR", ["WAREHOUSE_ID","PRODUCT_ID_SYNC","IS_INFALTABLE","IS_GOLDEN","IS_ANCHOR"], [])
    add("TIENDA", ["CITY", "WAREHOUSE_ID", "WAREHOUSE_NAME"], [["Ciudad de México", 444, "O444"]])
    add("STORAGE", ["PRODUCT_ID", "STORAGE_NAME"], [])
    add("TIENDAS_CERRADAS", ["WAREHOUSE_ID"], [])
    add("SCHEDULE", ["CITY","WAREHOUSE_ID","WAREHOUSE_NAME","ORIGEN","DAYS"], [])
    xlsx_path = tmp_path / "DATA_TRANSFERS.xlsx"
    wb.save(xlsx_path)

    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    catalogs = engine.load_catalogs(xlsx_path, config)

    assert catalogs.globally_blocked_skus == {92462, 92463, 9151, 85919, 79837}


def test_globally_blocked_skus_union_with_codec_field():
    """Simula la línea de execute_planning: unión con lo capturado en CODEC."""
    excluded_skus_from_codec = {111, 222}
    globally_blocked_skus = {92462, 92463, 9151, 85919, 79837}
    excluded_sku_set = set(excluded_skus_from_codec) | globally_blocked_skus
    assert excluded_sku_set == {111, 222, 92462, 92463, 9151, 85919, 79837}


# --- Hoja DATA: catálogo maestro de producto (nombre + categoría) --------

def _minimal_workbook_with_extra_sheet(tmp_path, sheet_name=None, headers=None, rows=None):
    """Arma el mismo workbook mínimo del test de arriba, y opcionalmente le
    agrega/reemplaza UNA hoja extra (para no repetir las otras 19 hojas en
    cada test de DATA)."""
    import openpyxl

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def add(name, hdrs, rws):
        ws = wb.create_sheet(name)
        ws.append(hdrs)
        for r in rws:
            ws.append(r)

    add("VOLUMETRIA", ["SKU", "PALLETS"], [])
    add("BLOQUEOS_FORANEAS", ["SKU"], [])
    add("BLOQUEOS", ["PRODUCT_ID"], [])
    add("RUTA_COSTOS", ["Destination", "Catalog ID"], [])
    add("PRIORIDAD", ["WAREHOUSE_ID", "PRIORIDAD"], [])
    add("444_HV", ["EAN", "Category"], [])
    add("831_HV", ["EAN", "Category"], [])
    add("RACKEADOS", ["WHS", "SYNC"], [])
    add("CAP_RECIBO", ["WH_ID", "CAP"], [])
    add("CATALOGO", ["WAREHOUSE_ID", "PRODUCT_ID", "ADU"], [])
    add("KVI", ["WAREHOUSE_ID", "PRODUCT_ID", "KVI"], [])
    add("SHARE_VENTAS", ["WAREHOUSE_ID", "SHARE"], [])
    add("NO_DISPONIBLE", ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK"], [])
    add("POR_MERMAR", ["WAREHOUSE_ID","PRODUCT_ID","STOCK_AVAILABLE","VALUE_STOCK","ARRIVAL_DATE","EXPIRATION_DATE"], [])
    add("STOCK", ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK_DISPONIBLE_FINAL"], [])
    add("OWNER", ["WAREHOUSE_ID", "PRODUCT_ID", "OWNER_NAME", "STOCK_DISPONIBLE_FINAL"], [])
    add("INSUMOS", ["WAREHOUSE_DESTINATION","WAREHOUSE_SOURCE","RETAIL_ID","QUANTITY","PLANNED_DATE","ROUTE","DELIVERY_PRIORITY"], [])
    add("GOLDEN_INFALTABLES_ANCHOR", ["WAREHOUSE_ID","PRODUCT_ID_SYNC","IS_INFALTABLE","IS_GOLDEN","IS_ANCHOR"], [])
    add("TIENDA", ["CITY", "WAREHOUSE_ID", "WAREHOUSE_NAME"], [["Ciudad de México", 444, "O444"]])
    add("STORAGE", ["PRODUCT_ID", "STORAGE_NAME"], [])
    add("TIENDAS_CERRADAS", ["WAREHOUSE_ID"], [])
    add("SCHEDULE", ["CITY","WAREHOUSE_ID","WAREHOUSE_NAME","ORIGEN","DAYS"], [])
    if sheet_name:
        add(sheet_name, headers, rows or [])
    xlsx_path = tmp_path / "DATA_TRANSFERS.xlsx"
    wb.save(xlsx_path)
    return xlsx_path


def test_product_catalog_loads_name_and_category_from_data_sheet(tmp_path):
    xlsx_path = _minimal_workbook_with_extra_sheet(
        tmp_path,
        "DATA",
        [
            "COUNTRY", "CATALOG_ID", "SYNC_ID", "PRODUCT_NAME",
            "MACROCATEGORY_NAME", "CATEGORY_NAME", "SUBCATEGORY_NAME",
        ],
        [
            ["MX", 99999, 10, "Huevo Blanco 12pz", "Perecederos", "Huevo", "Huevo Blanco"],
        ],
    )
    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    catalogs = engine.load_catalogs(xlsx_path, config)

    assert catalogs.product_catalog[10] == {
        "PRODUCT_NAME": "Huevo Blanco 12pz",
        "MACROCATEGORY_NAME": "Perecederos",
        "CATEGORY_NAME": "Huevo",
        "SUBCATEGORY_NAME": "Huevo Blanco",
    }


def test_product_catalog_uses_sync_id_not_catalog_id(tmp_path):
    """SYNC_ID es la llave de match, NO CATALOG_ID — aunque ambos existan en la fila con
    valores distintos.
    """
    xlsx_path = _minimal_workbook_with_extra_sheet(
        tmp_path,
        "DATA",
        [
            "CATALOG_ID", "SYNC_ID", "PRODUCT_NAME", "MACROCATEGORY_NAME",
            "CATEGORY_NAME", "SUBCATEGORY_NAME",
        ],
        [[99999, 10, "Huevo Blanco 12pz", "Perecederos", "Huevo", "Huevo Blanco"]],
    )
    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    catalogs = engine.load_catalogs(xlsx_path, config)
    assert 10 in catalogs.product_catalog
    assert 99999 not in catalogs.product_catalog


def test_product_catalog_empty_when_data_sheet_missing(tmp_path):
    """DATA es opcional en tiempo de carga: su ausencia no debe romper
    load_catalogs ni afectar ninguna otra hoja."""
    xlsx_path = _minimal_workbook_with_extra_sheet(tmp_path)
    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    catalogs = engine.load_catalogs(xlsx_path, config)
    assert catalogs.product_catalog == {}


def test_product_catalog_keeps_first_row_on_duplicate_sync_id(tmp_path):
    xlsx_path = _minimal_workbook_with_extra_sheet(
        tmp_path,
        "DATA",
        [
            "SYNC_ID", "PRODUCT_NAME", "MACROCATEGORY_NAME", "CATEGORY_NAME",
            "SUBCATEGORY_NAME",
        ],
        [
            [10, "Nombre Original", "Macro A", "Categoria A", "Sub A"],
            [10, "Nombre Duplicado", "Macro B", "Categoria B", "Sub B"],
        ],
    )
    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    catalogs = engine.load_catalogs(xlsx_path, config)
    assert catalogs.product_catalog[10]["PRODUCT_NAME"] == "Nombre Original"


def test_data_sheet_in_required_and_aleph_lists():
    assert "DATA" in m.REQUIRED_DATABASE_SHEETS
    assert "DATA" in m.ALEPH_SHEETS
    assert "DATA" in m.SHEET_DESCRIPTIONS
    assert "DATA" in m.ALEPH_MAX_AGE_HOURS
    assert m.ALEPH_MAX_AGE_HOURS["DATA"] == 24.0


def test_health_cards_grouped_importrange_and_backend_before_aleph():
    """Las tarjetas del panel de salud deben agruparse por tipo — antes
    aparecían mezcladas en el orden de REQUIRED_DATABASE_SHEETS."""
    rows = [
        {"HOJA": "CATALOGO", "TIPO": "ALEPH"},
        {"HOJA": "VOLUMETRIA", "TIPO": "IMPORTRANGE"},
        {"HOJA": "TIENDAS_CERRADAS", "TIPO": "BACKEND"},
        {"HOJA": "STOCK", "TIPO": "ALEPH"},
        {"HOJA": "SCHEDULE", "TIPO": "IMPORTRANGE"},
    ]
    ordered = m.sort_health_rows_for_display(rows)
    tipos = [row["TIPO"] for row in ordered]
    primer_aleph = tipos.index("ALEPH")
    # Ningún IMPORTRANGE/BACKEND debe aparecer después del primer ALEPH.
    assert all(t == "ALEPH" for t in tipos[primer_aleph:])
    # Orden estable dentro del grupo IMPORTRANGE/BACKEND: se conserva el orden
    # relativo original (VOLUMETRIA, TIENDAS_CERRADAS, SCHEDULE).
    hojas_antes_de_aleph = [row["HOJA"] for row in ordered[:primer_aleph]]
    assert hojas_antes_de_aleph == ["VOLUMETRIA", "TIENDAS_CERRADAS", "SCHEDULE"]


def test_swa_sheet_in_required_and_aleph_lists():
    """SWA (SWA_POTENTIAL_GAIN_COUNTRY por WAREHOUSE_ID/PRODUCT_ID) se
    actualiza cada hora vía Aleph — mismo umbral que STOCK/INSUMOS/
    NO_DISPONIBLE/OWNER, no el de 24h que usan los catálogos maestros."""
    assert "SWA" in m.REQUIRED_DATABASE_SHEETS
    assert "SWA" in m.ALEPH_SHEETS
    assert "SWA" in m.SHEET_DESCRIPTIONS
    assert "SWA" in m.ALEPH_MAX_AGE_HOURS
    assert m.ALEPH_MAX_AGE_HOURS["SWA"] == 1.2


def test_globally_blocked_skus_empty_sheet_means_no_exclusion(tmp_path):
    import openpyxl

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def add(name, headers, rows):
        ws = wb.create_sheet(name)
        ws.append(headers)
        for r in rows:
            ws.append(r)

    add("VOLUMETRIA", ["SKU", "PALLETS"], [])
    add("BLOQUEOS_FORANEAS", ["SKU"], [])
    add("BLOQUEOS", ["PRODUCT_ID"], [])
    add("RUTA_COSTOS", ["Destination", "Catalog ID"], [])
    add("PRIORIDAD", ["WAREHOUSE_ID", "PRIORIDAD"], [])
    add("444_HV", ["EAN", "Category"], [])
    add("831_HV", ["EAN", "Category"], [])
    add("RACKEADOS", ["WHS", "SYNC"], [])
    add("CAP_RECIBO", ["WH_ID", "CAP"], [])
    add("CATALOGO", ["WAREHOUSE_ID", "PRODUCT_ID", "ADU"], [])
    add("KVI", ["WAREHOUSE_ID", "PRODUCT_ID", "KVI"], [])
    add("SHARE_VENTAS", ["WAREHOUSE_ID", "SHARE"], [])
    add("NO_DISPONIBLE", ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK"], [])
    add("POR_MERMAR", ["WAREHOUSE_ID","PRODUCT_ID","STOCK_AVAILABLE","VALUE_STOCK","ARRIVAL_DATE","EXPIRATION_DATE"], [])
    add("STOCK", ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK_DISPONIBLE_FINAL"], [])
    add("OWNER", ["WAREHOUSE_ID", "PRODUCT_ID", "OWNER_NAME", "STOCK_DISPONIBLE_FINAL"], [])
    add("INSUMOS", ["WAREHOUSE_DESTINATION","WAREHOUSE_SOURCE","RETAIL_ID","QUANTITY","PLANNED_DATE","ROUTE","DELIVERY_PRIORITY"], [])
    add("GOLDEN_INFALTABLES_ANCHOR", ["WAREHOUSE_ID","PRODUCT_ID_SYNC","IS_INFALTABLE","IS_GOLDEN","IS_ANCHOR"], [])
    add("TIENDA", ["CITY", "WAREHOUSE_ID", "WAREHOUSE_NAME"], [["Ciudad de México", 444, "O444"]])
    add("STORAGE", ["PRODUCT_ID", "STORAGE_NAME"], [])
    add("TIENDAS_CERRADAS", ["WAREHOUSE_ID"], [])
    add("SCHEDULE", ["CITY","WAREHOUSE_ID","WAREHOUSE_NAME","ORIGEN","DAYS"], [])
    xlsx_path = tmp_path / "DATA_TRANSFERS.xlsx"
    wb.save(xlsx_path)

    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    catalogs = engine.load_catalogs(xlsx_path, config)

    assert catalogs.globally_blocked_skus == set()


# --- Restricciones de perfil Raiden --------------------------------------

def test_raiden_protected_cities_are_the_six_requested():
    assert m.RAIDEN_PROTECTED_CITIES == frozenset(
        {"CDMX", "GDL", "MTY", "PUEBLA", "QUERETARO", "SALTILLO"}
    )


def test_raiden_default_origins_are_444_and_831():
    assert m.RAIDEN_DEFAULT_ORIGINS == (444, 831)


def test_raiden_blockable_city_options_excludes_protected_cities():
    """Replica la lógica de filtrado que usa render() para el multiselect."""
    city_labels = {
        "CDMX": "Ciudad de México",
        "GDL": "Guadalajara",
        "MTY": "Monterrey",
        "PUEBLA": "Puebla",
        "QUERETARO": "Querétaro",
        "SALTILLO": "Saltillo",
        "TIJUANA": "Tijuana",
    }
    blockable_city_options = [
        city for city in city_labels if city not in m.RAIDEN_PROTECTED_CITIES
    ]
    assert blockable_city_options == ["TIJUANA"]


# --- Validación de COPÉRNICO por warehouse -------------------------------

def test_copernico_required_warehouses_are_444_831_856():
    assert m.COPERNICO_REQUIRED_WAREHOUSES == frozenset({444, 831, 856})


class _FakeUploadedFile:
    """Simula lo mínimo de un UploadedFile de Streamlit que usa la función."""

    def __init__(self, content: bytes):
        self._buffer = io.BytesIO(content)

    def seek(self, position: int) -> None:
        self._buffer.seek(position)

    def getvalue(self) -> bytes:
        return self._buffer.getvalue()


def _make_copernico_csv_bytes(bodega: int, rows: int = 2) -> bytes:
    lines = ["Bodega,EAN,Ubicacion,Saldo,ZonaPiso"]
    for i in range(rows):
        lines.append(f"{bodega},{1000 + i},ZABCDEFG,5,")
    return "\n".join(lines).encode("utf-8")


def test_detect_copernico_warehouses_single_file():
    files = [_FakeUploadedFile(_make_copernico_csv_bytes(444))]
    assert m.detect_copernico_warehouses(files) == {444}


def test_detect_copernico_warehouses_multiple_files():
    files = [
        _FakeUploadedFile(_make_copernico_csv_bytes(444)),
        _FakeUploadedFile(_make_copernico_csv_bytes(831)),
    ]
    assert m.detect_copernico_warehouses(files) == {444, 831}


def test_detect_copernico_warehouses_tolerates_space_header():
    content = b"Bodega,EAN,Ubicacion,Saldo\n856,2000,ZABCDEFG,3\n"
    files = [_FakeUploadedFile(content)]
    assert m.detect_copernico_warehouses(files) == {856}


def test_detect_copernico_warehouses_empty_list_returns_empty_set():
    assert m.detect_copernico_warehouses([]) == set()
    assert m.detect_copernico_warehouses(None) == set()


def test_origins_requiring_copernico_validation_logic():
    """Replica la comprobación que bloquea la ejecución en render()."""
    selected_origins = {444, 831}
    origins_needing_copernico = selected_origins & m.COPERNICO_REQUIRED_WAREHOUSES
    covered = {444}  # solo se cargó el CSV de 444
    missing = origins_needing_copernico - covered
    assert missing == {831}


def test_origins_not_requiring_copernico_pass_without_files():
    selected_origins = {425, 856}
    origins_needing_copernico = selected_origins & m.COPERNICO_REQUIRED_WAREHOUSES
    covered: set[int] = set()
    missing = origins_needing_copernico - covered
    assert missing == {856}  # 425 no requiere, 856 sí y falta


def test_all_required_origins_covered_passes():
    selected_origins = {444, 831, 856}
    origins_needing_copernico = selected_origins & m.COPERNICO_REQUIRED_WAREHOUSES
    covered = {444, 831, 856}
    missing = origins_needing_copernico - covered
    assert missing == set()


# --- Toggles de reglas (RACKEADOS, TIENDAS_CERRADAS, BLOQUEOS, RUTA_COSTOS) --

def test_regional_block_disabled_via_catalogs_flag():
    catalogs = engine.Catalogs(
        volume_m3={}, blocked_products={10}, route_cost_blocks=set(),
        store_priority={}, high_value={}, rackeados_444=set(), store_capacity={},
        copernico_unusable_444={}, unavailable_stock={}, stock_base={},
        golden_infaltables=set(),
        stores={
            444: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "O444"},
            100: {"city": "Guadalajara", "city_norm": "GDL", "warehouse_name": "S"},
        },
        storage={}, warnings=[],
        regional_block_enabled=False,
    )
    assert engine.is_regional_block(catalogs, 444, 100, 10, "GDL", False) is False


def test_regional_block_enabled_by_default():
    catalogs = engine.Catalogs(
        volume_m3={}, blocked_products={10}, route_cost_blocks=set(),
        store_priority={}, high_value={}, rackeados_444=set(), store_capacity={},
        copernico_unusable_444={}, unavailable_stock={}, stock_base={},
        golden_infaltables=set(),
        stores={
            444: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "O444"},
            100: {"city": "Guadalajara", "city_norm": "GDL", "warehouse_name": "S"},
        },
        storage={}, warnings=[],
    )
    assert engine.is_regional_block(catalogs, 444, 100, 10, "GDL", False) is True


def test_rackeados_rule_toggle_empties_the_set_upstream():
    """Replica la lógica de execute_planning: apagar el toggle vacía el set,
    lo que automáticamente vuelve inerte cualquier chequeo aguas abajo."""
    rackeados_444 = {10, 20, 30}
    enable_rackeados_rule = False
    if not enable_rackeados_rule:
        rackeados_444 = set()
    assert rackeados_444 == set()


def test_route_cost_block_toggle_empties_the_set_upstream():
    route_cost_blocks = {(100, 10), (200, 20)}
    enable_route_cost_block_rule = False
    if not enable_route_cost_block_rule:
        route_cost_blocks = set()
    assert route_cost_blocks == set()


def test_closed_stores_rule_toggle_skips_loading():
    """Replica la lógica de execute_planning: apagar el toggle nunca llama al
    loader, closed_store_ids queda vacío."""
    enable_closed_stores_rule = False
    closed_store_ids = (
        {100, 200} if enable_closed_stores_rule else set()
    )
    assert closed_store_ids == set()


# --- Modo simulación (punto E) --------------------------------------------

def test_simulation_mode_cleanup_removes_all_generated_files(tmp_path):
    """Replica exactamente el bloque de limpieza de execute_planning: borra
    cada archivo listado, el zip, y el directorio de salida si queda vacío."""
    output_dir = tmp_path / "outputs" / "21-09-2026"
    output_dir.mkdir(parents=True)
    file_paths = []
    for name in ("BulkCD_444.csv", "Reporte_Planeacion_21-09-2026.xlsx"):
        p = output_dir / name
        p.write_text("contenido")
        file_paths.append(p)
    zip_path = tmp_path / "Planeacion_21-09-2026.zip"
    zip_path.write_text("zip contenido")

    simulation_mode = True
    if simulation_mode:
        for path in file_paths:
            try:
                path.unlink(missing_ok=True)
            except OSError:
                pass
        try:
            zip_path.unlink(missing_ok=True)
        except OSError:
            pass
        try:
            output_dir.rmdir()
        except OSError:
            pass

    assert not any(p.exists() for p in file_paths)
    assert not zip_path.exists()
    assert not output_dir.exists()


def test_simulation_mode_run_dict_reports_empty_files_and_zip():
    """Replica cómo se arma el dict de retorno en modo simulación."""
    simulation_mode = True
    local_files = ["a.csv", "b.xlsx"]
    zip_path = "plan.zip"
    if simulation_mode:
        files_for_run: list[str] = []
        zip_for_run = ""
    else:
        files_for_run = [str(p) for p in local_files]
        zip_for_run = str(zip_path)
    run = {"simulation": bool(simulation_mode), "files": files_for_run, "zip": zip_for_run}
    assert run["simulation"] is True
    assert run["files"] == []
    assert run["zip"] == ""


def test_normal_mode_run_dict_keeps_real_files_and_zip():
    simulation_mode = False
    local_files = ["a.csv", "b.xlsx"]
    zip_path = "plan.zip"
    if simulation_mode:
        files_for_run: list[str] = []
        zip_for_run = ""
    else:
        files_for_run = [str(p) for p in local_files]
        zip_for_run = str(zip_path)
    run = {"simulation": bool(simulation_mode), "files": files_for_run, "zip": zip_for_run}
    assert run["simulation"] is False
    assert run["files"] == ["a.csv", "b.xlsx"]
    assert run["zip"] == "plan.zip"


def test_simulation_toggle_only_offered_to_big_boss():
    """Replica la lógica de render(): el toggle solo se muestra si
    is_raiden es False."""
    for is_raiden in (True, False):
        simulation_mode = False
        toggle_would_render = not is_raiden
        if toggle_would_render:
            simulation_mode = True  # simula que Big Boss lo prendió
        if is_raiden:
            assert simulation_mode is False
        else:
            assert simulation_mode is True


# --- MOQ especial del SKU 86195 -------------------------------------------

def test_sku_86195_moq_is_200():
    assert m.INSUMO_STOCK_RULES[86195]["moq"] == 200


def test_sku_86195_quantities_round_down_to_multiples_of_200():
    moq = m.INSUMO_STOCK_RULES[86195]["moq"]
    for requested in (0, 150, 199, 200, 250, 399, 400, 999):
        batches = requested // moq
        rounded = batches * moq
        assert rounded % 200 == 0
    assert (250 // moq) * moq == 200
    assert (399 // moq) * moq == 200
    assert (400 // moq) * moq == 400


def test_other_insumo_rules_unaffected_by_86195_change():
    assert m.INSUMO_STOCK_RULES[85097]["moq"] == 1_000
    assert m.INSUMO_STOCK_RULES[76491]["moq"] == 1_000


# --- Nuevos SKUs de INSUMOS: 82126 y 90532 --------------------------------

def test_sku_82126_target_and_moq():
    rule = m.INSUMO_STOCK_RULES[82126]
    assert rule["target_stock"] == 1_050
    assert rule["moq"] == 350


def test_sku_90532_target_and_moq():
    rule = m.INSUMO_STOCK_RULES[90532]
    assert rule["target_stock"] == 1_050
    assert rule["moq"] == 350


def test_sku_76491_target_updated_to_5000():
    assert m.INSUMO_STOCK_RULES[76491]["target_stock"] == 5_000


def test_sku_82126_and_90532_have_the_explicit_store_whitelist():
    expected = frozenset({
        129, 804, 847, 247, 389, 819, 89, 270, 327, 850, 320, 434,
        53, 71, 63, 263, 52, 417, 184, 49,
    })
    assert m.INSUMO_ALLOWED_DESTINATIONS[82126] == expected
    assert m.INSUMO_ALLOWED_DESTINATIONS[90532] == expected


def test_append_insumos_blocks_restricted_skus_outside_whitelist(tmp_path):
    catalogs = engine.Catalogs(
        volume_m3={82126: 0.001, 90532: 0.001},
        blocked_products=set(),
        route_cost_blocks=set(),
        store_priority={129: 1, 200: 1},
        high_value={},
        rackeados_444=set(),
        store_capacity={129: 100.0, 200: 100.0},
        copernico_unusable_444={},
        unavailable_stock={},
        stock_base={
            (444, 82126): 10_000.0,
            (444, 90532): 10_000.0,
        },
        golden_infaltables=set(),
        stores={
            444: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "O444"},
            129: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "STORE PERMITIDO"},
            200: {"city": "Guadalajara", "city_norm": "GDL", "warehouse_name": "STORE GDL"},
        },
        storage={},
        warnings=[],
        excluded_products=set(),
    )
    result = SimpleNamespace(
        allocation_rows=[
            {"WAREHOUSE_DESTINATION": 129, "WAREHOUSE_SOURCE": 444, "RETAIL_ID": 999, "QUANTITY": 1},
            {"WAREHOUSE_DESTINATION": 200, "WAREHOUSE_SOURCE": 444, "RETAIL_ID": 999, "QUANTITY": 1},
        ],
        base_rows=[],
        warnings=[],
    )
    insumos_rows = [
        {"WAREHOUSE_DESTINATION": 129, "RETAIL_ID": 90532, "QUANTITY": 1050},
        {"WAREHOUSE_DESTINATION": 200, "RETAIL_ID": 90532, "QUANTITY": 1050},
        {"WAREHOUSE_DESTINATION": 129, "RETAIL_ID": 82126, "QUANTITY": 1050},
        {"WAREHOUSE_DESTINATION": 200, "RETAIL_ID": 82126, "QUANTITY": 1050},
    ]

    bulk_path = tmp_path / "BulkCD_444.csv"
    engine.write_csv(bulk_path, [], engine.OUTPUT_COLUMNS)

    summary = m.append_insumos_to_bulk_444(
        [bulk_path], result, catalogs, insumos_rows, (444,), True
    )

    import csv as csv_module
    with bulk_path.open(newline="", encoding="utf-8-sig") as handle:
        written_rows = list(csv_module.DictReader(handle))
    dest_by_sku = {
        (int(row["WAREHOUSE_DESTINATION"]), int(row["RETAIL_ID"]))
        for row in written_rows
        if int(row["RETAIL_ID"]) in (82126, 90532)
    }
    assert (129, 90532) in dest_by_sku
    assert (129, 82126) in dest_by_sku
    assert (200, 90532) not in dest_by_sku
    assert (200, 82126) not in dest_by_sku
    assert summary["lines_blocked_destination_restriction"] == 2


def test_toggle_off_frees_only_90532_destination_restriction(tmp_path):
    catalogs = engine.Catalogs(
        volume_m3={82126: 0.001, 90532: 0.001},
        blocked_products=set(),
        route_cost_blocks=set(),
        store_priority={129: 1, 200: 1},
        high_value={},
        rackeados_444=set(),
        store_capacity={129: 100.0, 200: 100.0},
        copernico_unusable_444={},
        unavailable_stock={},
        stock_base={
            (444, 82126): 10_000.0,
            (444, 90532): 10_000.0,
        },
        golden_infaltables=set(),
        stores={
            444: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "O444"},
            129: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "STORE PERMITIDO"},
            200: {"city": "Guadalajara", "city_norm": "GDL", "warehouse_name": "STORE GDL"},
        },
        storage={},
        warnings=[],
        excluded_products=set(),
    )
    result = SimpleNamespace(
        allocation_rows=[
            {"WAREHOUSE_DESTINATION": 129, "WAREHOUSE_SOURCE": 444, "RETAIL_ID": 999, "QUANTITY": 1},
            {"WAREHOUSE_DESTINATION": 200, "WAREHOUSE_SOURCE": 444, "RETAIL_ID": 999, "QUANTITY": 1},
        ],
        base_rows=[],
        warnings=[],
    )
    insumos_rows = [
        {"WAREHOUSE_DESTINATION": 129, "RETAIL_ID": 90532, "QUANTITY": 1050},
        {"WAREHOUSE_DESTINATION": 200, "RETAIL_ID": 90532, "QUANTITY": 1050},
        {"WAREHOUSE_DESTINATION": 129, "RETAIL_ID": 82126, "QUANTITY": 1050},
        {"WAREHOUSE_DESTINATION": 200, "RETAIL_ID": 82126, "QUANTITY": 1050},
    ]

    bulk_path = tmp_path / "BulkCD_444.csv"
    engine.write_csv(bulk_path, [], engine.OUTPUT_COLUMNS)

    summary = m.append_insumos_to_bulk_444(
        [bulk_path], result, catalogs, insumos_rows, (444,), True,
        restrict_insumo_90532=False,
    )

    import csv as csv_module
    with bulk_path.open(newline="", encoding="utf-8-sig") as handle:
        written_rows = list(csv_module.DictReader(handle))
    dest_by_sku = {
        (int(row["WAREHOUSE_DESTINATION"]), int(row["RETAIL_ID"]))
        for row in written_rows
        if int(row["RETAIL_ID"]) in (82126, 90532)
    }
    assert (129, 90532) in dest_by_sku
    assert (129, 82126) in dest_by_sku
    assert (200, 90532) in dest_by_sku
    assert (200, 82126) not in dest_by_sku
    assert summary["lines_blocked_destination_restriction"] == 1


# --- Nombre + categoría de producto en entregables (hoja DATA) -----------

def test_output_columns_include_product_name_and_category():
    assert "PRODUCT_NAME" in engine.OUTPUT_COLUMNS
    assert "CATEGORY_NAME" in engine.OUTPUT_COLUMNS


def test_bulk_output_columns_inherit_product_fields():
    assert "PRODUCT_NAME" in m.BULK_OUTPUT_COLUMNS
    assert "CATEGORY_NAME" in m.BULK_OUTPUT_COLUMNS


def test_enrich_rows_with_product_info_fills_known_sku():
    catalogs = engine.Catalogs(
        volume_m3={}, blocked_products=set(), route_cost_blocks=set(),
        store_priority={}, high_value={}, rackeados_444=set(),
        store_capacity={}, copernico_unusable_444={}, unavailable_stock={},
        stock_base={}, golden_infaltables=set(), stores={}, storage={},
        warnings=[],
        product_catalog={
            10: {
                "PRODUCT_NAME": "Huevo Blanco 12pz",
                "MACROCATEGORY_NAME": "Perecederos",
                "CATEGORY_NAME": "Huevo",
                "SUBCATEGORY_NAME": "Huevo Blanco",
            }
        },
    )
    rows = [{"RETAIL_ID": 10, "QUANTITY": 5}]
    engine.enrich_rows_with_product_info(rows, catalogs)
    assert rows[0]["PRODUCT_NAME"] == "Huevo Blanco 12pz"
    assert rows[0]["CATEGORY_NAME"] == "Huevo"


def test_enrich_rows_with_product_info_adds_swa_potential_gain():
    catalogs = engine.Catalogs(
        volume_m3={}, blocked_products=set(), route_cost_blocks=set(),
        store_priority={}, high_value={}, rackeados_444=set(),
        store_capacity={}, copernico_unusable_444={}, unavailable_stock={},
        stock_base={}, golden_infaltables=set(), stores={}, storage={},
        warnings=[],
        swa_potential_gain={(100, 10): 2.75},
    )
    rows = [{"WAREHOUSE_DESTINATION": 100, "RETAIL_ID": 10, "QUANTITY": 5}]
    engine.enrich_rows_with_product_info(rows, catalogs)
    assert rows[0]["SWA_POTENTIAL_GAIN_COUNTRY"] == 2.75


def test_enrich_rows_with_product_info_swa_zero_when_absent():
    catalogs = engine.Catalogs(
        volume_m3={}, blocked_products=set(), route_cost_blocks=set(),
        store_priority={}, high_value={}, rackeados_444=set(),
        store_capacity={}, copernico_unusable_444={}, unavailable_stock={},
        stock_base={}, golden_infaltables=set(), stores={}, storage={},
        warnings=[],
    )  # swa_potential_gain vacío por default
    rows = [{"WAREHOUSE_DESTINATION": 999, "RETAIL_ID": 999, "QUANTITY": 1}]
    engine.enrich_rows_with_product_info(rows, catalogs)
    assert rows[0]["SWA_POTENTIAL_GAIN_COUNTRY"] == 0.0


def test_enrich_rows_with_product_info_blank_for_unknown_sku():
    """Sin dato en DATA (hoja ausente o SKU no encontrado): cadena vacía,
    nunca truena ni inventa un nombre."""
    catalogs = engine.Catalogs(
        volume_m3={}, blocked_products=set(), route_cost_blocks=set(),
        store_priority={}, high_value={}, rackeados_444=set(),
        store_capacity={}, copernico_unusable_444={}, unavailable_stock={},
        stock_base={}, golden_infaltables=set(), stores={}, storage={},
        warnings=[],
    )  # product_catalog vacío por default
    rows = [{"RETAIL_ID": 999, "QUANTITY": 1}]
    engine.enrich_rows_with_product_info(rows, catalogs)
    assert rows[0]["PRODUCT_NAME"] == ""
    assert rows[0]["CATEGORY_NAME"] == ""


def test_enrich_rows_with_product_info_custom_sku_field():
    catalogs = engine.Catalogs(
        volume_m3={}, blocked_products=set(), route_cost_blocks=set(),
        store_priority={}, high_value={}, rackeados_444=set(),
        store_capacity={}, copernico_unusable_444={}, unavailable_stock={},
        stock_base={}, golden_infaltables=set(), stores={}, storage={},
        warnings=[],
        product_catalog={20: {"PRODUCT_NAME": "Producto X", "CATEGORY_NAME": "Cat X"}},
    )
    rows = [{"PRODUCT_ID": 20}]
    engine.enrich_rows_with_product_info(rows, catalogs, sku_field="PRODUCT_ID")
    assert rows[0]["PRODUCT_NAME"] == "Producto X"


def test_universe_report_rows_include_product_name_and_category(tmp_path):
    """El reporte de universo Golden/Infaltable/Anchor debe traer nombre y
    categoría por fila, no solo el CSV operativo."""
    catalogs = engine.Catalogs(
        volume_m3={10: 1.0}, blocked_products=set(), route_cost_blocks=set(),
        store_priority={100: 1}, high_value={}, rackeados_444=set(),
        store_capacity={100: 100.0}, copernico_unusable_444={},
        unavailable_stock={},
        stock_base={(444, 10): 100.0, (100, 10): 50.0},
        golden_infaltables=set(),
        stores={
            444: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "O444"},
            100: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "STORE"},
        },
        storage={}, warnings=[],
        product_catalog={10: {"PRODUCT_NAME": "Huevo Blanco 12pz", "CATEGORY_NAME": "Huevo"}},
    )
    from types import SimpleNamespace
    result = SimpleNamespace(
        base_rows=[], allocation_rows=[], capacity_rows=[], tasks_used=0,
        max_tasks=100, warnings=[],
    )
    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    catalog_rows = [{"WAREHOUSE_DESTINATION": 100, "RETAIL_ID": 10, "ADU": 1.0}]
    report = m.build_bucket_universe_report(
        {(100, 10)}, result, catalogs, config, set(), (), catalog_rows
    )
    row = report["rows"][0]
    assert row["PRODUCT_NAME"] == "Huevo Blanco 12pz"
    assert row["CATEGORY_NAME"] == "Huevo"
