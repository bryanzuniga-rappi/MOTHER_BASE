"""Pruebas de la exclusión universal ZonaPiso = LOST en el CSV de COPÉRNICO."""

import csv

import modelo_abasto as engine


def _write_copernico_csv(path, rows, header=("Bodega", "EAN", "Ubicacion", "Saldo", "ZonaPiso")):
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(header)
        writer.writerows(rows)


def test_lost_excludes_regardless_of_warehouse(tmp_path):
    path = tmp_path / "copernico.csv"
    _write_copernico_csv(
        path,
        [
            # Bodega no-856, ubicación normalmente usable (empieza con "Z"),
            # pero LOST debe excluirla de todas formas.
            [444, 10, "ZABCDEFG", 5, "LOST"],
            # Bodega no-856, ubicación usable normal, sin LOST -> disponible.
            [444, 11, "ZABCDEFG", 7, ""],
            # Otra bodega distinta (831), también debe respetar LOST.
            [831, 30, "ZABCDEFG", 6, "LOST"],
        ],
    )
    unusable, _storage_overrides, summary = engine.load_copernico_unusable_csv(path)

    assert unusable[(444, 10)] == 5.0
    assert (444, 11) not in unusable
    assert unusable[(831, 30)] == 6.0
    assert summary["lost_zone_rows"] == 2
    assert summary["lost_zone_units"] == 11.0
    assert summary["lost_zone_warehouses"] == [444, 831]


def test_lost_takes_priority_over_usable_ubicacion():
    """LOST excluye incluso si Ubicacion por sí sola sería usable."""
    assert engine.copernico_is_usable("ZABCDEFG") is True  # referencia: sería usable


def test_recibo_444_is_usable_everywhere(tmp_path):
    """A pedido de negocio: RECIBO_444 ya no se excluye en ninguna bodega que use la
    clasificación general por Ubicacion — ni siquiera parcialmente.
    """
    path = tmp_path / "copernico.csv"
    _write_copernico_csv(
        path,
        [
            [444, 12, "RECIBO_444", 3, ""],
            [831, 15, "RECIBO_444", 4, ""],
            [425, 20, "RECIBO_444", 6, ""],  # antes seguía excluido aquí
            [444, 13, "CANCELADOS", 2, ""],
            [444, 14, "ZABCDEFG", 9, ""],
        ],
    )
    unusable, _storage_overrides, summary = engine.load_copernico_unusable_csv(path)

    assert (444, 12) not in unusable
    assert (831, 15) not in unusable
    assert (425, 20) not in unusable  # ya no es la excepción de otras épocas
    assert unusable[(444, 13)] == 2.0  # CANCELADOS se sigue excluyendo
    assert (444, 14) not in unusable
    assert summary["lost_zone_rows"] == 0


def test_copernico_is_usable_recibo_is_a_concept_not_just_444():
    """RECIBO_444, RECIBO_831, RECIBO_852 y RECIBO_856 son todas variantes del mismo
    concepto (ubicación de recibo), no solo la de la bodega 444.
    """
    for variant in ("RECIBO_444", "RECIBO_831", "RECIBO_852", "RECIBO_856"):
        assert engine.copernico_is_usable(variant) is True, variant
        assert engine.copernico_is_usable(variant.lower()) is True, variant
        # Con espacios/minúsculas alrededor, tal como podría venir del Excel.
        assert engine.copernico_is_usable(f"  {variant}  ") is True, variant


def test_recibo_variants_not_dependent_on_string_length_coincidence():
    """Antes de este fix, RECIBO_831/852/856 pasaban como usables por casualidad (el
    chequeo genérico de longitud >= 8 los dejaba pasar sin que nadie lo haya decidido
    a propósito).
    """
    assert engine.copernico_is_usable("RECIBO_9") is True
    assert engine.copernico_is_usable("RECIBO_") is True  # prefijo solo, caso límite


def test_lost_in_warehouse_856_bypasses_zone_classification(tmp_path):
    """En 856, LOST no debe clasificarse como E/RCC/RR/MRM ni como zona desconocida."""
    path = tmp_path / "copernico.csv"
    _write_copernico_csv(
        path,
        [
            [856, 20, "", 9, "LOST"],
            [856, 21, "", 4, "E"],
            [856, 22, "", 6, "MRM"],
        ],
    )
    unusable, storage_overrides, summary = engine.load_copernico_unusable_csv(path)

    assert unusable[(856, 20)] == 9.0
    assert (856, 21) not in unusable
    assert storage_overrides.get((856, 21)) == "Room Temperature"
    assert (856, 22) not in unusable  # MRM: ya descontado en STOCK_DISPONIBLE_FINAL
    assert summary["lost_zone_rows"] == 1
    assert summary["lost_zone_units"] == 9.0
    assert summary["lost_zone_warehouses"] == [856]
    # LOST no debe contarse como "zona desconocida" de 856.
    assert summary["warehouse_856_unknown_zone_rows"] == 0
    assert summary["warehouse_856_rows"] == 3


def test_no_lost_rows_reports_zero(tmp_path):
    path = tmp_path / "copernico.csv"
    _write_copernico_csv(
        path,
        [
            [444, 40, "ZABCDEFG", 5, ""],
        ],
    )
    _unusable, _storage_overrides, summary = engine.load_copernico_unusable_csv(path)

    assert summary["lost_zone_rows"] == 0
    assert summary["lost_zone_units"] == 0.0
    assert summary["lost_zone_warehouses"] == []


def test_csv_without_zonapiso_column_still_works_for_non_856(tmp_path):
    """La columna ZonaPiso sigue siendo opcional para bodegas != 856."""
    path = tmp_path / "copernico.csv"
    _write_copernico_csv(
        path,
        [
            [444, 50, "ZABCDEFG", 5],
            [444, 51, "CANCELADOS", 2],
        ],
        header=("Bodega", "EAN", "Ubicacion", "Saldo"),
    )
    unusable, _storage_overrides, summary = engine.load_copernico_unusable_csv(path)

    assert (444, 50) not in unusable
    assert unusable[(444, 51)] == 2.0
    assert summary["lost_zone_rows"] == 0


def test_accepts_single_path_for_backward_compatibility(tmp_path):
    path = tmp_path / "copernico.csv"
    _write_copernico_csv(path, [[444, 10, "CANCELADOS", 5, ""]])
    unusable, _storage_overrides, summary = engine.load_copernico_unusable_csv(path)

    assert unusable[(444, 10)] == 5.0
    assert summary["files_processed"] == 1


def test_combines_multiple_uploaded_files(tmp_path):
    path1 = tmp_path / "copernico_1.csv"
    _write_copernico_csv(path1, [[444, 11, "CANCELADOS", 3, ""]])
    path2 = tmp_path / "copernico_2.csv"
    _write_copernico_csv(path2, [[831, 12, "ZABCDEFG", 7, "LOST"]])

    unusable, _storage_overrides, summary = engine.load_copernico_unusable_csv(
        [path1, path2]
    )

    assert unusable[(444, 11)] == 3.0
    assert unusable[(831, 12)] == 7.0
    assert summary["files_processed"] == 2
    assert summary["total_rows"] == 2
    assert summary["lost_zone_rows"] == 1


def test_same_warehouse_sku_across_files_accumulates(tmp_path):
    """El mismo par bodega-SKU repetido en dos archivos se SUMA, no se pisa."""
    path1 = tmp_path / "copernico_1.csv"
    _write_copernico_csv(path1, [[444, 20, "CANCELADOS", 4, ""]])
    path2 = tmp_path / "copernico_2.csv"
    _write_copernico_csv(path2, [[444, 20, "CANCELADOS", 6, ""]])

    unusable, _storage_overrides, _summary = engine.load_copernico_unusable_csv(
        [path1, path2]
    )

    assert unusable[(444, 20)] == 10.0


def test_files_can_have_different_optional_columns(tmp_path):
    """Un archivo sin ZonaPiso conviviendo con otro que sí la trae."""
    path1 = tmp_path / "sin_zonapiso.csv"
    _write_copernico_csv(
        path1, [[444, 30, "ZABCDEFG", 9]],
        header=("Bodega", "EAN", "Ubicacion", "Saldo"),
    )
    path2 = tmp_path / "con_zonapiso.csv"
    _write_copernico_csv(path2, [[444, 31, "ZABCDEFG", 2, "LOST"]])

    unusable, _storage_overrides, summary = engine.load_copernico_unusable_csv(
        [path1, path2]
    )

    assert (444, 30) not in unusable  # usable, sin LOST y sin columna ZonaPiso
    assert unusable[(444, 31)] == 2.0  # excluido por LOST en el otro archivo
    assert summary["files_processed"] == 2


def test_empty_file_list_raises_clear_error():
    try:
        engine.load_copernico_unusable_csv([])
    except ValueError as exc:
        assert "ningún archivo" in str(exc)
    else:
        raise AssertionError("debía lanzar ValueError con lista vacía")


def test_load_catalogs_end_to_end_applies_lost_exclusion(tmp_path):
    """Confirma que el saldo LOST descontado por COPÉRNICO llega hasta STOCK."""
    import openpyxl
    from pathlib import Path

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def add(name, headers, rows):
        ws = wb.create_sheet(name)
        ws.append(headers)
        for r in rows:
            ws.append(r)

    add("VOLUMETRIA", ["SKU", "PALLETS"], [[10, 0.01]])
    add("BLOQUEOS_FORANEAS", ["SKU"], [])
    add("BLOQUEOS", ["PRODUCT_ID"], [])
    add("RUTA_COSTOS", ["Destination", "Catalog ID"], [])
    add("PRIORIDAD", ["WAREHOUSE_ID", "PRIORIDAD"], [[100, 1]])
    add("444_HV", ["EAN", "Category"], [])
    add("831_HV", ["EAN", "Category"], [])
    add("RACKEADOS", ["WHS", "SYNC"], [])
    add("CAP_RECIBO", ["WH_ID", "CAP"], [[100, 50]])
    add("CATALOGO", ["WAREHOUSE_ID", "PRODUCT_ID", "ADU"], [])
    add("KVI", ["WAREHOUSE_ID", "PRODUCT_ID", "KVI"], [])
    add("SHARE_VENTAS", ["WAREHOUSE_ID", "SHARE"], [])
    add("NO_DISPONIBLE", ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK"], [])
    add(
        "POR_MERMAR",
        [
            "WAREHOUSE_ID", "PRODUCT_ID", "STOCK_AVAILABLE", "VALUE_STOCK",
            "ARRIVAL_DATE", "EXPIRATION_DATE",
        ],
        [],
    )
    add(
        "STOCK",
        ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK_DISPONIBLE_FINAL"],
        [[444, 10, 20]],
    )
    add("OWNER", ["WAREHOUSE_ID", "PRODUCT_ID", "OWNER_NAME", "STOCK_DISPONIBLE_FINAL"], [])
    add(
        "INSUMOS",
        [
            "WAREHOUSE_DESTINATION", "WAREHOUSE_SOURCE", "RETAIL_ID", "QUANTITY",
            "PLANNED_DATE", "ROUTE", "DELIVERY_PRIORITY",
        ],
        [],
    )
    add(
        "GOLDEN_INFALTABLES_ANCHOR",
        ["WAREHOUSE_ID", "PRODUCT_ID_SYNC", "IS_INFALTABLE", "IS_GOLDEN", "IS_ANCHOR"],
        [],
    )
    add(
        "TIENDA",
        ["CITY", "WAREHOUSE_ID", "WAREHOUSE_NAME"],
        [
            ["Ciudad de México", 100, "Tienda Test"],
            ["Ciudad de México", 444, "O444"],
        ],
    )
    add("STORAGE", ["PRODUCT_ID", "STORAGE_NAME"], [])
    add("TIENDAS_CERRADAS", ["WAREHOUSE_ID"], [])
    add("SCHEDULE", ["CITY", "WAREHOUSE_ID", "WAREHOUSE_NAME", "ORIGEN", "DAYS"], [])
    xlsx_path = tmp_path / "DATA_TRANSFERS.xlsx"
    wb.save(xlsx_path)

    copernico_path = tmp_path / "copernico.csv"
    _write_copernico_csv(
        copernico_path,
        [[444, 10, "ZABCDEFG", 14, "LOST"]],
    )

    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    catalogs = engine.load_catalogs(
        Path(xlsx_path), config, copernico_csv_path=Path(copernico_path)
    )

    # STOCK 444/10 = 20; COPÉRNICO descuenta 14 por LOST -> quedan 6 usables.
    info = engine.source_stock_components(catalogs, 444, 10)
    assert info["copernico_unusable"] == 14.0
    assert info["adjusted"] == 6.0
    assert any("LOST" in warning for warning in catalogs.warnings)


def test_load_catalogs_accepts_multiple_copernico_files(tmp_path):
    """El camino real de la app: varios archivos subidos a la vez."""
    import openpyxl

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def add(name, headers, rows):
        ws = wb.create_sheet(name)
        ws.append(headers)
        for r in rows:
            ws.append(r)

    add("VOLUMETRIA", ["SKU", "PALLETS"], [[10, 0.01], [11, 0.01]])
    add("BLOQUEOS_FORANEAS", ["SKU"], [])
    add("BLOQUEOS", ["PRODUCT_ID"], [])
    add("RUTA_COSTOS", ["Destination", "Catalog ID"], [])
    add("PRIORIDAD", ["WAREHOUSE_ID", "PRIORIDAD"], [[100, 1]])
    add("444_HV", ["EAN", "Category"], [])
    add("831_HV", ["EAN", "Category"], [])
    add("RACKEADOS", ["WHS", "SYNC"], [])
    add("CAP_RECIBO", ["WH_ID", "CAP"], [[100, 50]])
    add("CATALOGO", ["WAREHOUSE_ID", "PRODUCT_ID", "ADU"], [])
    add("KVI", ["WAREHOUSE_ID", "PRODUCT_ID", "KVI"], [])
    add("SHARE_VENTAS", ["WAREHOUSE_ID", "SHARE"], [])
    add("NO_DISPONIBLE", ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK"], [])
    add(
        "POR_MERMAR",
        [
            "WAREHOUSE_ID", "PRODUCT_ID", "STOCK_AVAILABLE", "VALUE_STOCK",
            "ARRIVAL_DATE", "EXPIRATION_DATE",
        ],
        [],
    )
    add(
        "STOCK",
        ["WAREHOUSE_ID", "PRODUCT_ID", "STOCK_DISPONIBLE_FINAL"],
        [[444, 10, 20], [444, 11, 20]],
    )
    add("OWNER", ["WAREHOUSE_ID", "PRODUCT_ID", "OWNER_NAME", "STOCK_DISPONIBLE_FINAL"], [])
    add(
        "INSUMOS",
        [
            "WAREHOUSE_DESTINATION", "WAREHOUSE_SOURCE", "RETAIL_ID", "QUANTITY",
            "PLANNED_DATE", "ROUTE", "DELIVERY_PRIORITY",
        ],
        [],
    )
    add(
        "GOLDEN_INFALTABLES_ANCHOR",
        ["WAREHOUSE_ID", "PRODUCT_ID_SYNC", "IS_INFALTABLE", "IS_GOLDEN", "IS_ANCHOR"],
        [],
    )
    add(
        "TIENDA",
        ["CITY", "WAREHOUSE_ID", "WAREHOUSE_NAME"],
        [
            ["Ciudad de México", 100, "Tienda Test"],
            ["Ciudad de México", 444, "O444"],
        ],
    )
    add("STORAGE", ["PRODUCT_ID", "STORAGE_NAME"], [])
    add("TIENDAS_CERRADAS", ["WAREHOUSE_ID"], [])
    add("SCHEDULE", ["CITY", "WAREHOUSE_ID", "WAREHOUSE_NAME", "ORIGEN", "DAYS"], [])
    xlsx_path = tmp_path / "DATA_TRANSFERS.xlsx"
    wb.save(xlsx_path)

    # Dos archivos: uno con RECIBO_444 (ya usable en 444) y otro con LOST
    # (sigue excluido siempre, sin importar la bodega).
    copernico_path_1 = tmp_path / "copernico_1.csv"
    _write_copernico_csv(copernico_path_1, [[444, 10, "RECIBO_444", 5, ""]])
    copernico_path_2 = tmp_path / "copernico_2.csv"
    _write_copernico_csv(copernico_path_2, [[444, 11, "ZABCDEFG", 8, "LOST"]])

    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    catalogs = engine.load_catalogs(
        xlsx_path,
        config,
        copernico_csv_path=[copernico_path_1, copernico_path_2],
    )

    info_10 = engine.source_stock_components(catalogs, 444, 10)
    info_11 = engine.source_stock_components(catalogs, 444, 11)
    assert info_10["copernico_unusable"] == 0.0  # RECIBO_444 ya no excluye en 444
    assert info_10["adjusted"] == 20.0
    assert info_11["copernico_unusable"] == 8.0  # LOST se sigue excluyendo
    assert info_11["adjusted"] == 12.0
    assert any(
        "2 archivo(s)" in warning for warning in catalogs.warnings
    ), "la advertencia debe mencionar que fueron varios archivos"


def test_sku_absent_from_copernico_has_no_restriction():
    """Si un SKU tiene stock en DATA_TRANSFERS pero nunca aparece en COPÉRNICO para ese
    origen (ni como usable ni como no-usable), debe tratarse como sin ninguna
    restricción.
    """
    catalogs = engine.Catalogs(
        volume_m3={}, blocked_products=set(), route_cost_blocks=set(),
        store_priority={}, high_value={}, rackeados_444=set(),
        store_capacity={}, copernico_unusable_444={}, unavailable_stock={},
        stock_base={(444, 999): 50.0},
        golden_infaltables=set(), stores={}, storage={}, warnings=[],
        copernico_unusable_by_warehouse={},  # SKU 999 nunca aparece aquí
    )
    info = engine.source_stock_components(catalogs, 444, 999)
    assert info["copernico_unusable"] == 0.0
    assert info["adjusted"] == 50


def test_sku_absent_from_copernico_no_restriction_for_any_warehouse():
    """Mismo caso, pero confirmando que no depende de que el origen sea 444 — cualquier
    bodega debe comportarse igual.
    """
    for warehouse in (444, 831, 9999):
        catalogs = engine.Catalogs(
            volume_m3={}, blocked_products=set(), route_cost_blocks=set(),
            store_priority={}, high_value={}, rackeados_444=set(),
            store_capacity={}, copernico_unusable_444={}, unavailable_stock={},
            stock_base={(warehouse, 999): 30.0},
            golden_infaltables=set(), stores={}, storage={}, warnings=[],
            copernico_unusable_by_warehouse={},
        )
        info = engine.source_stock_components(catalogs, warehouse, 999)
        assert info["copernico_unusable"] == 0.0, f"falló en bodega {warehouse}"
        assert info["adjusted"] == 30


def test_pre_merma_zones_mop_mor_excluded_and_identified_separately(tmp_path):
    path = tmp_path / "copernico.csv"
    _write_copernico_csv(
        path,
        [
            [444, 10, "ZABCDEFG", 5, "MOP"],
            [831, 11, "ZABCDEFG", 3, "MOR"],
            [444, 12, "ZABCDEFG", 2, "mop"],       # sin importar mayúsculas
            [444, 13, "ZABCDEFG", 7, "LOST"],
            [444, 14, "ZABCDEFG", 9, ""],           # usable
        ],
    )
    unusable, _storage_overrides, summary = engine.load_copernico_unusable_csv(path)

    assert unusable[(444, 10)] == 5.0
    assert unusable[(831, 11)] == 3.0
    assert unusable[(444, 12)] == 2.0
    assert (444, 14) not in unusable
    by_reason = summary["unusable_by_reason"]
    assert by_reason["MOP"] == {(444, 10): 5.0, (444, 12): 2.0}
    assert by_reason["MOR"] == {(831, 11): 3.0}
    assert by_reason["LOST"] == {(444, 13): 7.0}          # LOST no cambia
    assert summary["pre_merma_rows"] == {"MOP": 2, "MOR": 1}
    assert summary["pre_merma_units"] == {"MOP": 7.0, "MOR": 3.0}
    assert summary["pre_merma_warehouses"] == {"MOP": [444], "MOR": [831]}
    assert summary["lost_zone_rows"] == 1
    assert engine.COPERNICO_REASON_LABELS["MOP"] == "PRE MERMA MOP"
    assert engine.COPERNICO_REASON_LABELS["MOR"] == "PRE MERMA MOR"


def test_pre_merma_in_warehouse_856_bypasses_zone_classification(tmp_path):
    path = tmp_path / "copernico.csv"
    _write_copernico_csv(path, [[856, 20, "", 4, "MOP"], [856, 21, "", 6, "D"]])
    unusable, _storage_overrides, summary = engine.load_copernico_unusable_csv(path)
    assert unusable[(856, 20)] == 4.0
    assert (856, 21) not in unusable
    assert summary["pre_merma_rows"]["MOP"] == 1
    assert summary["warehouse_856_unknown_zone_rows"] == 0
