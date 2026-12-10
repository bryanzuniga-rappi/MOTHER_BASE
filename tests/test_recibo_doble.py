"""Pruebas de RECIBO_DOBLE: lectura/validación, partición del 831 y Venom regular."""

from datetime import date
from types import SimpleNamespace

import openpyxl
import pytest

import modelo_abasto as engine

from tests.test_schedule_block import make_catalogs

RUN_DATE = date(2026, 12, 7)  # D+1 = 08-12-2026, D+2 = 09-12-2026
D1, D2 = "08-12-2026", "09-12-2026"


# --- lectura y validación ----------------------------------------------------

def _sheet(rows, headers=("WH_ID", "CAPACIDAD", "LIMITE", "ORIGINAL", "DIFERENCIA")):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(list(headers))
    for row in rows:
        sheet.append(list(row))
    return sheet


def _read(rows, default=10.0, **kwargs):
    warnings = []
    capacity, limits = engine.read_cap_recibo_sheet(_sheet(rows, **kwargs), default, warnings)
    return capacity, limits


def test_limit_below_capacity_enters_recibo_doble():
    capacity, limits = _read(
        [(129, 22, 10, 14, -8), (804, 22, 9, 14, -8), (None, None, None, None, None)]
    )
    assert capacity == {129: 22.0, 804: 22.0}
    assert limits == {129: 10.0, 804: 9.0}


def test_limit_equal_or_blank_is_not_in_the_flow():
    capacity, limits = _read(
        [(49, 9, 9, 7, -2), (52, 14, None, 14, 0), (96, 0, 0, 0, 0)]
    )
    assert capacity == {49: 9.0, 52: 14.0, 96: 0.0}
    assert limits == {}


def test_limit_above_capacity_is_an_error():
    with pytest.raises(ValueError) as error:
        _read([(847, 20, 25, 10, 0), (129, 22, 10, 14, 0)])
    assert "847" in str(error.value)
    assert "129" not in str(error.value)


def test_missing_capacity_uses_default_and_limit_is_checked_against_it():
    _, limits = _read([(847, None, 6)])
    assert limits == {847: 6.0}
    with pytest.raises(ValueError):
        _read([(847, None, 12)])


@pytest.mark.parametrize("bad", ["abc", 0, -3])
def test_invalid_limit_is_an_error(bad):
    with pytest.raises(ValueError):
        _read([(847, 20, bad)])


def test_legacy_cap_header_and_missing_limit_column_still_work():
    capacity, limits = _read([(100, 50)], headers=("WH_ID", "CAP"))
    assert capacity == {100: 50.0}
    assert limits == {}


def test_other_columns_are_ignored_and_header_row_can_be_below_row_1():
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(["nota"])
    sheet.append(["WH_ID", "ORIGINAL", "CAPACIDAD", "LIMITE"])
    sheet.append([129, 99, 22, 10])
    capacity, limits = engine.read_cap_recibo_sheet(sheet, 10.0, [])
    assert capacity == {129: 22.0}
    assert limits == {129: 10.0}


def test_recibo_doble_sheet_is_no_longer_read():
    assert not hasattr(engine, "read_recibo_doble_sheet")


# --- partición ---------------------------------------------------------------

def _row(source, destination, sku, m3, date_text=D1, reason="FOUNTAIN9 · NAKED ENGINE"):
    return {
        "WAREHOUSE_SOURCE": source,
        "WAREHOUSE_DESTINATION": destination,
        "RETAIL_ID": sku,
        "QUANTITY": 1,
        "TOTAL_M3": m3,
        "PLANNED_DATE": date_text,
        "PLANNING_REASON": reason,
    }


def _catalogs(limits=None):
    return SimpleNamespace(recibo_doble=limits if limits is not None else {847: 10.0})


def _volumes(rows, source, date_text):
    return round(
        sum(
            r["TOTAL_M3"]
            for r in rows
            if r["WAREHOUSE_SOURCE"] == source and r["PLANNED_DATE"] == date_text
        ),
        6,
    )


EXAMPLE_831 = [3.5, 2.5, 1.8, 1.5, 1.2, 0.8, 0.4, 0.3]  # suma 12


def _example_rows(volume_444):
    rows = [_row(444, 847, 9000, volume_444)] if volume_444 else []
    rows += [_row(831, 847, 100 + i, m3) for i, m3 in enumerate(EXAMPLE_831)]
    return rows


def test_example_444_8_and_831_12_moves_biggest_lines_to_d2():
    rows = _example_rows(8.0)
    summary, notes = engine.apply_recibo_doble_split(rows, _catalogs(), RUN_DATE)

    assert _volumes(rows, 444, D1) == 8.0                      # 444 no se toca
    # presupuesto del 831 en D+1 = 10 - 8 = 2: queda solo lo que cabe tras mover
    # de mayor a menor (3.5, 2.5, 1.8, 1.5, 1.2 -> D+2; quedan 0.8+0.4+0.3 = 1.5)
    assert _volumes(rows, 831, D1) == 1.5
    assert _volumes(rows, 831, D2) == 10.5
    moved = sorted(r["TOTAL_M3"] for r in rows if r["PLANNED_DATE"] == D2)
    assert moved == [1.2, 1.5, 1.8, 2.5, 3.5]                   # las más grandes
    assert summary[0]["TIENDA"] == 847
    assert summary[0]["LINEAS_831_D2"] == 5
    assert any("remanente" in note for note in notes)           # D+2 > máximo


def test_big_lines_go_to_d2_and_small_lines_stay():
    rows = _example_rows(0.0)  # 444 no manda nada: presupuesto = 10, el 831 manda 12
    engine.apply_recibo_doble_split(rows, _catalogs(), RUN_DATE)
    assert _volumes(rows, 831, D2) == 3.5                       # solo la más grande
    assert _volumes(rows, 831, D1) == 8.5                       # D+1 queda bajo el máximo


def test_nothing_moves_when_total_is_within_limit():
    rows = [_row(444, 847, 1, 4.0), _row(831, 847, 2, 3.0), _row(831, 847, 3, 3.0)]
    summary, notes = engine.apply_recibo_doble_split(rows, _catalogs(), RUN_DATE)
    assert summary == [] and notes == []
    assert {r["PLANNED_DATE"] for r in rows} == {D1}


def test_444_alone_over_limit_sends_all_831_to_d2_with_warning():
    rows = [_row(444, 847, 1, 12.0), _row(831, 847, 2, 4.0), _row(831, 847, 3, 2.0)]
    summary, notes = engine.apply_recibo_doble_split(rows, _catalogs(), RUN_DATE)
    assert _volumes(rows, 444, D1) == 12.0
    assert _volumes(rows, 831, D1) == 0.0
    assert _volumes(rows, 831, D2) == 6.0
    assert any("444 solo" in note for note in notes)
    assert summary[0]["M3_831_D1"] == 0.0


def test_stores_not_in_recibo_doble_are_untouched():
    rows = [_row(831, 999, i, 5.0) for i in range(4)]            # 20 m³ a la 999
    summary, _ = engine.apply_recibo_doble_split(rows, _catalogs(), RUN_DATE)
    assert summary == []
    assert {r["PLANNED_DATE"] for r in rows} == {D1}


def test_other_sources_never_move():
    rows = [_row(811, 847, 1, 9.0), _row(831, 847, 2, 8.0), _row(831, 847, 3, 8.0)]
    engine.apply_recibo_doble_split(rows, _catalogs(), RUN_DATE)
    assert rows[0]["PLANNED_DATE"] == D1


def test_lines_are_never_split_and_same_sku_rows_move_together():
    # Dos filas del mismo SKU (dos engines) forman UNA línea del Bulk.
    rows = [
        _row(831, 847, 7, 4.0),
        _row(831, 847, 7, 4.0, reason="REMANENTE · OTACON ENGINE"),
        _row(831, 847, 8, 3.0),
    ]
    engine.apply_recibo_doble_split(rows, _catalogs(), RUN_DATE)
    assert rows[0]["PLANNED_DATE"] == rows[1]["PLANNED_DATE"] == D2
    assert rows[2]["PLANNED_DATE"] == D1


def test_separate_venom_line_is_not_counted_or_moved():
    venom = _row(831, 847, 5, 9.0, date_text="11-12-2026", reason="ENVIADO POR VENOM ENGINE")
    rows = [_row(831, 847, 1, 6.0), _row(831, 847, 2, 3.0), venom]
    summary, _ = engine.apply_recibo_doble_split(rows, _catalogs(), RUN_DATE)
    assert summary == []                                         # 9 en D+1 ≤ 10
    assert venom["PLANNED_DATE"] == "11-12-2026"


def test_regular_flow_venom_counts_and_moves_with_the_rest():
    venom = _row(831, 847, 5, 9.0, reason="ENVIADO POR VENOM ENGINE")
    venom["VENOM_REGULAR_FLOW"] = True
    rows = [_row(831, 847, 1, 6.0), _row(831, 847, 2, 3.0), venom]
    summary, _ = engine.apply_recibo_doble_split(rows, _catalogs(), RUN_DATE)
    assert venom["PLANNED_DATE"] == D2                          # la más grande
    assert _volumes(rows, 831, D1) == 9.0 and summary[0]["M3_831_D2"] == 9.0


def test_no_sheet_means_no_split():
    rows = [_row(831, 847, 1, 50.0)]
    assert engine.apply_recibo_doble_split(rows, _catalogs({}), RUN_DATE) == ([], [])


# --- fechas / storage / Venom ------------------------------------------------

def _catalogs_for_enrich():
    stores = {
        444: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "O444"},
        831: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "O831"},
        847: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": "Patriotismo"},
    }
    return make_catalogs(stores=stores, storage={10: "Freezer", 11: "Refrigerated"})


def test_444_and_831_are_always_room_temperature_d1():
    rows = [
        {"WAREHOUSE_SOURCE": 444, "WAREHOUSE_DESTINATION": 847, "RETAIL_ID": 10, "QUANTITY": 1},
        {"WAREHOUSE_SOURCE": 831, "WAREHOUSE_DESTINATION": 847, "RETAIL_ID": 11, "QUANTITY": 1},
    ]
    engine.enrich_operational_bulk_rows(rows, _catalogs_for_enrich(), RUN_DATE)
    assert [r["STORAGE"] for r in rows] == ["Room Temperature"] * 2
    assert [r["PLANNED_DATE"] for r in rows] == [D1, D1]


def _venom_row():
    return {
        "WAREHOUSE_SOURCE": 831, "WAREHOUSE_DESTINATION": 847, "RETAIL_ID": 10,
        "QUANTITY": 1, "PLANNING_REASON": "ENVIADO POR VENOM ENGINE",
    }


def test_venom_toggle_off_keeps_d_plus_4():
    rows = [_venom_row()]
    engine.enrich_operational_bulk_rows(rows, _catalogs_for_enrich(), RUN_DATE)
    assert rows[0]["PLANNED_DATE"] == "11-12-2026"
    assert engine.is_separate_venom_line(rows[0]) is True


def test_venom_toggle_on_uses_regular_date_and_merges_with_regular_line():
    regular = {
        "WAREHOUSE_SOURCE": 831, "WAREHOUSE_DESTINATION": 847, "RETAIL_ID": 10,
        "QUANTITY": 5, "PLANNING_REASON": "FOUNTAIN9 · NAKED ENGINE",
    }
    rows = [regular, _venom_row()]
    engine.enrich_operational_bulk_rows(
        rows, _catalogs_for_enrich(), RUN_DATE, venom_regular_flow=True
    )
    assert rows[1]["PLANNED_DATE"] == D1
    merged = engine.consolidate_operational_rows(rows)
    assert len(merged) == 1 and merged[0]["QUANTITY"] == 6


def test_bulk_csv_merges_regular_flow_venom_into_one_line_with_both_reasons():
    from tests._streamlit_stub import install as _install

    _install()
    import modules.les_enfants_terribles as lit

    base = {
        "WAREHOUSE_SOURCE": 831, "WAREHOUSE_DESTINATION": 847, "RETAIL_ID": 10,
        "ROUTE": "1", "DELIVERY_PRIORITY": "1", "STORAGE": "Room Temperature",
        "OWNER_NAME": "", "PLANNED_DATE": D1,
    }
    regular = {**base, "QUANTITY": 5, "PLANNING_REASON": "FOUNTAIN9 · NAKED ENGINE"}
    venom = {
        **base, "QUANTITY": 2, "PLANNING_REASON": "ENVIADO POR VENOM ENGINE",
        "VENOM_REGULAR_FLOW": True,
    }
    merged = lit.consolidate_bulk_rows([regular, venom])
    assert len(merged) == 1 and merged[0]["QUANTITY"] == 7
    assert "ENVIADO POR VENOM ENGINE" in merged[0]["PLANNING_REASON"]
    assert "NAKED" in merged[0]["PLANNING_REASON"]
    # apagado: siguen siendo dos líneas (la de Venom con su propia fecha)
    venom_off = {**venom, "VENOM_REGULAR_FLOW": False, "PLANNED_DATE": "11-12-2026"}
    assert len(lit.consolidate_bulk_rows([regular, venom_off])) == 2


def test_execute_planning_accepts_the_new_toggle_and_ui_passes_it():
    import inspect
    from tests._streamlit_stub import install as _install

    _install()
    import modules.les_enfants_terribles as lit

    assert "venom_regular_flow" in inspect.signature(lit.execute_planning).parameters
    assert "venom_regular_flow=venom_regular_flow" in inspect.getsource(lit.render)


def test_load_catalogs_reads_capacity_and_limit_from_cap_recibo(tmp_path):
    from tests.e2e_fixture import build_workbook_bytes

    path = tmp_path / "dt.xlsx"
    path.write_bytes(
        build_workbook_bytes(
            {100: "CDMX", 101: "CDMX"},
            [10],
            extra_rows={"CAP_RECIBO": [(100, 22, 10), (101, 9, 9)]},
        )
    )
    catalogs = engine.load_catalogs(
        path, engine.Config(origin_warehouses=(444,), max_tasks=100)
    )
    assert catalogs.store_capacity[100] == 22.0
    assert catalogs.store_capacity[101] == 9.0
    assert catalogs.recibo_doble == {100: 10.0}


# --- KVI ahora vive en GOLDEN_INFALTABLES_ANCHOR (columna IS_KVI) -----------

def _load_with_golden(tmp_path, rows, headers=None):
    import openpyxl as xl
    from tests.e2e_fixture import build_workbook_bytes

    path = tmp_path / "dt.xlsx"
    path.write_bytes(
        build_workbook_bytes(
            {100: "CDMX"}, [10], extra_rows={"GOLDEN_INFALTABLES_ANCHOR": rows}
        )
    )
    if headers is not None:
        workbook = xl.load_workbook(path)
        sheet = workbook["GOLDEN_INFALTABLES_ANCHOR"]
        sheet.delete_rows(1)
        sheet.insert_rows(1)
        for index, header in enumerate(headers, start=1):
            sheet.cell(row=1, column=index, value=header)
        workbook.save(path)
    return engine.load_catalogs(
        path, engine.Config(origin_warehouses=(444,), max_tasks=100)
    )


def test_kvi_is_read_from_is_kvi_column_of_golden_sheet(tmp_path):
    catalogs = _load_with_golden(
        tmp_path,
        [(100, 10, "No", "No", "No", "Yes"), (100, 11, "Yes", "No", "No", "No")],
    )
    assert catalogs.kvi_products == {(100, 10)}
    assert catalogs.infaltable_products == {(100, 11)}


def test_missing_is_kvi_column_is_an_error(tmp_path):
    with pytest.raises(ValueError):
        _load_with_golden(
            tmp_path,
            [(100, 10, "No", "No", "No")],
            headers=["WAREHOUSE_ID", "PRODUCT_ID_SYNC", "IS_INFALTABLE", "IS_GOLDEN", "IS_ANCHOR"],
        )


def test_kvi_sheet_is_not_required_anymore(tmp_path):
    from tests._streamlit_stub import install

    install()
    from modules import les_enfants_terribles as lit

    assert "KVI" not in lit.REQUIRED_DATABASE_SHEETS
    assert "KVI" not in lit.ALEPH_SHEETS
    assert "KVI" not in lit.SHEET_DESCRIPTIONS
