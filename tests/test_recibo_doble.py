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

def _sheet(rows):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(["WAREHOUSE", "PALLETS"])  # fila 1 = encabezados
    for row in rows:
        sheet.append(list(row))
    return sheet


def test_reads_limits_by_position_and_skips_header():
    warnings = []
    limits = engine.read_recibo_doble_sheet(
        _sheet([(847, 10), (129, "8.5"), (None, None)]),
        {847: 20.0, 129: 20.0},
        10.0,
        warnings,
    )
    assert limits == {847: 10.0, 129: 8.5}


def test_capacity_must_be_at_least_the_declared_limit():
    with pytest.raises(ValueError) as error:
        engine.read_recibo_doble_sheet(
            _sheet([(847, 25), (129, 5)]), {847: 20.0, 129: 20.0}, 10.0, []
        )
    assert "847" in str(error.value)
    assert "129" not in str(error.value)


def test_store_without_cap_recibo_uses_default_capacity_of_10():
    assert engine.read_recibo_doble_sheet(_sheet([(847, 10)]), {}, 10.0, []) == {
        847: 10.0
    }
    with pytest.raises(ValueError):
        engine.read_recibo_doble_sheet(_sheet([(847, 12)]), {}, 10.0, [])


@pytest.mark.parametrize("bad", [None, "", "abc", 0, -3])
def test_invalid_limit_is_an_error(bad):
    with pytest.raises(ValueError):
        engine.read_recibo_doble_sheet(_sheet([(847, bad)]), {847: 20.0}, 10.0, [])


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
