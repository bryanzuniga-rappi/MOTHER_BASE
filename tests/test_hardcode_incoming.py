"""Otacon: los mínimos forzados respetan el incoming en tránsito."""

import inspect

from tests._streamlit_stub import install as _install_streamlit_stub

_install_streamlit_stub()

from modules import les_enfants_terribles as lit  # noqa: E402

adjust = lit.hardcode_target_with_incoming


def row(demand, stock=0.0):
    return {"PREDICTED_DEMAND": demand, "CURRENT_INVENTORY": stock}


def test_without_incoming_keeps_the_minimum():
    assert adjust(2, row(0), 0.0) == 2
    assert adjust(2, row(5), 0.0) == 2


def test_forecast_zero_with_incoming_sends_nothing():
    assert adjust(2, row(0), 1.0) == 0


def test_incoming_covers_demand_sends_nothing():
    assert adjust(2, row(4), 4.0) == 0
    assert adjust(2, row(4, stock=1), 3.0) == 0


def test_incoming_short_sends_only_the_shortfall_without_floor():
    assert adjust(2, row(5), 4.0) == 1  # falta 1, no sube a 2
    assert adjust(2, row(5), 2.0) == 3  # falta 3, puede pasar del mínimo


def test_zero_base_target_stays_zero():
    assert adjust(0, row(5), 1.0) == 0


def test_otacon_loop_uses_the_helper_only_for_manual_hardcodes():
    source = inspect.getsource(lit.execute_planning)
    assert "hardcode_target_with_incoming" in source
    assert 'row.get("ES_MANUAL_FORECAST_ZERO")' in source
