"""Net transfer bajo: la cantidad es la brecha a N DOH, no 3 unidades fijas."""

from tests._streamlit_stub import install as _install_streamlit_stub

_install_streamlit_stub()

from modules import les_enfants_terribles as lit  # noqa: E402

target = lit.net_transfer_doh_target


def test_gap_to_three_doh_rounds_up():
    assert target(adu=2.0, stock=0, incoming=0) == 6      # 2 × 3
    assert target(adu=0.4, stock=0, incoming=0) == 2      # 1.2 → 2
    assert target(adu=0.2, stock=0, incoming=0) == 1      # 0.6 → 1, nunca 0 con brecha


def test_stock_and_incoming_reduce_the_gap():
    assert target(adu=2.0, stock=1, incoming=0) == 5
    assert target(adu=2.0, stock=1, incoming=2) == 3
    assert target(adu=2.0, stock=2, incoming=4) == 0      # la posición ya cubre
    assert target(adu=2.0, stock=0, incoming=6) == 0


def test_without_adu_sends_one_only_when_position_is_zero():
    assert target(adu=0.0, stock=0, incoming=0) == 1
    assert target(adu=0.0, stock=1, incoming=0) == 0
    assert target(adu=0.0, stock=0, incoming=2) == 0


def test_target_doh_is_a_parameter():
    assert target(adu=2.0, stock=0, incoming=0, target_doh=2.0) == 4
    assert target(adu=2.0, stock=0, incoming=0, target_doh=5.0) == 10


def test_codec_defaults_and_wiring():
    import inspect

    defaults = lit.codec_origin_parameter_defaults([444])
    assert defaults["net_transfer_max"] == 2.0 and defaults["net_transfer_doh"] == 3.0
    xdock = lit.codec_origin_parameter_defaults([811, 834])
    assert xdock["net_transfer_max"] == 2.0
    assert "net_transfer_doh" in inspect.signature(lit.execute_planning).parameters
    assert "net_transfer_doh=net_transfer_doh" in inspect.getsource(lit)
