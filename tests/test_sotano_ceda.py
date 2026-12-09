"""SOTANO_CEDA: SKUs de 811/834 salen en un Bulk aparte del normal."""

import csv
from pathlib import Path
from types import SimpleNamespace

from tests._streamlit_stub import install as _install_streamlit_stub

_install_streamlit_stub()

import modelo_abasto as engine  # noqa: E402
from modules import les_enfants_terribles as lit  # noqa: E402


def _row(source, dest, sku, qty, reason="SOLIDUS"):
    return {
        "WAREHOUSE_DESTINATION": dest, "WAREHOUSE_NAME": f"T{dest}",
        "WAREHOUSE_SOURCE": source, "RETAIL_ID": sku, "QUANTITY": qty,
        "TOTAL_M3": 0.1, "PLANNED_DATE": "08-12-2026", "ROUTE": "R",
        "DELIVERY_PRIORITY": 1, "CITY": "CDMX", "STORAGE": "Room Temperature",
        "VALUE": 1, "PRODUCT_NAME": "p", "CATEGORY_NAME": "c",
        "SWA_POTENTIAL_GAIN_COUNTRY": 0, "OWNER_NAME": "",
        "PLANNING_REASON": reason,
    }


def _read(path):
    with path.open(encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


def _setup(tmp_path, rows, skus):
    files = []
    for source in (811, 834, 444):
        sub = [r for r in rows if r["WAREHOUSE_SOURCE"] == source]
        if sub:
            path = tmp_path / f"BulkCD_{source}.csv"
            engine.write_csv(path, lit.consolidate_bulk_rows(sub), lit.BULK_OUTPUT_COLUMNS)
            files.append(path)
    return files, SimpleNamespace(allocation_rows=rows), SimpleNamespace(sotano_ceda_skus=skus)


def test_sotano_skus_leave_normal_bulk_and_get_own_file(tmp_path):
    rows = [
        _row(811, 1, 100, 3), _row(811, 1, 200, 2), _row(811, 2, 100, 5),
        _row(834, 1, 100, 4), _row(834, 1, 300, 1), _row(444, 1, 100, 9),
    ]
    files, result, catalogs = _setup(tmp_path, rows, {100})
    summary = lit.split_sotano_ceda_bulks(files, result, catalogs)

    names = {p.name for p in files}
    assert {"BulkCD_811_SOTANO.csv", "BulkCD_834_SOTANO.csv"} <= names
    assert {r["RETAIL_ID"] for r in _read(tmp_path / "BulkCD_811_SOTANO.csv")} == {"100"}
    assert {r["RETAIL_ID"] for r in _read(tmp_path / "BulkCD_811.csv")} == {"200"}
    assert {r["RETAIL_ID"] for r in _read(tmp_path / "BulkCD_834.csv")} == {"300"}
    assert summary[811] == {"lines": 2, "units": 8}
    # El 444 no se toca aunque el SKU esté en la hoja.
    assert [r["QUANTITY"] for r in _read(tmp_path / "BulkCD_444.csv")] == ["9"]


def test_normal_bulk_removed_when_everything_is_sotano(tmp_path):
    rows = [_row(811, 1, 100, 3)]
    files, result, catalogs = _setup(tmp_path, rows, {100})
    lit.split_sotano_ceda_bulks(files, result, catalogs)
    assert not (tmp_path / "BulkCD_811.csv").exists()
    assert [p.name for p in files] == ["BulkCD_811_SOTANO.csv"]


def test_venom_line_stays_separate_inside_sotano_bulk(tmp_path):
    rows = [_row(811, 1, 100, 3), _row(811, 1, 100, 2, reason="VENOM")]
    files, result, catalogs = _setup(tmp_path, rows, {100})
    rows[1]["PLANNED_DATE"] = "11-12-2026"
    lit.split_sotano_ceda_bulks(files, result, catalogs)
    assert len(_read(tmp_path / "BulkCD_811_SOTANO.csv")) == 2


def test_empty_sheet_changes_nothing(tmp_path):
    rows = [_row(811, 1, 100, 3)]
    files, result, catalogs = _setup(tmp_path, rows, set())
    assert lit.split_sotano_ceda_bulks(files, result, catalogs) == {}
    assert [p.name for p in files] == ["BulkCD_811.csv"]


def test_catalog_field_defaults_empty():
    assert engine.Catalogs.__dataclass_fields__["sotano_ceda_skus"].default_factory() == set()
