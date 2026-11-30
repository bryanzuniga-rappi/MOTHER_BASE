"""Regresiones de memoria, observabilidad y preservación de entregables de LIT."""
from contextlib import redirect_stderr
from datetime import date
import csv
import io
import json
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from tests._streamlit_stub import install
install()
import modelo_abasto as engine
import modules.les_enfants_terribles as m
from modules import planning_runtime as runtime
from tests.e2e_fixture import FakeUpload, build_workbook_bytes

st = m.st


def small_run(tmp_path):
    workspace = tmp_path / "previous"
    workspace.mkdir()
    archive = workspace / "result.zip"
    archive.write_bytes(b"previous completed archive")
    return {"workspace": str(workspace), "zip": str(archive), "files": [], "tasks": 1,
            "units": 5, "requirements": 1, "simulation": False, "analytics": {"summary": {}},
            "warnings": ["previous warning"], "logs": "previous log"}


def test_interned_report_keys_preserve_identity_values_and_order():
    rows = [{f"STOCK_BASE_{int('444')}": index, "WAREHOUSE_DESTINATION": 100} for index in range(100)]
    expected = [dict(row) for row in rows]
    for row in rows:
        identity = id(row)
        assert engine.compact_report_keys(row) is row
        assert id(row) == identity
    assert rows == expected
    assert len({id(next(iter(row))) for row in rows}) == 1


def test_deferred_download_does_not_read_until_clicked(tmp_path):
    path = tmp_path / "bulk.csv"
    path.write_bytes(b"abc")
    with patch.object(Path, "read_bytes", side_effect=AssertionError("eager read")):
        callback = runtime.deferred_download(path)
        assert callable(callback)
    with redirect_stderr(io.StringIO()):
        assert callback() == b"abc"


def test_primary_download_buttons_are_all_lazy(tmp_path):
    archive = tmp_path / "package.zip"
    bulk = tmp_path / "BulkCD_831.csv"
    fake = MagicMock()
    fake.columns.return_value = [MagicMock()]
    with patch.object(m, "st", fake), patch.object(Path, "read_bytes", side_effect=AssertionError("eager read")):
        m.render_primary_downloads({"zip": str(archive), "files": [str(bulk)], "simulation": False})
    assert fake.download_button.call_count == 2
    assert all(callable(call.kwargs["data"]) and call.kwargs["on_click"] == "ignore"
               for call in fake.download_button.call_args_list)


def test_failure_preserves_previous_files_and_restores_small_manifest(tmp_path):
    previous = small_run(tmp_path)
    failed_workspace = tmp_path / "failed"
    failed_workspace.mkdir()
    @runtime.serialized_planning
    def failing():
        runtime.set_workspace(failed_workspace)
        runtime.phase("test.before_failure")
        raise ValueError("intentional test failure")
    with patch.dict(st.session_state, {"last_run": previous}, clear=True), redirect_stderr(io.StringIO()):
        try:
            failing()
            assert False
        except ValueError:
            pass
        assert st.session_state["last_run"]["zip"] == previous["zip"]
        assert st.session_state["last_run"]["warnings"] == previous["warnings"]
        assert st.session_state["last_run"]["logs"] == previous["logs"]
        assert Path(previous["zip"]).exists()
        assert not runtime._RUN_LOCK.locked()
    text = (failed_workspace / "Diagnostico_Planeacion.log").read_text()
    assert "test.before_failure" in text and "run.failed" in text


def test_second_planning_is_rejected_before_any_input_is_loaded():
    runtime._RUN_LOCK.acquire()
    try:
        try:
            m.execute_planning()
            assert False
        except RuntimeError as exc:
            assert "Ya hay una planeación" in str(exc)
    finally:
        runtime._RUN_LOCK.release()


def test_low_memory_stops_safely_before_the_function_body(tmp_path):
    previous = small_run(tmp_path)
    executed = []
    @runtime.serialized_planning
    def heavy():
        executed.append(True)
    with patch.dict(st.session_state, {"last_run": previous}, clear=True), redirect_stderr(io.StringIO()), \
         patch.object(runtime, "memory_snapshot", return_value={"headroom_mib": 1, "rss_mib": 999}):
        try:
            heavy()
            assert False
        except RuntimeError as exc:
            assert "Memoria insuficiente" in str(exc)
        assert not executed
        assert Path(st.session_state["last_run"]["zip"]).exists()


def test_stdout_preview_is_bounded_but_server_log_is_not_truncated():
    output = io.StringIO()
    stream = runtime.BoundedRunLog(limit=1024)
    with redirect_stderr(output):
        stream.write("a" * 5000)
        stream.write("b" * 5000)
    assert len(stream.getvalue()) == 1024
    assert len(output.getvalue()) == 10000


def test_pdf_preview_limit_does_not_change_priority_totals():
    base = [dict(WAREHOUSE_DESTINATION=100, RETAIL_ID=sku, CITY="CDMX", WAREHOUSE_NAME="Store",
        SKU_NAME="SKU", TIPO_PRIORIDAD_PRODUCTO="GOLDEN", CANTIDAD_OBJETIVO=100,
        CANTIDAD_ASIGNADA=sku % 3, ASIGNADO_444=sku % 3, M3_ASIGNADO=.01,
        TIPO_DE_CORTE="TEST", ORIGENES_USADOS="444") for sku in range(100)]
    result = SimpleNamespace(base_rows=base)
    full = m.build_golden_analytics(result)
    small = m.build_golden_analytics(result, detail_limit=20)
    assert small["summary"] == full["summary"]
    assert small["detail_rows"] == full["detail_rows"][:20]


def pipeline_with_audit(rows=120, catalog_capture=None):
    plan = io.StringIO()
    writer = csv.writer(plan)
    writer.writerow(["Warehouseid", "SKU ID", "Current Inventory", "Predicted Demand for selected duration",
                     "Predicted Opening Inventory", "Replenishment Quantity for Plan Duration (MOV)",
                     "Net Inter-Store Transfers", "Allocation (DOI Based)", "Source Id Before Multi Source",
                     "Duration", "Primary Source Lead Time (Days)"])
    for sku in range(10, 10 + rows): writer.writerow([100, sku, 0, 5, 0, 5, 0, 5, 444, 3, 2])
    database = build_workbook_bytes({100: "CDMX"}, list(range(10, 10 + rows)), origin_stock=100)
    return m.execute_planning(uploaded_copernico=[], uploaded_plans=[FakeUpload("fixture.csv", plan.getvalue().encode())],
        database_bytes=database, origins=(444,), max_tasks=500, run_date=date(2026, 11, 30),
        include_insumos=False, enable_closed_stores_rule=False, block_fruver_811=False,
        block_off_schedule_shipments=False, exclude_fountain9_outlier_stores=False,
        include_venom_engine=True, venom_origins=(444,), venom_destinations=(100,),
        venom_manual_skus_by_origin={444: {10}}, venom_only_manual_skus=True, venom_lead_time_days=5)


def test_pipeline_keeps_full_exports_but_not_full_audit_in_session():
    with redirect_stderr(io.StringIO()), \
         patch.object(m, "build_bucket_universe_report", side_effect=AssertionError("hidden diagnostic")), \
         patch.object(m, "build_golden_infaltable_anchor_health_check", side_effect=AssertionError("hidden diagnostic")), \
         patch.object(m, "load_venom_catalog_lookup", side_effect=AssertionError("second catalog")), \
         patch.object(m, "load_avl_catalog_rows", wraps=m.load_avl_catalog_rows) as loader, \
         patch.object(m, "write_executive_pdf", wraps=m.write_executive_pdf) as pdf:
        run = pipeline_with_audit()
    assert loader.call_count == 1
    assert run["fountain9_audit_count"] == 120
    assert len(run["fountain9_audit"]) == 100
    assert "fountain9_instructions" not in run["input_consolidation"]
    with Path(run["fountain9_audit_file"]).open(encoding="utf-8-sig", newline="") as handle:
        assert len(list(csv.DictReader(handle))) == 120
    assert pdf.call_args.kwargs["fountain9_audit_totals"]["DOI_SOLICITADO"] == 600
    import openpyxl
    report = next(Path(path) for path in run["files"] if Path(path).name.startswith("Reporte_Planeacion_"))
    workbook = openpyxl.load_workbook(report, read_only=True, data_only=True)
    try:
        assert sum(1 for _ in workbook["AUDITORIA_FOUNTAIN9"].iter_rows()) == 121
    finally:
        workbook.close()
    assert "exports.workbook.start" in Path(run["diagnostic_log"]).read_text()
    assert not run["golden_universe_report"]["enabled"]
    assert Path(run["workspace"], "last_success.json").exists()


def test_catalog_aliases_preserve_max_adu_and_list_type(tmp_path):
    import openpyxl
    path = tmp_path / "catalog.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "CATALOGO"
    sheet.append(["WAREHOUSE_ID", "PRODUCT_ID", "ADU", "LIST_TYPE"])
    sheet.append([100, 10, 2, ""])
    sheet.append([100, 10, 5, "BL"])
    sheet.append([100, 20, 3, "WL"])
    workbook.save(path); workbook.close()
    rows, _, integrity = m.load_avl_catalog_rows(path, include_list_type=True)
    assert len(rows) == 2 and rows[0]["ADU"] == rows[0]["adu"] == 5
    assert rows[0]["list_type"] == "BL"
    assert integrity["catalog_duplicate_pairs"] == 1
