"""Conciliación final de Venom: límites, DDMRP y rendimiento incremental."""
from datetime import date
import csv
import io
from pathlib import Path
from unittest.mock import patch
import random
import openpyxl

import modelo_abasto as engine
from engines.venom_engine import VENOM_REASON
from engines.venom_reconciliation import reconcile_venom_planning
from tests.test_venom_engine import make_catalogs
from tests.e2e_fixture import FakeUpload, build_workbook_bytes
import modules.les_enfants_terribles as m


def options(**changes):
    values = dict(venom_origins=(444,), venom_destinations=(100,),
        section_types={"IS_GOLDEN"}, lead_time_days=5,
        consider_current_planning=True, catalog_lookup={(100, 10): {"adu": 2.0}},
        closed_or_excluded_store_ids=set(), blocked_cities=())
    values.update(changes)
    return values


def normal_row(sku=20, destination=100, quantity=3):
    return dict(WAREHOUSE_DESTINATION=destination, RETAIL_ID=sku, SKU_NAME="",
        PREDICTED_OPENING_INVENTORY=0, PREDICTED_DEMAND=quantity,
        CURRENT_INVENTORY=0, MOV_ORIGINAL=quantity, INPUT_ROW=sku,
        ES_MANUAL_FORECAST_ZERO=False)


def plan(cat, config, rows):
    result = engine.plan_transfers(rows, cat, config)
    for row in result.allocation_rows:
        row["PLANNING_REASON"] = m.PLANNING_REASON_OTACON
    engine.apply_owner_inventory_partition(result, cat, config)
    return result


def close(result, cat, config, **changes):
    return reconcile_venom_planning(result, cat, config,
        base_attribution=m.attribute_row,
        allocation_attribution=lambda row: m.ENGINE_COVERAGE_BY_REASON.get(
            row.get("PLANNING_REASON", ""), ("Otacon", m.COVERAGE_FOUNTAIN9)),
        **options(**changes))


def test_no_artificial_venom_from_pre_reserved_stock():
    cat = make_catalogs(stock_base={(444, 10): 40, (100, 10): 5})
    config = engine.Config(origin_warehouses=(444,), max_tasks=100)
    result = plan(cat, config, [normal_row(10, quantity=40)])
    summary = close(result, cat, config)
    assert summary["tasks_added"] == summary["normal_tasks_removed"] == 0
    assert result.tasks_used == 1
    assert sum(row["QUANTITY"] for row in result.allocation_rows) == 40


def test_tight_budget_removes_lowest_marginal_swa_and_includes_venom():
    cat = make_catalogs(stock_base={(444, 10): 100, (444, 20): 100},
                        swa_potential_gain={(100, 10): 1, (100, 20): .01})
    config = engine.Config(origin_warehouses=(444,), max_tasks=2)
    result = plan(cat, config, [normal_row(10, quantity=5), normal_row(20)])
    summary = close(result, cat, config)
    assert summary["normal_tasks_removed"] == summary["tasks_added"] == 1
    assert result.tasks_used == 2
    assert any(row["RETAIL_ID"] == 10 and "VENOM" not in row["PLANNING_REASON"] for row in result.allocation_rows)
    assert sum(row["CANTIDAD_ASIGNADA"] for row in result.base_rows) == sum(row["QUANTITY"] for row in result.allocation_rows)


def test_removing_same_pair_recalculates_venom_quantity_not_stale_on_order():
    cat = make_catalogs(stock_base={(444, 10): 100, (100, 10): 5})
    config = engine.Config(origin_warehouses=(444,), max_tasks=1)
    result = plan(cat, config, [normal_row(10, quantity=5)])
    summary = close(result, cat, config)
    assert summary["normal_tasks_removed"] == 1
    assert summary["units_sent"] == 28
    assert len(result.allocation_rows) == result.tasks_used == 1
    assert result.allocation_rows[0]["PLANNING_REASON"] == VENOM_REASON


def test_current_planning_toggle_is_preserved():
    quantities = []
    for consider in (True, False):
        cat = make_catalogs(stock_base={(444, 10): 100, (100, 10): 5})
        config = engine.Config(origin_warehouses=(444,), max_tasks=2)
        result = plan(cat, config, [normal_row(10, quantity=5)])
        quantities.append(close(result, cat, config, consider_current_planning=consider)["units_sent"])
    assert quantities == [23, 28]


def test_removal_activates_another_previously_healthy_venom_pair():
    cat = make_catalogs(stock_base={(444, 10): 100, (444, 20): 100},
        golden_products={(100, 10), (100, 20)}, swa_potential_gain={(100, 10): 1, (100, 20): .01})
    config = engine.Config(origin_warehouses=(444,), max_tasks=2)
    result = plan(cat, config, [normal_row(10, quantity=1), normal_row(20, quantity=50)])
    summary = close(result, cat, config, catalog_lookup={(100, 10): {"adu": 2}, (100, 20): {"adu": 1}})
    assert summary["normal_tasks_removed"] == summary["tasks_added"] == 2
    assert result.tasks_used == 2
    assert all("VENOM" in row["PLANNING_REASON"] for row in result.allocation_rows)
    assert summary["reconciliation_evaluations"] <= 4


def test_committed_stock_is_released_but_no_overallocation_occurs():
    cat = make_catalogs(stock_base={(444, 10): 10, (100, 10): 0})
    config = engine.Config(origin_warehouses=(444,), max_tasks=2)
    result = plan(cat, config, [normal_row(10, quantity=10)])
    summary = close(result, cat, config)
    assert summary["normal_tasks_removed"] == 1
    assert summary["units_sent"] == 10
    assert sum(row["QUANTITY"] for row in result.allocation_rows) == 10
    assert cat.stock_base[(444, 10)] == 10


def test_owner_split_costs_real_tasks_and_dates_stay_separate():
    cat = make_catalogs(stock_base={(856, 10): 40, (100, 10): 5},
        stores={856: {"city": "MTY", "city_norm": "MTY", "warehouse_name": "856"},
                100: {"city": "MTY", "city_norm": "MTY", "warehouse_name": "Store"}},
        owner_stock={(856, 10, "A"): 20, (856, 10, "B"): 20})
    config = engine.Config(origin_warehouses=(856,), max_tasks=3)
    result = plan(cat, config, [normal_row(10, quantity=5)])
    summary = close(result, cat, config, venom_origins=(856,))
    assert summary["tasks_added"] == 2
    assert result.tasks_used == 3
    assert sum(row["QUANTITY"] for row in result.allocation_rows if row["OWNER_NAME"] == "A") <= 20
    engine.enrich_operational_bulk_rows(result.allocation_rows, cat, date(2026, 11, 30))
    assert all(row["PLANNED_DATE"] == "04-12-2026" for row in result.allocation_rows if "VENOM" in row["PLANNING_REASON"])


def test_blocked_or_no_demand_venom_does_not_remove_normal_tasks():
    for blocked in (True, False):
        cat = make_catalogs(stock_base={(444, 10): 100, (100, 10): 100 if not blocked else 0},
            blocked_storages_by_destination={100: frozenset({"room temperature"})} if blocked else {})
        config = engine.Config(origin_warehouses=(444,), max_tasks=1)
        result = plan(cat, config, [normal_row(20)])
        before = result.tasks_used
        summary = close(result, cat, config)
        assert summary["normal_tasks_removed"] == 0
        assert result.tasks_used == before


def test_volume_capacity_is_independent_and_respected():
    cat = make_catalogs(stock_base={(444, 10): 100, (100, 10): 5}, volume_m3={10: .01}, store_capacity={100: .1})
    config = engine.Config(origin_warehouses=(444,), max_tasks=2)
    result = plan(cat, config, [normal_row(10, quantity=5)])
    summary = close(result, cat, config, cap_to_store_capacity=True)
    assert summary["units_sent"] == 10
    assert result.capacity_rows[0]["M3_CONTABILIZADO_CAPACIDAD"] == .05


def test_timeout_keeps_a_valid_plan_and_reports_pending_work():
    cat = make_catalogs()
    config = engine.Config(origin_warehouses=(444,), max_tasks=1)
    result = plan(cat, config, [normal_row(20)])
    summary = close(result, cat, config, time_limit_seconds=0)
    assert summary["reconciliation_timed_out"] is True
    assert summary["normal_tasks_removed"] == 0
    assert summary["reconciliation_pending"] is None  # Preparación abortada antes de enumerar el universo.
    assert result.tasks_used <= 1
    assert any("pendiente" in warning for warning in result.warnings)


def test_memory_guard_preserves_normal_plan_without_reserving_anything():
    cat = make_catalogs()
    config = engine.Config(origin_warehouses=(444,), max_tasks=1)
    result = plan(cat, config, [normal_row(20)])
    before = [dict(row) for row in result.allocation_rows]
    with patch("engines.venom_reconciliation._memory_headroom", return_value=1024):
        summary = close(result, cat, config)
    assert summary["reconciliation_memory_limited"] is True
    assert summary["normal_tasks_removed"] == 0
    assert result.allocation_rows == before


def test_randomized_shared_stock_and_task_constraints_remain_consistent():
    for seed in range(100):
        rng = random.Random(seed)
        pairs = {(100, sku) for sku in (10, 20, 30)}
        stock = {(source, sku): rng.randint(1, 30) for source in (444, 831) for sku in (10, 20, 30)}
        stock.update({pair: rng.randint(0, 10) for pair in pairs})
        cat = make_catalogs(stock_base=stock, golden_products=pairs,
            volume_m3={sku: .01 for sku in (10, 20, 30)}, store_capacity={100: .5},
            swa_potential_gain={pair: rng.random() for pair in pairs})
        config = engine.Config(origin_warehouses=(444, 831), max_tasks=rng.randint(1, 6))
        rows = [normal_row(sku, quantity=rng.randint(1, 20)) for sku in (10, 20, 30)]
        result = plan(cat, config, rows)
        summary = close(result, cat, config, venom_origins=(444, 831),
            catalog_lookup={pair: {"adu": rng.uniform(.1, 3)} for pair in pairs},
            consider_current_planning=bool(seed % 2), cap_to_store_capacity=bool(seed % 3))
        assert result.tasks_used <= config.max_tasks
        assert sum(int(row["CANTIDAD_ASIGNADA"]) for row in result.base_rows) == sum(row["QUANTITY"] for row in result.allocation_rows)
        assert summary["reconciliation_evaluations"] <= len(pairs) + summary["normal_tasks_removed"]
        assert cat.stock_base == stock


def test_full_pipeline_counts_venom_in_cap_and_reports_only_survivors():
    plan_csv = io.StringIO()
    writer = csv.writer(plan_csv)
    writer.writerow(["Warehouseid", "SKU ID", "Current Inventory", "Predicted Demand for selected duration",
                     "Predicted Opening Inventory", "Replenishment Quantity for Plan Duration (MOV)",
                     "Net Inter-Store Transfers", "Allocation (DOI Based)", "Source Id Before Multi Source",
                     "Duration", "Primary Source Lead Time (Days)"])
    for sku in (10, 20, 30): writer.writerow([100, sku, 0, 5, 0, 5, 0, 5, 444, 3, 2])
    db = build_workbook_bytes({100: "CDMX"}, [10, 20, 30], origin_stock=100)
    for venom in (False, True):
        run = m.execute_planning(uploaded_copernico=[], uploaded_plans=[FakeUpload("f9.csv", plan_csv.getvalue().encode())],
            database_bytes=db, origins=(444,), max_tasks=3, run_date=date(2026, 11, 30),
            include_insumos=False, enable_closed_stores_rule=False, block_off_schedule_shipments=False,
            block_fruver_811=False, include_venom_engine=venom, venom_origins=(444,),
            venom_destinations=(100,), venom_manual_skus_by_origin={444: {10}},
            venom_only_manual_skus=True, venom_lead_time_days=5,
            include_kazuhira_engine=True, kazuhira_ignore_task_budget=venom)
        assert run["tasks"] == 3
        bulk = next(Path(path) for path in run["files"] if Path(path).name == "BulkCD_444.csv")
        with bulk.open(encoding="utf-8-sig", newline="") as handle: rows = list(csv.DictReader(handle))
        assert len(rows) == 3
        assert sum(item["UNIDADES"] for item in run["planned_by_engine_rows"]) == run["units"]
        if venom:
            assert run["venom"]["normal_tasks_before"] == 3
            assert run["venom"]["normal_tasks_removed"] == run["venom"]["tasks_added"] == 1
            assert all(row["PLANNED_DATE"] == "04-12-2026" for row in rows if "VENOM" in row["PLANNING_REASON"])
            assert any("VENOM" in row["CAUSAL"] for row in run["cuts_detail_rows"])
        else: assert not any("VENOM" in row["PLANNING_REASON"] for row in rows)


def test_shalashaska_and_liquid_reports_follow_final_reconciliation():
    from tests.e2e_fixture import build_plan_csv_bytes
    raw = build_workbook_bytes({100: "CDMX", 200: "CDMX"}, [10, 20, 30],
        extra_rows={"POR_MERMAR": [(444, 20, 50, 100, "2026-11-29", "2026-12-02")]})
    workbook = openpyxl.load_workbook(io.BytesIO(raw))
    sheet = workbook["TIENDA"]
    sheet.cell(1, 4, "SHARE")
    for index in range(2, sheet.max_row + 1): sheet.cell(index, 4, 1)
    data = io.BytesIO(); workbook.save(data); workbook.close()
    run = m.execute_planning(uploaded_copernico=[],
        uploaded_plans=[FakeUpload("f9.csv", build_plan_csv_bytes([(100, 10, 4), (200, 10, 4)]))],
        database_bytes=data.getvalue(), origins=(444,), max_tasks=5, run_date=date(2026, 11, 30),
        include_insumos=False, enable_closed_stores_rule=False, block_off_schedule_shipments=False,
        block_fruver_811=False, include_shalashaska_engine=True, include_liquid_engine=True,
        liquid_manual_skus_by_origin={444: {30}}, include_venom_engine=True,
        venom_origins=(444,), venom_destinations=(100, 200),
        venom_manual_skus_by_origin={444: {10}}, venom_only_manual_skus=True, venom_lead_time_days=5)
    assert run["tasks"] <= 5
    assert sum(row["UNIDADES"] for row in run["planned_by_engine_rows"]) == run["units"]
    for name in ("Shalashaska", "Liquid"):
        summary = run[name.lower()]
        field = "units_evacuated" if name == "Shalashaska" else "units_added"
        assert summary[field] == sum(row["UNIDADES"] for row in run["planned_by_engine_rows"] if row["ENGINE"] == name)
