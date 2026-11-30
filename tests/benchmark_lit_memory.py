"""Mide la corrida completa (lectura, engines, reportes y ZIP), en proceso nuevo.

python tests/benchmark_lit_memory.py --source-root /ruta/al/repo
El fixture es sintético. No mide el hosting ni la red de Google Sheets.
"""
import argparse
import csv
import hashlib
import io
import json
from pathlib import Path
import resource
import sys
import time
import tracemalloc


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--source-root", required=True)
    parser.add_argument("--stores", type=int, default=40)
    parser.add_argument("--skus", type=int, default=500)
    parser.add_argument("--input-skus", type=int, default=50)
    args = parser.parse_args()
    sys.path.insert(0, str(Path(args.source_root).resolve()))
    from tests._streamlit_stub import install
    install()
    from tests.e2e_fixture import FakeUpload, build_workbook_bytes
    import modules.les_enfants_terribles as m
    from datetime import date
    stores = {1000 + index: "CDMX" for index in range(args.stores)}
    skus = list(range(10000, 10000 + args.skus))
    bucket_rows = [(store, sku, 1, 1, 1) for store in stores for sku in skus]
    db = build_workbook_bytes(stores, skus, origin_stock=100000,
        extra_rows={"GOLDEN_INFALTABLES_ANCHOR": bucket_rows,
                    "KVI": [(store, sku, 1) for store in stores for sku in skus]})
    plan = io.StringIO()
    writer = csv.writer(plan)
    writer.writerow(["Warehouseid", "SKU ID", "Current Inventory", "Predicted Demand for selected duration",
                     "Predicted Opening Inventory", "Replenishment Quantity for Plan Duration (MOV)",
                     "Net Inter-Store Transfers", "Allocation (DOI Based)", "Source Id Before Multi Source",
                     "Duration", "Primary Source Lead Time (Days)"])
    for store in stores:
        for sku in skus[:args.input_skus]:
            writer.writerow([store, sku, 0, 5, 0, 5, 0, 5, 444, 3, 2])
    tracemalloc.start()
    started = time.perf_counter()
    run = m.execute_planning(uploaded_copernico=[],
        uploaded_plans=[FakeUpload("fixture.csv", plan.getvalue().encode())],
        database_bytes=db, origins=(444,), max_tasks=1500, run_date=date(2026, 11, 30),
        include_insumos=False, enable_closed_stores_rule=False, block_fruver_811=False,
        block_off_schedule_shipments=False, exclude_fountain9_outlier_stores=False,
        include_venom_engine=True, venom_origins=(444,), venom_destinations=tuple(stores),
        venom_manual_skus_by_origin={444: set(skus[:20])}, venom_only_manual_skus=True,
        venom_lead_time_days=5)
    elapsed = time.perf_counter() - started
    peak = tracemalloc.get_traced_memory()[1]
    tracemalloc.stop()
    process_peak = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024
    records = []
    for raw in run["files"]:
        path = Path(raw)
        if path.name.startswith("BulkCD_"):
            with path.open(encoding="utf-8-sig", newline="") as handle:
                records.extend(csv.DictReader(handle))
    canonical = json.dumps(sorted(records, key=lambda row: tuple(sorted(row.items()))), sort_keys=True)
    serialized = json.dumps(run, default=str).encode()
    stats = {"catalog_pairs": len(stores) * len(skus), "input_pairs": len(stores) * args.input_skus,
        "seconds_instrumented": round(elapsed, 3), "python_peak_mib": round(peak / 1024**2, 2),
        "process_peak_rss_mib": round(process_peak, 2),
        "returned_payload_mib": round(len(serialized) / 1024**2, 3),
        "tasks": run["tasks"], "units": run["units"], "swa": run["swa_report"]["swa_ganado"],
        "bulk_digest": hashlib.sha256(canonical.encode()).hexdigest()}
    print("FULL_BENCHMARK " + json.dumps(stats), flush=True)


if __name__ == "__main__":
    main()
