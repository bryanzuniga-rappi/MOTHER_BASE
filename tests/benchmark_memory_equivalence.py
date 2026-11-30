"""Complete pipeline comparison: real output cells, CSVs and process RSS.

Run this same file in NEW processes with --source-root pointing at each version.
No production data, no tracemalloc overhead, no network and no input truncation.
"""
import argparse
import csv
import gc
import hashlib
import io
import json
from pathlib import Path
import resource
import sys
import time


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--source-root", required=True)
    parser.add_argument("--stores", type=int, default=40)
    parser.add_argument("--skus", type=int, default=500)
    parser.add_argument("--input-skus", type=int, default=500)
    parser.add_argument("--tasks", type=int, default=11000)
    parser.add_argument("--venom", action="store_true")
    args = parser.parse_args()
    sys.path.insert(0, str(Path(args.source_root).resolve()))
    from tests._streamlit_stub import install
    install()
    from tests.e2e_fixture import FakeUpload, build_workbook_bytes
    import modules.les_enfants_terribles as m
    import openpyxl
    from datetime import date
    stores = {1000 + i: "CDMX" for i in range(args.stores)}
    skus = list(range(10000, 10000 + args.skus))
    raw = build_workbook_bytes(stores, skus, origin_stock=100000)
    text = io.StringIO()
    writer = csv.writer(text)
    writer.writerow(["Warehouseid", "SKU ID", "Current Inventory", "Predicted Demand for selected duration",
        "Predicted Opening Inventory", "Replenishment Quantity for Plan Duration (MOV)",
        "Net Inter-Store Transfers", "Allocation (DOI Based)", "Source Id Before Multi Source",
        "Duration", "Primary Source Lead Time (Days)", "Primary Source Id",
        "Allocated Qty Before Multi Source", "Source Current Inv Before Multi Source",
        "Is Secondary Plan", "Link Type", "DOI", "DOH"])
    for index, (store, sku) in enumerate((s, p) for s in stores for p in skus[:args.input_skus]):
        doi = 5 if index % 32 == 0 else 0
        writer.writerow([store, sku, 0, index % 7 + 1, 5 if index % 9 == 0 else 0,
            5 if index % 3 == 0 else 0, 0, doi, 444, 3, 2, 444, doi, 100000,
            "No", "Transfer", index % 3, index % 5])
    upload = FakeUpload("fountain9.csv", text.getvalue().encode())
    del text, writer
    gc.collect()
    started = time.perf_counter()
    run = m.execute_planning(uploaded_copernico=[], uploaded_plans=[upload], database_bytes=raw,
        origins=(444,), max_tasks=args.tasks, run_date=date(2026, 11, 30),
        include_insumos=False, enable_closed_stores_rule=False, block_fruver_811=False,
        block_off_schedule_shipments=False, exclude_fountain9_outlier_stores=False,
        include_avl_fill=True, include_preventive_fill=True,
        include_venom_engine=args.venom, venom_origins=(444,), venom_destinations=tuple(stores),
        venom_manual_skus_by_origin={444: set(skus[:47])}, venom_only_manual_skus=True,
        venom_lead_time_days=2)
    elapsed = time.perf_counter() - started
    rss = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024
    digest = hashlib.sha256()
    counts = {}
    excluded_csv_fields = {"reconciliation_seconds"}
    for filename in sorted(run["files"], key=lambda v: Path(v).name):
        path = Path(filename)
        if path.suffix == ".xlsx":
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                for sheet in wb:
                    digest.update(sheet.title.encode())
                    count = 0
                    for row in sheet.iter_rows(values_only=True):
                        # Version stamps and measured duration are provenance,
                        # not business output; every other cell is compared.
                        if sheet.title == "RESUMEN" and row and row[0] == "BUILD":
                            row = (row[0], "<BUILD>", *row[2:])
                        digest.update(json.dumps(row, ensure_ascii=False, default=str).encode())
                        count += 1
                    counts[sheet.title] = count
            finally:
                wb.close()
        elif path.suffix == ".csv":
            digest.update(path.name.encode())
            with path.open(encoding="utf-8-sig", newline="") as handle:
                reader = csv.DictReader(handle)
                digest.update(json.dumps([c for c in reader.fieldnames if c not in excluded_csv_fields]).encode())
                count = 0
                for row in reader:
                    digest.update(json.dumps({k: v for k, v in row.items() if k not in excluded_csv_fields},
                                             ensure_ascii=False).encode())
                    count += 1
                counts[path.name] = count
    print("EQUIVALENCE " + json.dumps({"catalog_pairs": args.stores * args.skus,
        "input_pairs": args.stores * min(args.input_skus, args.skus), "venom": args.venom,
        "peak_rss_mib": round(rss, 2), "seconds": round(elapsed, 3),
        "tasks": run["tasks"], "units": run["units"], "swa": run["swa_report"]["swa_ganado"],
        "output_cells_csv_digest": digest.hexdigest(), "counts": counts}), flush=True)


if __name__ == "__main__":
    main()
