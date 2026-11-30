"""Benchmark reproducible del ajuste adicional, no de toda la corrida/Sheets.

Desde la raíz: python -m tests.benchmark_venom_reconciliation
tracemalloc mide sólo memoria Python adicional durante la conciliación.
"""
import json
import time
import tracemalloc

import modelo_abasto as engine
from tests.test_venom_reconciliation import make_catalogs, close
import modules.les_enfants_terribles as m


def benchmark(normal_tasks=15_000, candidates=1_000, measure_memory=False):
    stock = {(444, sku): 100 for sku in range(1, normal_tasks + 1)}
    cat = make_catalogs(stock_base=stock, volume_m3={}, golden_products=set(),
        swa_potential_gain={(100, sku): 1 if sku <= candidates else .001 for sku in range(1, normal_tasks + 1)})
    config = engine.Config(origin_warehouses=(444,), max_tasks=normal_tasks)
    allocations = [dict(WAREHOUSE_SOURCE=444, WAREHOUSE_DESTINATION=100,
        RETAIL_ID=sku, QUANTITY=1, OWNER_NAME="", PLANNING_REASON=m.PLANNING_REASON_OTACON)
        for sku in range(1, normal_tasks + 1)]
    base = [dict(WAREHOUSE_DESTINATION=100, RETAIL_ID=sku, CANTIDAD_ASIGNADA=1,
        CANTIDAD_OBJETIVO=1, ASIGNADO_444=1, M3_POR_UNIDAD=.002,
        REGLA_DEMANDA="OTACON_RESIDUAL", TIPO_DE_CORTE="OK COMPLETO")
        for sku in range(1, normal_tasks + 1)]
    result = engine.PlanningResult(base, allocations, [], [], normal_tasks, normal_tasks)
    lookup = {(100, sku): {"adu": 1} for sku in range(1, candidates + 1)}
    if measure_memory:
        tracemalloc.start()
    started = time.perf_counter()
    summary = close(result, cat, config, section_types=set(), only_manual_skus=True,
                    manual_skus_by_origin={444: set(range(1, candidates + 1))}, catalog_lookup=lookup)
    elapsed = time.perf_counter() - started
    peak = tracemalloc.get_traced_memory()[1] / (1024 * 1024) if measure_memory else None
    if measure_memory:
        tracemalloc.stop()
    assert result.tasks_used <= normal_tasks
    stats = dict(normal_tasks_before=normal_tasks, venom_candidates=candidates,
        normal_tasks_final=summary["normal_tasks_final"], venom_tasks=summary["tasks_added"],
        total_tasks=result.tasks_used, evaluations=summary["reconciliation_evaluations"],
        seconds=round(elapsed, 3), extra_python_peak_mib=round(peak, 2) if peak is not None else None,
        time_limited=summary["reconciliation_timed_out"],
        memory_limited=summary["reconciliation_memory_limited"])
    print(json.dumps(stats), flush=True)
    return stats


if __name__ == "__main__":
    benchmark()
    benchmark(measure_memory=True)
    benchmark(candidates=15_000)
