"""Cierre incremental normal/Venom: una planeación, sin copias del catálogo.

Los pedidos normales sólo se retiran; las asignaciones Venom sólo crecen.
Cada retiro vuelve a evaluar únicamente su tienda-SKU si pertenece a Venom.
Esta monotonía evita ciclos de cortar/reponer y permite terminar con un plan
factible incluso si vence el límite de tiempo de conciliación.
"""
from collections import Counter, defaultdict, deque
from heapq import heappush, heappop
from itertools import chain
import math
import time

import modelo_abasto as engine
from engines.venom_engine import apply_venom_engine, compute_ddmrp_zones, TRIGGER_ZONES

MAX_RECONCILIATION_SECONDS = 15.0
MIN_MEMORY_HEADROOM = 64 * 1024 * 1024


def _memory_headroom():
    """Memoria libre del contenedor, si Linux publica su límite; sin dependencias."""
    for limit_path, usage_path in (
        ("/sys/fs/cgroup/memory.max", "/sys/fs/cgroup/memory.current"),
        ("/sys/fs/cgroup/memory/memory.limit_in_bytes", "/sys/fs/cgroup/memory/memory.usage_in_bytes"),
    ):
        try:
            with open(limit_path) as handle:
                limit = handle.read().strip()
            if limit == "max":
                return None
            with open(usage_path) as handle:
                used = int(handle.read().strip())
            return max(int(limit) - used, 0)
        except (OSError, ValueError):
            continue
    return None


def reconcile_venom_planning(
    result, catalogs, config, *, base_attribution, allocation_attribution,
    time_limit_seconds=MAX_RECONCILIATION_SECONDS, **options,
):
    """Retira tareas normales de menor SWA marginal y recalcula el DDMRP final.

    Selección greedy determinista, no un optimizador global exacto de SWA.
    Tiempo O((N+C) log N + asignaciones), memoria O(N+C); no reejecuta LIT ni
    vuelve a leer Sheets. OWNER debe estar resuelto antes de entrar.
    """
    started = time.monotonic()
    deadline = started + max(float(time_limit_seconds), 0)
    origins = tuple(options["venom_origins"])
    destinations = set(options["venom_destinations"])
    sections = set(options["section_types"]) - {"OOWL"}
    lookup = options["catalog_lookup"]
    excluded = options["closed_or_excluded_store_ids"]
    blocked_cities = set(options["blocked_cities"])
    consider = bool(options["consider_current_planning"])
    lt = float(options["lead_time_days"])
    ltf, vf = float(options.get("ltf", .5)), float(options.get("vf", .5))
    cycle = float(options.get("order_cycle_days", 0))
    trigger = options.get("trigger_zone", "yellow")
    multiple = int(options.get("shipping_multiple", 1))
    minimum = options.get("min_green_units")
    minimum = config.minimum_positive_quantity if minimum is None else float(minimum)
    if lt <= 0 or not 0 < ltf <= 1 or not 0 <= vf <= 1 or cycle < 0 or multiple < 1 or trigger not in TRIGGER_ZONES:
        raise ValueError("Venom: parámetros DDMRP inválidos.")
    if not origins or not destinations:
        raise ValueError("Venom: se requieren orígenes y destinos válidos.")
    headroom = _memory_headroom()
    if headroom is not None and headroom < MIN_MEMORY_HEADROOM:
        summary = apply_venom_engine(result, catalogs, config, precomputed_allocations={}, **options)
        summary.update(normal_tasks_before=result.tasks_used, normal_tasks_final=result.tasks_used,
                       normal_tasks_removed=0, normal_units_removed=0,
                       reconciliation_evaluations=0, reconciliation_candidates=0,
                       reconciliation_timed_out=False, reconciliation_memory_limited=True,
                       reconciliation_pending=None, global_task_limit=config.max_tasks,
                       reconciliation_seconds=round(time.monotonic() - started, 4))
        result.warnings.append("Venom pendiente: el contenedor tiene menos de 64 MiB libres. No se ejecutó la conciliación ni se recortó la planeación normal para proteger la sesión.")
        return summary

    candidates = set()
    candidate_streams = []
    if not options.get("only_manual_skus", False):
        for section, attr in (("IS_GOLDEN", "golden_products"), ("IS_INFALTABLE", "infaltable_products"),
                              ("IS_ANCHOR", "anchor_products"), ("IS_KVI", "kvi_products")):
            if section in sections:
                candidate_streams.append(pair for pair in getattr(catalogs, attr) if pair[0] in destinations)
        if "BL" in sections:
            candidate_streams.append(pair for pair, info in lookup.items()
                                    if pair[0] in destinations and engine.clean_text(info.get("list_type")).upper() == "BL")
    manual = defaultdict(list)
    for source in origins:
        for sku in (options.get("manual_skus_by_origin") or {}).get(source, ()):
            manual[sku].append(source)
    candidate_streams.append((destination, sku) for sku in manual for destination in destinations)
    for index, pair in enumerate(chain.from_iterable(candidate_streams)):
        candidates.add(pair)
        if index % 1024 == 0:
            headroom = _memory_headroom()
            time_limit = time.monotonic() >= deadline
            memory_limit = headroom is not None and headroom - len(result.allocation_rows) * 1024 < MIN_MEMORY_HEADROOM
            if time_limit or memory_limit:
                summary = apply_venom_engine(result, catalogs, config, precomputed_allocations={}, **options)
                summary.update(normal_tasks_before=result.tasks_used, normal_tasks_final=result.tasks_used,
                               normal_tasks_removed=0, normal_units_removed=0,
                               reconciliation_evaluations=0, reconciliation_candidates=len(candidates),
                               reconciliation_timed_out=time_limit, reconciliation_memory_limited=memory_limit,
                               reconciliation_pending=None, global_task_limit=config.max_tasks,
                               reconciliation_seconds=round(time.monotonic() - started, 4))
                result.warnings.append("Venom pendiente: la preparación del universo alcanzó la protección de recursos. La planeación normal se conserva intacta; no se evaluó todo el universo.")
                return summary

    # No copiar filas de asignación: sólo índices, contadores y referencias.
    tasks = defaultdict(list)
    normal_by_pair = Counter()
    consumed = Counter()
    consumed_owner = Counter()
    pair_tasks = defaultdict(set)
    task_quantity = Counter()
    for row in result.allocation_rows:
        key = engine.operational_task_key(row)
        tasks[key].append(row)
        source, destination, sku, _venom, owner = key
        quantity = int(row["QUANTITY"])
        task_quantity[key] += quantity
        normal_by_pair[(destination, sku)] += quantity
        consumed[(source, sku)] += quantity
        consumed_owner[(source, sku, owner)] += quantity
        pair_tasks[(destination, sku)].add(key)
    initial_tasks = len(tasks)
    active = set(tasks)
    if initial_tasks > config.max_tasks:
        raise RuntimeError("Venom: la planeación normal ya excedía el máximo antes del cierre.")

    owner_totals = Counter()
    owners_by_product = defaultdict(list)
    for (source, sku, owner), quantity in catalogs.owner_stock.items():
        owner_totals[(source, sku)] += quantity
        if quantity > 0:
            owners_by_product[(source, sku)].append(owner)
    stock_cache = {}

    def adjusted(source, sku):
        key = (source, sku)
        if key not in stock_cache:
            stock_cache[key] = engine.source_stock_components(catalogs, source, sku, owner_totals=owner_totals)["adjusted"]
        return stock_cache[key]

    # Se pierde SWA normal sólo al retirar la última entrega normal del par.
    # La entrega futura +4 no disfraza la pérdida de la entrega normal.
    def score(key):
        _source, destination, sku, _venom, _owner = key
        pair = (destination, sku)
        loss = (float(catalogs.swa_potential_gain.get(pair, 0) or 0)
                if len(pair_tasks[pair]) == 1 and catalogs.stock_base.get(pair, 0) <= 0 else 0.0)
        return (loss, -int(catalogs.store_priority.get(destination, 100)), task_quantity[key], key)

    global_heap = []
    resource_heaps = defaultdict(list)
    for key in active:
        item = score(key)
        heappush(global_heap, item)
        heappush(resource_heaps[(key[0], key[2])], item)

    def peek(heap):
        while heap:
            item = heap[0]
            key = item[-1]
            if key not in active:
                heappop(heap)
            elif item != score(key):
                heappop(heap)
                heappush(heap, score(key))
            else:
                return item
        return None

    priority = lambda pair: (engine.product_priority_profile(catalogs, *pair)["rank"],
                              catalogs.store_priority.get(pair[0], 100), pair[1], pair[0])
    queue = deque(sorted(candidates, key=priority))
    queued = set(queue)
    removed = set()
    removed_units = 0
    plan = defaultdict(dict)
    venom_tasks = 0
    venom_units = Counter()
    venom_volume = Counter()
    evaluations = 0
    eligible_cache = {}
    zones_cache = {}
    blocked = set()
    no_adu = set()
    healthy = set()
    no_capacity = set()
    no_stock = set()
    no_tasks = set()

    def remove(key):
        nonlocal removed_units
        source, destination, sku, _venom, owner = key
        quantity = task_quantity[key]
        active.remove(key)
        removed.add(key)
        removed_units += quantity
        pair_tasks[(destination, sku)].remove(key)
        normal_by_pair[(destination, sku)] -= quantity
        consumed[(source, sku)] -= quantity
        consumed_owner[(source, sku, owner)] -= quantity
        pair = (destination, sku)
        if pair in candidates and pair not in queued:
            queue.append(pair)
            queued.add(pair)

    def request(pair):
        destination, sku = pair
        adu = float(lookup.get(pair, {}).get("adu", 0) or 0)
        if adu <= 0:
            return 0
        if pair not in zones_cache:
            zones_cache[pair] = compute_ddmrp_zones(adu, lt, ltf=ltf, vf=vf,
                                                  minimum_green_units=minimum, order_cycle_days=cycle)
        on_order = normal_by_pair[pair] if consider else 0
        if options.get("consider_incoming", False):
            on_order += max(float(catalogs.incoming_stock.get(pair, 0)), 0)
        nfp = max(float(catalogs.stock_base.get(pair, 0)), 0) + on_order
        if options.get("subtract_lead_time_demand", True):
            nfp -= adu * lt
        zones = zones_cache[pair]
        if nfp >= zones[f"top_of_{trigger}"]:
            return 0
        needed = max(math.ceil(zones["top_of_green"] - nfp), 0)
        return math.ceil(needed / multiple) * multiple

    timed_out = False
    memory_limited = False
    work_ticks = 0
    estimated_bytes_per_pair = 8192 + 2048 * len(config.origin_warehouses)

    def resource_limit():
        nonlocal timed_out, memory_limited, work_ticks
        work_ticks += 1
        if time.monotonic() >= deadline:
            timed_out = True
            return True
        if work_ticks % 128 == 0:
            headroom = _memory_headroom()
            if headroom is not None and headroom - len(plan) * estimated_bytes_per_pair < MIN_MEMORY_HEADROOM:
                memory_limited = True
                return True
        return False

    active_pair = None
    while queue:
        active_pair = None
        if resource_limit():
            break
        pair = queue.popleft()
        active_pair = pair
        queued.remove(pair)
        evaluations += 1
        destination, sku = pair
        store = catalogs.stores.get(destination)
        if (not store or destination in excluded or store.get("city_norm", "") in blocked_cities
                or sku in catalogs.excluded_products or pair in catalogs.route_cost_blocks):
            blocked.add(pair)
            continue
        adu = float(lookup.get(pair, {}).get("adu", 0) or 0)
        if not math.isfinite(adu) or adu <= 0:
            no_adu.add(pair)
            continue
        if request(pair) == 0:
            healthy.add(pair)
        else:
            healthy.discard(pair)
        if pair not in eligible_cache:
            profile = engine.product_priority_profile(catalogs, destination, sku)
            eligible_cache[pair] = tuple(source for source in (manual.get(sku) or origins)
                if not engine.is_regional_block(catalogs, source, destination, sku, store.get("city_norm", ""), profile["is_golden"])
                and not engine.is_delivery_blocked(catalogs, source, destination, sku))
        eligible = eligible_cache[pair]
        m3 = catalogs.volume_m3.get(sku, config.default_m3_per_unit)
        while eligible:
            if resource_limit():
                break
            delta = request(pair) - venom_units[pair]
            if delta <= 0:
                no_stock.discard(pair)
                no_tasks.discard(pair)
                break
            if options.get("cap_to_store_capacity", False) and m3 > 0:
                cap = catalogs.store_capacity.get(destination, config.default_store_capacity_m3)
                delta = min(delta, max(math.floor((cap - venom_volume[destination]) / m3 + 1e-9), 0))
                if delta <= 0:
                    no_capacity.add(pair)
                    break
            pick = None
            for source in eligible:
                available = max(adjusted(source, sku) - consumed[(source, sku)], 0)
                if available <= 0:
                    continue
                owners = owners_by_product[(source, sku)] if source in engine.OWNER_SPLIT_SOURCES else [""]
                ordered_owners = sorted(owners, key=lambda owner: (
                    (source, owner) not in plan[pair],
                    -int(catalogs.owner_stock.get((source, sku, owner), 0)), owner))
                for owner in ordered_owners:
                    owner_available = (catalogs.owner_stock[(source, sku, owner)] - consumed_owner[(source, sku, owner)]
                                       if owner else available)
                    quantity = min(delta, available, owner_available)
                    if quantity > 0:
                        pick = (source, owner, int(quantity))
                        break
                if pick:
                    break
            if pick is None:
                # No es lo mismo stock inexistente que stock comprometido por
                # tareas normales: sólo estas últimas pueden liberar inventario.
                donors = [item for source in eligible
                          if adjusted(source, sku) > 0
                          for item in [peek(resource_heaps[(source, sku)])] if item is not None]
                if donors:
                    remove(min(donors)[-1])
                    continue
                no_stock.add(pair)
                break
            source, owner, quantity = pick
            is_new = (source, owner) not in plan[pair]
            if is_new and len(active) + venom_tasks >= config.max_tasks:
                donor = peek(global_heap)
                if donor is not None:
                    remove(donor[-1])
                    continue  # pudo cambiar tanto la necesidad como el stock.
                no_tasks.add(pair)
                break
            if is_new:
                venom_tasks += 1
            plan[pair][(source, owner)] = plan[pair].get((source, owner), 0) + quantity
            venom_units[pair] += quantity
            venom_volume[destination] += quantity * m3
            consumed[(source, sku)] += quantity
            consumed_owner[(source, sku, owner)] += quantity
        if timed_out or memory_limited:
            break

    # Una sola compactación y una sola reconciliación de BASE_TRANSFERS.
    removed_by_group = Counter()
    for key in removed:
        for row in tasks[key]:
            removed_by_group[(int(row["WAREHOUSE_DESTINATION"]), int(row["RETAIL_ID"]),
                              int(row["WAREHOUSE_SOURCE"]), allocation_attribution(row))] += int(row["QUANTITY"])
    result.allocation_rows[:] = [row for row in result.allocation_rows if engine.operational_task_key(row) in active]
    affected = {(key[1], key[2]) for key in removed}
    for row in result.base_rows:
        pair = (int(row["WAREHOUSE_DESTINATION"]), int(row["RETAIL_ID"]))
        if pair not in affected:
            continue
        group = base_attribution(row)
        cut = 0
        for source in config.origin_warehouses:
            key = (*pair, source, group)
            previous = int(row.get(f"ASIGNADO_{source}", 0) or 0)
            quantity = min(previous, removed_by_group[key])
            removed_by_group[key] -= quantity
            row[f"ASIGNADO_{source}"] = previous - quantity
            cut += quantity
        if cut:
            assigned = max(int(row.get("CANTIDAD_ASIGNADA", 0)) - cut, 0)
            row.update(CANTIDAD_ASIGNADA=assigned,
                       CANTIDAD_FALTANTE=max(int(row.get("CANTIDAD_OBJETIVO", 0)) - assigned, 0),
                       M3_ASIGNADO=assigned * float(row.get("M3_POR_UNIDAD", 0)),
                       RECONCILIATION_ENGINE=group[0], RECONCILIATION_COVERAGE=group[1],
                       TIPO_DE_CORTE=("OK PARCIAL - " if assigned else "") + "CORTE POR CAPACIDAD DE TAREAS · VENOM",
                       PASA_TAREAS=False)
            row["ORIGENES_USADOS"] = " | ".join(f"{src}:{row[f'ASIGNADO_{src}']}" for src in config.origin_warehouses if row.get(f"ASIGNADO_{src}", 0))
            row["DETALLE_MOTIVO"] = f"Retiradas {cut} unidades al conciliar tareas/stock con Venom; sólo se reporta la asignación final."
    if any(removed_by_group.values()):
        raise RuntimeError("Venom: el recorte de asignación no concilia con BASE_TRANSFERS.")
    result.tasks_used = len(active)
    final_plan = {pair: [(src, quantity, owner) for (src, owner), quantity in rows.items()]
                  for pair, rows in plan.items() if rows}
    summary = apply_venom_engine(result, catalogs, config, precomputed_allocations=final_plan, **options)

    # Conteos operativos y capacidad se recalculan una vez, sobre lo que quedó.
    _refresh_final_ledgers(result, catalogs, config, base_attribution, allocation_attribution)
    summary.update(tasks_added=venom_tasks, tasks_after=result.tasks_used,
                   normal_tasks_before=initial_tasks, normal_tasks_final=len(active),
                   normal_tasks_removed=len(removed), normal_units_removed=removed_units,
                   reconciliation_evaluations=evaluations, reconciliation_candidates=len(candidates),
                   reconciliation_timed_out=timed_out,
                   reconciliation_memory_limited=memory_limited,
                   reconciliation_pending=len(queue) + int((timed_out or memory_limited) and active_pair is not None and active_pair not in queued),
                   skipped_no_stock=len(no_stock), skipped_task_limit=len(no_tasks),
                   skipped_no_adu=len(no_adu), skipped_buffer_healthy=len(healthy),
                   skipped_no_capacity=len(no_capacity), skipped_capacity_cap=len(no_capacity),
                   global_task_limit=config.max_tasks,
                   reconciliation_seconds=round(time.monotonic() - started, 4))
    if timed_out:
        result.warnings.append("Venom: se alcanzó el límite de tiempo del ajuste incremental. Se conserva el plan válido; parte de los candidatos quedó pendiente, sin exceder tareas ni inventar envíos.")
    if memory_limited:
        result.warnings.append("Venom: conciliación detenida preventivamente por memoria disponible del contenedor. Se conserva el resultado válido y se reportan candidatos pendientes.")
    _validate_final(result, catalogs, config, owner_totals)
    return summary


def refresh_execution_summaries(result, catalogs, config, summaries, base_attribution, allocation_attribution):
    """Actualiza resúmenes ya calculados antes del recorte; nunca publica totales viejos."""
    units, volume, task_counts = Counter(), Counter(), Counter()
    stores, products, origin_skus = defaultdict(set), defaultdict(set), defaultdict(set)
    total_consumed = Counter()
    seen = set()
    for row in result.allocation_rows:
        group = allocation_attribution(row)
        source, destination, sku, _venom, _owner = key = engine.operational_task_key(row)
        quantity = int(row["QUANTITY"])
        units[group] += quantity
        volume[group] += quantity * catalogs.volume_m3.get(sku, config.default_m3_per_unit)
        stores[group].add(destination)
        products[group].add(sku)
        origin_skus[group].add((source, sku))
        total_consumed[(source, sku)] += quantity
        if key not in seen:
            task_counts[group] += 1
            seen.add(key)
    cases, full, partial = Counter(), Counter(), Counter()
    merma_value = 0.0
    merma_quantities = Counter()
    merma_targets = {}
    for row in result.base_rows:
        group = base_attribution(row)
        quantity = int(row.get("CANTIDAD_ASIGNADA", 0) or 0)
        if quantity > 0:
            cases[group] += 1
            complete = quantity >= int(row.get("CANTIDAD_OBJETIVO", 0) or 0)
            full[group] += int(complete)
            partial[group] += int(not complete)
        if group[0] == "Shalashaska":
            merma_value += float(row.get("VALOR_POR_MERMAR", 0)) * quantity / max(float(row.get("POR_MERMAR_ORIGEN", 0)), 1)
            for source in config.origin_warehouses:
                if row.get(f"ASIGNADO_{source}", 0):
                    key = (source, row["RETAIL_ID"])
                    merma_quantities[key] += int(row[f"ASIGNADO_{source}"])
                    merma_targets[key] = int(row.get("OBJETIVO_EVACUACION_ORIGEN", row.get("POR_MERMAR_ORIGEN", 0)))
    owner_totals = Counter()
    for (source, sku, _), quantity in catalogs.owner_stock.items():
        owner_totals[(source, sku)] += quantity
    for group, summary in summaries.items():
        summary["before_reconciliation"] = {key: summary[key] for key in
            ("tasks_added", "units_added", "units_evacuated", "m3_added", "cases_sent") if key in summary}
        summary.update(tasks_added=task_counts[group], units_added=units[group], m3_added=volume[group],
                       stores=len(stores[group]), products=len(products[group]))
        if "cases_sent" in summary:
            summary.update(cases_sent=cases[group], cases_full=full[group], cases_partial=partial[group])
        if "origin_skus_sent" in summary:
            summary["origin_skus_sent"] = len(origin_skus[group])
        if group[0] == "Liquid":
            summary["stock_exhausted_cases"] = sum(
                total_consumed[(source, sku)] >= engine.source_stock_components(
                    catalogs, source, sku, owner_totals=owner_totals)["adjusted"]
                for source, sku in origin_skus[group])
        if group[0] == "Shalashaska":
            summary.update(units_evacuated=units[group],
                           units_not_evacuated=max(summary.get("units_at_risk", 0) - units[group], 0),
                           value_protected=round(merma_value, 2))
            summary["origin_skus_fully_evacuated"] = sum(
                quantity >= merma_targets[key] for key, quantity in merma_quantities.items())


def _refresh_final_ledgers(result, catalogs, config, base_attribution, allocation_attribution):
    tasks_by_group = Counter()
    allocation_units = Counter()
    base_units = Counter()
    seen = set()
    volume = Counter()
    for row in result.allocation_rows:
        key = engine.operational_task_key(row)
        pair = (key[1], key[2])
        allocation_units[pair] += int(row["QUANTITY"])
        if key not in seen:
            tasks_by_group[(*pair, allocation_attribution(row))] += 1
            seen.add(key)
        if not key[3]:
            volume[key[1]] += int(row["QUANTITY"]) * catalogs.volume_m3.get(key[2], config.default_m3_per_unit)
    result.tasks_used = len(seen)
    accumulated = 0
    for row in result.base_rows:
        pair = (int(row["WAREHOUSE_DESTINATION"]), int(row["RETAIL_ID"]))
        key = (*pair, base_attribution(row))
        if int(row.get("CANTIDAD_ASIGNADA", 0) or 0) > 0:
            base_units[pair] += int(row["CANTIDAD_ASIGNADA"])
        count = tasks_by_group.pop(key, 0) if int(row.get("CANTIDAD_ASIGNADA", 0)) > 0 else 0
        row["TAREAS_ANTES"] = accumulated
        row["TAREAS_GENERADAS"] = count
        accumulated += count
        row["TAREAS_ACUMULADAS"] = accumulated
    if base_units != allocation_units:
        raise RuntimeError("Venom: BASE_TRANSFERS no coincide con las unidades finales por tienda-SKU.")
    for row in result.capacity_rows:
        value = volume[row["WAREHOUSE_DESTINATION"]]
        cap = float(row.get("CAPACIDAD_M3", 0))
        row.update(M3_CONTABILIZADO_CAPACIDAD=value, M3_TOTAL_ASIGNADO_INCLUYE_GOLDEN=value,
                   CAPACIDAD_CERRADA=value >= cap - 1e-9, CAPACIDAD_SUPERADA_POR_LINEA=value > cap + 1e-9)


def _validate_final(result, catalogs, config, owner_totals):
    if result.tasks_used > config.max_tasks:
        raise RuntimeError("Venom: el cierre excedió el máximo global de tareas.")
    stock = Counter()
    owners = Counter()
    for row in result.allocation_rows:
        source, sku = int(row["WAREHOUSE_SOURCE"]), int(row["RETAIL_ID"])
        stock[(source, sku)] += int(row["QUANTITY"])
        if row.get("OWNER_NAME"):
            owners[(source, sku, row["OWNER_NAME"])] += int(row["QUANTITY"])
    for (source, sku), quantity in stock.items():
        if quantity > engine.source_stock_components(catalogs, source, sku, owner_totals=owner_totals)["adjusted"]:
            raise RuntimeError(f"Venom: sobreasignación de stock en {source}/{sku}.")
    if any(quantity > catalogs.owner_stock.get(key, 0) for key, quantity in owners.items()):
        raise RuntimeError("Venom: sobreasignación de stock por owner.")
