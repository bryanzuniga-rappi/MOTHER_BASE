"""Trazabilidad de merma (CSV en el ZIP) y tablas 'lo que se manda' por origen."""

import csv
import io
import zipfile
from datetime import date

from tests.test_shalashaska_variables import (
    CDMX4, NATURAL_PLAN, PLAN4, RISK, run_planning, shala_units,
)


def _trace(run):
    with zipfile.ZipFile(run["zip"]) as archive:
        names = [n for n in archive.namelist() if n.startswith("Trazabilidad_Merma_")]
        assert len(names) == 1
        text = archive.read(names[0]).decode("utf-8-sig")
    return list(csv.DictReader(io.StringIO(text)))


def test_trace_file_is_in_the_zip_and_matches_what_was_sent():
    run = run_planning(PLAN4, stores=CDMX4, shalashaska_max_store_share=0.25)
    rows = _trace(run)
    sent_by_store = {int(r["WAREHOUSE_DESTINATION"]): int(r["UNIDADES_ENVIADAS_DESTINO"])
                     for r in rows if r["WAREHOUSE_DESTINATION"]}
    assert sent_by_store == shala_units(run)
    first = rows[0]
    assert first["WAREHOUSE_SOURCE"] == "444" and first["RETAIL_ID"] == "10"
    assert int(first["UNIDADES_EN_RIESGO"]) == 100
    assert first["ESTATUS"] == "ENVIADO_COMPLETO" and first["MOTIVO_NO_ENVIO"] == ""


def test_trace_explains_the_units_left_behind_by_the_task_cut():
    run = run_planning(PLAN4, stores=CDMX4, max_tasks=5, shalashaska_max_store_share=None,
                       shalashaska_task_limited_max_doh=21.0)
    rows = _trace(run)
    assert {r["ESTATUS"] for r in rows} == {"ENVIADO_PARCIAL"}
    row = rows[0]
    assert int(row["UNIDADES_NO_ENVIADAS"]) > 0
    assert row["MOTIVO_NO_ENVIO"] == "LIMITE_DE_TAREAS_Y_TOPES"
    assert row["LIMITADO_POR_TAREAS"] == "True" and row["TOPE_DOH_POR_TAREAS"] == "True"
    assert sum(int(r["UNIDADES_ENVIADAS_DESTINO"]) for r in rows) == int(row["UNIDADES_ENVIADAS_TOTAL"])


def test_trace_lists_risk_that_could_not_be_sent():
    # Origen distinto al seleccionado: queda registrado con su motivo.
    risk = RISK + [(811, 10, 40, 100.0, date(2026, 9, 1), date(2026, 10, 12))]
    rows = _trace(run_planning(NATURAL_PLAN, risk=risk))
    other = [r for r in rows if r["WAREHOUSE_SOURCE"] == "811"]
    assert other and other[0]["ESTATUS"] == "NO_ENVIADO"
    assert other[0]["MOTIVO_NO_ENVIO"] == "ORIGEN_NO_SELECCIONADO"


def test_no_trace_file_when_shalashaska_is_off():
    run = run_planning(NATURAL_PLAN, include_shalashaska_engine=False)
    with zipfile.ZipFile(run["zip"]) as archive:
        assert not [n for n in archive.namelist() if n.startswith("Trazabilidad_Merma_")]


def test_sent_tables_have_consolidated_and_per_origin_with_the_same_totals():
    run = run_planning(PLAN4, stores=CDMX4)
    analytics = run["analytics"]
    consolidated = analytics["sent_consolidated_rows"]
    totals = analytics["sent_consolidated_totals"]
    assert set(consolidated[0]) == {
        "CIUDAD", "WAREHOUSE_ID", "TIENDA", "PRODUCTOS_DISTINTOS", "TAREAS", "UNIDADES", "M3",
    }
    assert totals["UNIDADES"] == sum(r["UNIDADES"] for r in consolidated)
    assert consolidated == sorted(consolidated, key=lambda r: (-r["UNIDADES"], r["WAREHOUSE_ID"]))
    per_origin = {d["warehouse_source"]: d for d in analytics["source_details"]}
    assert totals["UNIDADES"] == sum(
        sum(r["UNIDADES"] for r in d["store_rows"]) for d in per_origin.values()
    )
    assert 444 in per_origin
