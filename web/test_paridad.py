"""Compara la app Streamlit con el backend web: tarjetas KPI y tabla de partidas.

Ejecutar desde la carpeta del proyecto:  python web/test_paridad.py
"""

import re
import sys
from pathlib import Path

import pandas as pd
from streamlit.testing.v1 import AppTest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from web import core  # noqa: E402

CASES = [("W", None), ("D", None), ("W", 0), ("D", 3)]


def streamlit_output(at):
    html_blocks = [element.proto.body for element in at.get("html")]
    kpis = next((b for b in html_blocks if b.startswith('<div class="kpis">')), "")
    tables = [d.value for d in at.dataframe]
    return kpis, (tables[0] if tables else None)


def web_output(ctx, frequency, activity):
    controls = core.curve_controls(ctx, frequency, activity, None)
    bundle = core.curve_bundle(ctx, frequency, controls)
    rows = core.partida_rows(ctx)
    kpis = re.sub(r"\n\s*", "", core.app._kpi_strip(bundle, rows))
    payload = core.planning_payload(ctx, "Planificación", frequency, activity, None, True, True)
    return kpis, payload, controls


def check(frente, frequency, activity):
    at = AppTest.from_file(str(core.APP_PATH), default_timeout=600)
    at.run()
    at.radio(key="nav_frente").set_value(frente).run()
    key = core.app.FRENTES[frente]["dashboard_key"]
    ctx = core.load_frente(frente)
    if ctx["fatal"]:
        shown = [e.value for e in at.error] + [i.value for i in at.info]
        return [] if shown else [f"web informa '{ctx['fatal']}' y Streamlit no muestra error"]

    if frequency == "D":
        at.radio(key=f"{key}_frequency").set_value("Diaria").run()
    controls = core.curve_controls(ctx, frequency, activity, None)
    if activity is not None and controls["chosen"] is not None:
        at.selectbox(key=f"{key}_activity_{frequency}").select_index(activity + 1).run()
    try:
        kpis_web, payload, controls = web_output(ctx, frequency, activity)
    except ValueError as exc:
        # Error propio del cálculo: la paridad exige que Streamlit falle igual.
        same = any(str(exc) in e.value for e in at.exception)
        return [] if same else [f"la web falla ({exc}) y Streamlit no"]

    problems = [f"excepción Streamlit: {e.value}" for e in at.exception]
    kpis_st, table = streamlit_output(at)
    if kpis_st != kpis_web:
        problems.append("las tarjetas KPI difieren")
    rows = payload["rows"]
    if table is None:
        if rows:
            problems.append("la web tiene filas y Streamlit no")
    else:
        pairs = [("Código", "codigo"), ("Programado (%)", "pct_prog"), ("Real (%)", "pct_real"),
                 ("Desvío (%)", "desvio"), ("Ejecutado", "ejecutada"), ("Total", "total")]
        if len(table) != len(rows):
            problems.append(f"filas: Streamlit {len(table)}, web {len(rows)}")
        else:
            for column, field in pairs:
                for i, (a, row) in enumerate(zip(table[column], rows)):
                    b = row[field]
                    same = (pd.isna(a) and b is None) or a == b
                    if not same:
                        problems.append(f"{column} fila {i}: {a} != {b}")
                        break
    return problems


if __name__ == "__main__":
    failed = 0
    for frente in core.app.FRENTES:
        for frequency, activity in CASES:
            problems = check(frente, frequency, activity)
            failed += bool(problems)
            ctx = core.load_frente(frente)
            detail = "sin datos BIM" if ctx["fatal"] else f"{len(ctx['item_summary'])} partidas"
            print(f"{'FALLA' if problems else 'OK   '} {frente:13} {frequency} actividad={activity} ({detail})", *problems, sep="  ", flush=True)
    print("Casos con diferencias:", failed)
    sys.exit(1 if failed else 0)
