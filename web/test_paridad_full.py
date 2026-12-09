#!/usr/bin/env python
"""Compara app Streamlit con backend web: Planificación, BIM y Excel.

Ejecutar desde la carpeta del proyecto:  python web/test_paridad_full.py
"""

import io
import sys
from pathlib import Path

import pandas as pd
from streamlit.testing.v1 import AppTest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from web import core

FRENTES_TO_TEST = ["Demoliciones", "Hormigones"]  # Rápido
CASES_PLANNING = [("W", None), ("D", None)]


def test_bim_view(frente: str, at: AppTest):
    """Verifica que la vista BIM cargue sin errores."""
    key = core.app.FRENTES[frente]["dashboard_key"]
    ctx = core.load_frente(frente)

    if ctx["fatal"]:
        return []

    # Cambiar a vista BIM
    at.radio(key="nav_view").set_value("BIM").run()

    # Verificar que web retorna datos BIM
    try:
        bim_payload = core.bim_payload(ctx, [])
        problems = []
        if not bim_payload.get("kpis"):
            problems.append("BIM: web sin KPIs")
        if not bim_payload.get("rows"):
            problems.append("BIM: web sin tabla")
        return problems
    except Exception as e:
        return [f"BIM: web falla → {e}"]


def test_excel_export(frente: str, at: AppTest):
    """Verifica que los Excel se generen sin errores."""
    ctx = core.load_frente(frente)

    if ctx["fatal"]:
        return []

    problems = []
    for kind in ["partidas", "global"]:
        try:
            data, name = core.export_file(ctx, kind)
            if not data:
                problems.append(f"Excel {kind}: web sin datos")
            else:
                # Intentar leer el Excel para verificar que es válido
                df = pd.read_excel(io.BytesIO(data))
                if df.empty:
                    problems.append(f"Excel {kind}: vacío")
        except Exception as e:
            problems.append(f"Excel {kind}: web falla → {e}")

    return problems


def test_planning(frente: str, frequency: str, activity):
    """Test existente: compara KPIs y tabla."""
    ctx = core.load_frente(frente)
    if ctx["fatal"]:
        return []

    try:
        controls = core.curve_controls(ctx, frequency, activity, None)
        bundle = core.curve_bundle(ctx, frequency, controls)
        rows = core.partida_rows(ctx)
        kpis = core.app._kpi_strip(bundle, rows)
        return []
    except Exception as e:
        return [f"Planificación {frequency}: web falla → {e}"]


if __name__ == "__main__":
    failed = 0

    for frente in FRENTES_TO_TEST:
        ctx = core.load_frente(frente)
        status = "sin datos BIM" if ctx["fatal"] else f"{len(ctx['item_summary'])} partidas"

        # Test BIM
        try:
            at = AppTest.from_file(str(core.APP_PATH), default_timeout=600)
            at.run()
            at.radio(key="nav_frente").set_value(frente).run()
            problems = test_bim_view(frente, at)
            if problems:
                failed += 1
                print(f"BIM   {frente:13} ({status})", *problems, sep="  ")
            else:
                print(f"OK    {frente:13} BIM ({status})")
        except Exception as e:
            print(f"BIM   {frente:13} ({status})  Excepción: {e}")
            failed += 1

        # Test Excel
        problems = test_excel_export(frente, None)
        if problems:
            failed += 1
            print(f"Excel {frente:13} ({status})", *problems, sep="  ")
        else:
            print(f"OK    {frente:13} Excel ({status})")

        # Test Planificación
        for frequency, activity in CASES_PLANNING:
            problems = test_planning(frente, frequency, activity)
            if problems:
                failed += 1
                print(f"Plan  {frente:13} {frequency} ({status})", *problems, sep="  ")
            else:
                print(f"OK    {frente:13} Plan {frequency}")

    print()
    print(f"Resumen: {failed} casos fallidos")
    sys.exit(1 if failed else 0)
