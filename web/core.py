"""Datos del tablero para la interfaz web, usando los cálculos de Aplicacion_Jefatura/app.py.

No se copia ninguna fórmula: las funciones y constantes se cargan desde app.py (sin ejecutar
su interfaz Streamlit). Si se cambia un cálculo en app.py, la web lo toma al reiniciar.

Lo que sí se repite aquí es el "pegamento" que en app.py está mezclado con los widgets
(render_dashboard, _bim_quality, _render_exports, _render_ifc_viewer). Si cambias esas partes,
actualiza este archivo y ejecuta `python web/test_paridad.py`.
"""

from __future__ import annotations

import ast
import copy
import json
import math
import shutil
import subprocess
import sys
import threading
import types
from datetime import date, datetime
from functools import lru_cache, wraps
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.io as pio

ROOT = Path(__file__).resolve().parent.parent
APP_PATH = ROOT / "Aplicacion_Jefatura" / "app.py"


def _cached(func):
    """Reemplazo de st.cache_data: cachea por argumentos y entrega copias."""
    memo = lru_cache(maxsize=64)(func)

    @wraps(func)
    def wrapper(*args, **kwargs):
        return copy.deepcopy(memo(*args, **kwargs))

    return wrapper


def _load_app() -> types.ModuleType:
    """Ejecuta de app.py solo imports, funciones y constantes (nada que dibuje pantalla)."""
    tree = ast.parse(APP_PATH.read_text(encoding="utf-8"), filename=str(APP_PATH))
    body, cached = [], []
    for node in tree.body:
        if isinstance(node, (ast.Import, ast.ImportFrom)):
            body.append(node)
        elif isinstance(node, ast.FunctionDef):
            if any("cache_data" in ast.dump(d) for d in node.decorator_list):
                cached.append(node.name)
                node.decorator_list = []
            body.append(node)
        elif isinstance(node, (ast.Assign, ast.AnnAssign)):
            targets = node.targets if isinstance(node, ast.Assign) else [node.target]
            names = [t.id for t in targets if isinstance(t, ast.Name)]
            if names and all(name.isupper() or name in ("_DATOS_RENAME", "_PALETTE_REMAP") for name in names):
                body.append(node)

    module = types.ModuleType("tablero_app")
    module.__file__ = str(APP_PATH)
    sys.modules[module.__name__] = module
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    if str(APP_PATH.parent) not in sys.path:  # módulos locales de la app (p. ej. lp_view.py)
        sys.path.insert(0, str(APP_PATH.parent))
    exec(compile(ast.Module(body=body, type_ignores=[]), str(APP_PATH), "exec"), module.__dict__)
    for name in cached:
        setattr(module, name, _cached(getattr(module, name)))
    return module


app = _load_app()


# ── Serialización ───────────────────────────────────────────────────────────
def clean(value):
    """Convierte NaN, NaT, fechas y tipos de numpy a valores válidos en JSON."""
    if isinstance(value, dict):
        return {str(k): clean(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [clean(v) for v in value]
    if value is None or value is pd.NaT:
        return None
    if isinstance(value, (bool, np.bool_)):
        return bool(value)
    if isinstance(value, (int, np.integer)):
        return int(value)
    if isinstance(value, (float, np.floating)):
        return None if math.isnan(value) or math.isinf(value) else float(value)
    if isinstance(value, (pd.Timestamp, datetime, date)):
        return value.isoformat()
    return value


def records(df: pd.DataFrame) -> list[dict]:
    return clean(df.to_dict("records")) if df is not None and not df.empty else []


def figure(fig, height: int | None = None, themed: bool = True) -> dict | None:
    if fig is None:
        return None
    if themed:
        fig = app._theme_fig(fig, height=height)
    return json.loads(pio.to_json(fig))


# ── Carga de un frente (equivale a la primera parte de render_dashboard) ─────
def load_frente(frente: str) -> dict:
    config = app.FRENTES[frente]
    cutoff = date.today()
    forced_unit = config.get("forced_unit")
    ifc_directory = config.get("ifc_directory")
    ctx: dict = {
        "frente": frente, "cutoff": cutoff, "forced_unit": forced_unit, "ifc_directory": ifc_directory,
        "dashboard_key": config["dashboard_key"], "notes": [], "fatal": None, "ifc_models": [],
        "ifc_records": pd.DataFrame(),
    }
    excel_file = app._first_existing(config["excel_candidates"])
    ifc_files = (
        sorted(ifc_directory.glob("*.ifc"), key=lambda p: p.name.casefold())
        if ifc_directory and ifc_directory.is_dir() else []
    )
    if ifc_directory and not ifc_files:
        ctx["fatal"] = f"No se encontraron modelos IFC en {ifc_directory}."
        return ctx

    pyrevit_files = tuple(p for p in config["pyrevit_candidates"] if p.is_file() and p.stat().st_size > 0)
    loaded = app._load_local_data(
        str(excel_file) if excel_file else None,
        excel_file.stat().st_mtime if excel_file else 0.0,
        tuple(str(p) for p in pyrevit_files),
        tuple(p.stat().st_mtime for p in pyrevit_files),
        require_pyrevit=ifc_directory is None,
    )
    ctx["loaded"] = loaded

    all_records = []
    for ifc_file in ifc_files:
        try:
            model = app._load_ifc_data(str(ifc_file), ifc_file.stat().st_mtime, include_geometry=False)
        except Exception as exc:
            ctx["notes"].append(("warning", f"No fue posible leer el modelo IFC {ifc_file.name}: {exc}"))
            continue
        ctx["ifc_models"].append(ifc_file)
        for rec in model.get("records", []):
            rec.setdefault("archivo_ifc", ifc_file.name)
            all_records.append(rec)
    if all_records:
        ctx["ifc_records"] = pd.DataFrame(all_records, columns=[
            "ifc_id", "global_id", "assembly_code", "assembly_description", "nombre", "kg",
            "cantidad_total", "unidad", "ejecutado", "ei_zona", "ei_subcontratista", "ei_semana",
            "ei_planificacion_obra", "ei_fecha_ejecucion", "fecha", "archivo_ifc",
        ])

    ctx["notes"] += [("warning", error) for error in loaded["errores"]]
    datos = loaded["df_datos"]
    if datos is None or "ITEM" not in datos.columns:
        ctx["fatal"] = "El Excel asignado a este frente no contiene datos BIM con una columna ITEM."
        return ctx
    excel_codes = set(datos["ITEM"].dropna().astype(str).str.strip())
    ctx["excel_codes"] = excel_codes
    if not excel_codes and ifc_directory is None:
        ctx["fatal"] = "El Excel asignado a este frente no contiene códigos ITEM para vincular con BIM."
        return ctx

    raw = ctx["ifc_records"] if ifc_directory is not None else loaded["df_pyrevit"]
    if (raw is None or raw.empty) and ifc_directory is None:
        rutas = ", ".join(str(p.relative_to(app.ROOT_DIR)) for p in config["pyrevit_candidates"])
        ctx["fatal"] = (
            "No hay datos BIM para mostrar. La aplicación no tiene carga manual: verifica la exportación "
            f"automática en la carpeta data. Rutas revisadas: {rutas}"
        )
        return ctx
    if raw is None:
        raw = pd.DataFrame()
    if forced_unit == "ml" and "ml" in raw.columns:
        # Tuberías: la medida es el metro lineal (misma corrección que app.py).
        raw = raw.assign(unidad="ml", **{c: 0.0 for c in ("m2", "m3") if c in raw.columns})
    if "assembly_code" not in raw.columns and ifc_directory is None:
        ctx["fatal"] = "La exportación encontrada no contiene el campo de Código de montaje (assembly_code)."
        return ctx
    if "assembly_code" not in raw.columns:
        raw = raw.assign(assembly_code=pd.Series(dtype="object"))
    if excel_codes:
        raw = raw[raw["assembly_code"].astype(str).str.strip().isin(excel_codes)].copy()
    else:
        raw = raw.iloc[0:0].copy()
    if raw.empty and not ctx["ifc_models"] and ifc_directory is None:
        ctx["fatal"] = "La exportación BIM de este frente no tiene códigos presentes en su Excel."
        return ctx
    if raw.empty and ctx["ifc_models"]:
        ctx["notes"].append(("info", (
            "Los IFC seleccionados aún no contienen Códigos de montaje vinculados al Excel. "
            "El visor se puede usar; agrega los parámetros BIM para habilitar los filtros y avances."
        )))

    scope = raw.copy()
    as_of = app._filtered_as_of(scope, cutoff)
    ctx["scope"] = scope
    ctx["model_item_summary"] = app._build_item_summary(scope, unit_override=forced_unit)
    ctx["item_summary"] = app._build_item_summary(scope, progress_as_of=as_of, unit_override=forced_unit)
    unit_labels = {"m2": "m²", "m3": "m³", "ml": "ml", "unid": "unidades"}
    if forced_unit:
        unit_labels = {forced_unit: ("Kg" if forced_unit == "kg" else unit_labels[forced_unit])}
    ctx["unit_labels"] = unit_labels
    return ctx


# ── Vistas Gerencia y Planificación ─────────────────────────────────────────
def curve_controls(ctx: dict, frequency: str, activity_index: int | None, unit: str | None) -> dict:
    """Opciones de actividad y unidad, con los mismos valores por defecto que app.py."""
    loaded, labels = ctx["loaded"], ctx["unit_labels"]
    summary, model_summary = ctx["item_summary"], ctx["model_item_summary"]
    planned = loaded["avance_semanal"] if frequency == "W" else loaded["avance_diario"]
    if planned:
        choices = app._activity_choices(planned, loaded["df_datos"])
    else:
        choices = [
            {"item": r["ITEM"], "task": r["Nombre de tarea"], "activity": "", "code": r["ITEM"]}
            for _, r in summary.iterrows()
        ]
    chosen = None
    if activity_index is not None and 0 <= activity_index < len(choices):
        chosen = choices[activity_index]

    selected_unit, notes = None, []
    if chosen is None:
        available = list(labels)
        default = ctx["forced_unit"] or "m2"
        if not ctx["forced_unit"] and not model_summary.empty:
            totals = model_summary.groupby("Unidad")["Cantidad total"].sum()
            totals = totals[totals.index.isin(available)]
            if not totals.empty and totals.max() > 0:
                default = str(totals.idxmax())
        selected_unit = unit if unit in available else default
        total = (
            float(model_summary.loc[model_summary["Unidad"] == selected_unit, "Cantidad total"].sum())
            if not model_summary.empty else 0.0
        )
        if total <= 0:
            notes.append(("warning", (
                f"Los datos BIM del filtro actual no contienen cantidades mayores que cero "
                f"clasificadas como {labels[selected_unit]}; no se puede calcular esa curva. "
                "Cambia la unidad de la curva global."
            )))
    return {
        "planned": planned, "choices": choices, "chosen": chosen,
        "chosen_index": activity_index if chosen else None, "unit": selected_unit, "notes": notes,
    }


def curve_bundle(ctx: dict, frequency: str, controls: dict) -> dict:
    return app._curve_bundle(
        loaded=ctx["loaded"], scope=ctx["scope"], model_item_summary=ctx["model_item_summary"],
        item_summary=ctx["item_summary"], cutoff=ctx["cutoff"], frequency=frequency,
        planned_data=controls["planned"], activity_choices=controls["choices"],
        chosen_activity=controls["chosen"], selected_unit=controls["unit"], unit_labels=ctx["unit_labels"],
    )


def partida_rows(ctx: dict) -> pd.DataFrame:
    return app._build_partida_rows(ctx["item_summary"], ctx["loaded"], ctx["cutoff"])


def _tone(deviation) -> str:
    return app._status_of(deviation)


def _kpi_payload(bundle: dict) -> dict | None:
    """Mismas magnitudes y formato que _kpi_strip."""
    kpis, qty = bundle.get("kpis"), bundle.get("qty")
    if not kpis or not qty:
        return None
    fmt = app._fmt
    prog, real, dev = kpis.get("pct_prog"), kpis.get("pct_real"), kpis.get("desviacion")
    status = _tone(dev)
    return {
        "unit": qty["unit"],
        "status": status,
        "prog": fmt(prog),
        "real": fmt(real),
        "dev": fmt(dev, 1, signed=True),
        "prog_num": clean(prog),
        "real_num": clean(real),
        "prog_qty": fmt(qty["prog"], 2),
        "real_qty": fmt(qty["real"], 2),
        "dev_qty": "—" if dev is None else fmt(qty["dev"], 2, signed=True),
        "total": fmt(qty["total"], 0),
        "n": qty["n"],
    }


def _series(df: pd.DataFrame, column: str) -> list[float]:
    """Serie para los mini gráficos de las tarjetas (solo presentación)."""
    if df is None or df.empty or column not in df.columns:
        return []
    return [float(v) for v in pd.to_numeric(df[column], errors="coerce").dropna()]


def _rows_payload(rows: pd.DataFrame) -> list[dict]:
    if rows.empty:
        return []
    ordered = rows.sort_values(["desvio", "codigo"], na_position="last")
    output = []
    for _, r in ordered.iterrows():
        output.append(clean({
            **r.to_dict(),
            "inicio": r["inicio"].strftime("%d-%m-%Y") if pd.notna(r["inicio"]) else None,
            "fin": r["fin"].strftime("%d-%m-%Y") if pd.notna(r["fin"]) else None,
        }))
    return output


def planning_payload(ctx: dict, view: str, frequency: str, activity_index: int | None,
                     unit: str | None, bars: bool, labels: bool) -> dict:
    controls = curve_controls(ctx, frequency, activity_index, unit)
    try:
        bundle = curve_bundle(ctx, frequency, controls)
    except ValueError as exc:
        # app.py también falla aquí (p. ej. una actividad sin valores en el Excel).
        bundle = {"notes": [("warning", (
            "No se pudo calcular la curva de esta actividad: revisa que tenga valores en el Excel "
            f"programado. Detalle: {exc}"
        ))], "planned_curve": pd.DataFrame(), "real_curve": pd.DataFrame(), "has_planned": True}
    rows = partida_rows(ctx)
    compact = view == "Gerencia"
    frequency_label = "Semanal" if frequency == "W" else "Diaria"

    curve = None
    lb = bundle.get("lb")
    if lb is not None:
        fig = app.grafico_curva_lb_plotly(
            lb["base"], modo=lb["mode"], df_cantidades=bundle["quantity_comparison"],
            mostrar_barras=bars, etiquetas=labels,
        )
        curve = figure(fig, height=430 if compact else 520)
    elif not bundle.get("has_planned"):
        controls["notes"].append(("info", (
            "La curva programada aparecerá cuando exista el Excel con la hoja de avance. "
            "Se muestra la curva real BIM."
        )))
        suffix = f"{frequency_label.lower()} · al {ctx['cutoff']:%d-%m-%Y}"
        title = (
            f"Curva real BIM · {ctx['unit_labels'][controls['unit']]} · {suffix}"
            if controls["chosen"] is None and controls["unit"] else f"Curva real BIM · {suffix}"
        )
        curve = figure(app.grafico_curva_real_pyrevit_plotly(bundle["real_curve"], titulo=title))

    gantt = None
    if view == "Planificación" and not rows.empty:
        fig = app._gantt_figure(rows, ctx["cutoff"])
        gantt = figure(fig, themed=False)

    # Frase resumen: texto de _lead_html sin etiquetas.
    lead = app._lead_html(bundle, rows, ctx["frente"], controls["chosen"], ctx["model_item_summary"])

    return {
        "controls": {
            "choices": [
                {"index": i, "label": f"{c['item']} · {app._short_name(c['task'])}"}
                for i, c in enumerate(controls["choices"])
            ],
            "activity": controls["chosen_index"],
            "unit": controls["unit"],
            "units": [{"value": k, "label": v} for k, v in ctx["unit_labels"].items()],
        },
        "notes": controls["notes"] + bundle["notes"],
        "kpis": _kpi_payload(bundle),
        "spark": {
            "prog": _series(bundle["planned_curve"], "acumulado"),
            "real": _series(bundle["real_curve"], "pct_ejecutado_acum"),
        },
        "lead": lead,
        "rows": _rows_payload(rows),
        "curve": curve,
        "gantt": gantt,
        "exports": export_info(ctx) if view == "Planificación" else None,
    }


# ── Ficha de partida ────────────────────────────────────────────────────────
def ficha_payload(ctx: dict, code: str) -> dict:
    rows = partida_rows(ctx)
    match = rows[rows["codigo"] == code]
    if match.empty:
        raise KeyError(code)
    payload = app._ficha_payload(
        match.iloc[0], loaded=ctx["loaded"], scope=ctx["scope"], cutoff=ctx["cutoff"],
        unit_labels=ctx["unit_labels"],
    )
    fig = payload.get("fig")
    return {
        "row": _rows_payload(match)[0],
        "unit": payload["unit_label"],
        "fig": json.loads(pio.to_json(fig)) if fig is not None else None,
        "breakdown": records(payload.get("breakdown")),
    }


# ── Exportaciones (misma preparación que _render_exports) ───────────────────
EXPORT_START = "2026-08-24"


def _export_reports(ctx: dict) -> tuple[dict, dict, dict]:
    loaded = ctx["loaded"]
    datos = loaded["df_datos"]
    choices = app._activity_choices(loaded["avance_diario"], datos)
    codes = {c["activity"]: c["code"] for c in choices}
    schedules = {n: d.copy() for n, d in loaded["avance_diario"]["actividades"].items()}
    for choice in choices:
        code = choice["code"]
        details = schedules.setdefault(choice["activity"], {"item": code})
        if not code or datos is None:
            continue
        found = datos.loc[datos["ITEM"].astype(str).str.strip() == code]
        if found.empty:
            continue
        row = found.iloc[0]
        if pd.isna(details.get("inicio")):
            details["inicio"] = row.get("Comienzo")
        if pd.isna(details.get("dias")):
            details["dias"] = row.get("N° días hábiles (calc.)")

    start, end = pd.Timestamp(EXPORT_START), pd.Timestamp(date.today())
    forced = ctx["forced_unit"]
    daily = app.generar_reporte_diario_partidas(ctx["scope"], schedules, codes, start, end)
    overall = app._build_global_daily_reports(
        ctx["scope"], ctx["model_item_summary"], schedules, codes, start, end,
        unit_labels=({forced: ctx["unit_labels"][forced]} if forced else None),
    )
    return daily, overall, codes


def export_info(ctx: dict) -> dict:
    if not ctx["loaded"]["avance_diario"]:
        return {"message": "La exportación requiere la hoja Avance Diario del Excel programado."}
    try:
        daily, overall, _ = _export_reports(ctx)
    except Exception as exc:
        return {"message": f"No fue posible generar el Excel de avance diario: {exc}"}
    return {"partidas": len(daily), "global": len(overall), "units": list(ctx["unit_labels"].values())}


def export_file(ctx: dict, kind: str) -> tuple[bytes, str]:
    daily, overall, codes = _export_reports(ctx)
    today = f"{date.today():%Y-%m-%d}"
    if kind == "partidas" and daily:
        return app._build_excel_export(daily, codes), f"avance_diario_partidas_{EXPORT_START}_al_{today}.xlsx"
    if kind == "global" and overall:
        return app._build_global_excel_export(overall), f"avance_global_todas_las_partidas_{EXPORT_START}_al_{today}.xlsx"
    raise KeyError(kind)


# ── Vista BIM (mismos conteos que _bim_quality) ─────────────────────────────
def bim_payload(ctx: dict, item_codes: list[str]) -> dict:
    loaded, scope, summary = ctx["loaded"], ctx["scope"], ctx["item_summary"]
    planned = loaded["avance_diario"] or loaded["avance_semanal"]
    choices = app._activity_choices(planned, loaded["df_datos"]) if planned else []
    schedule_codes = app._schedule_leaf_codes(choices, loaded["df_datos"])

    out: dict = {"quality": None, "items": [], "item_codes": [], "item_fig": None, "viewer": viewer_options(ctx)}
    if not summary.empty:
        visible = summary[summary["ITEM"].isin(item_codes)] if item_codes else summary
        out["item_codes"] = summary["ITEM"].tolist()
        out["items"] = records(visible)
        out["item_fig"] = figure(app.grafico_avance_por_item_plotly(visible, titulo="Avance por código de montaje"))
    if scope is None or scope.empty:
        return out

    total = len(scope)
    done = scope["ejecutado"].fillna(False).astype(bool) if "ejecutado" in scope.columns else pd.Series(False, index=scope.index)
    executed = int(done.sum())

    def _text(column):
        if column not in scope.columns:
            return pd.Series([""] * total)
        return scope[column].fillna("").astype(str).str.strip()

    no_contractor = int(_text("ei_subcontratista").isin(["", "Sin Asignar"]).sum())
    no_zone = int(_text("ei_zona").isin(["", "General"]).sum())
    linked = set(summary["ITEM"].astype(str)) if not summary.empty else set()
    unlinked = sorted(schedule_codes - linked)
    work = scope.assign(_ej=done)

    by_model = []
    model_col = next((c for c in ("modelo_origen", "archivo_ifc") if c in scope.columns), None)
    if model_col:
        table = work.groupby(model_col).agg(Elementos=("_ej", "size"), Ejecutados=("_ej", "sum")).reset_index()
        table["Avance"] = (table["Ejecutados"] / table["Elementos"] * 100).round(1)
        by_model = records(table.rename(columns={model_col: "Modelo"}).sort_values("Elementos", ascending=False))

    by_zone = []
    if {"ei_zona", "ei_subcontratista"} <= set(scope.columns):
        table = work.groupby(["ei_zona", "ei_subcontratista"], dropna=False).agg(
            Elementos=("_ej", "size"), Ejecutados=("_ej", "sum")).reset_index()
        table["Avance"] = (table["Ejecutados"] / table["Elementos"] * 100).round(1)
        by_zone = records(table.rename(columns={"ei_zona": "Zona", "ei_subcontratista": "Subcontratista"}))

    missing = []
    datos = loaded.get("df_datos")
    for code in unlinked:
        name, start, end = "", pd.NaT, pd.NaT
        if datos is not None and not datos.empty:
            found = datos[datos["ITEM"].astype(str).str.strip() == code]
            if not found.empty:
                name = str(found.iloc[0].get("Nombre de tarea", "")).strip()
                start = pd.to_datetime(found.iloc[0].get("Comienzo"), errors="coerce")
                end = pd.to_datetime(found.iloc[0].get("Fin"), errors="coerce")
        missing.append({
            "codigo": code, "partida": app._short_name(name),
            "inicio": start.strftime("%d-%m-%Y") if pd.notna(start) else "—",
            "fin": end.strftime("%d-%m-%Y") if pd.notna(end) else "—",
        })

    problems = []
    if no_contractor:
        problems.append(f"{app._fmt(no_contractor, 0)} elementos sin subcontratista")
    if no_zone:
        problems.append(f"{app._fmt(no_zone, 0)} sin frente")
    if unlinked:
        problems.append(f"{len(unlinked)} partidas del cronograma sin elementos")

    fmt = app._fmt
    out["quality"] = {
        "total": fmt(total, 0),
        "pct": fmt(executed / total * 100 if total else 0),
        "executed": fmt(executed, 0),
        "executed_num": executed,
        "total_num": total,
        "pending": fmt(total - executed, 0),
        "linked": len(linked & schedule_codes) if schedule_codes else len(linked),
        "schedule": len(schedule_codes),
        "no_contractor": fmt(no_contractor, 0),
        "no_contractor_pct": fmt(no_contractor / total * 100 if total else 0),
        "no_zone": fmt(no_zone, 0),
        "problems": problems,
        "by_model": by_model,
        "by_zone": by_zone,
        "unlinked": missing,
    }
    return out


# ── Visor IFC (mismos filtros que _render_ifc_viewer) ───────────────────────
def _viewer_scope(ctx: dict, models: list[str], codes: list[str]) -> tuple[pd.DataFrame, list[str]]:
    scope = ctx["ifc_records"].copy()
    excel_codes = ctx.get("excel_codes") or set()
    if excel_codes and not scope.empty:
        linked = scope[scope["assembly_code"].astype(str).str.strip().isin(excel_codes)]
        if not linked.empty:
            scope = linked
    if models and not scope.empty:
        scope = scope[scope["archivo_ifc"].isin(models)]
    available = sorted(
        c for c in scope["assembly_code"].dropna().astype(str).str.strip().unique() if c
    ) if not scope.empty else []
    if codes:
        scope = scope[scope["assembly_code"].astype(str).str.strip().isin(codes)]
    return scope, available


def viewer_options(ctx: dict, models: list[str] | None = None, codes: list[str] | None = None) -> dict | None:
    if not ctx["ifc_models"] or ctx["ifc_records"].empty:
        return None
    scope, available = _viewer_scope(ctx, models or [], codes or [])
    return {
        "models": [p.name for p in ctx["ifc_models"]],
        "codes": available,
        "visible": app._fmt(len(scope), 0),
        "executed": app._fmt(int(scope['ejecutado'].fillna(False).astype(bool).sum()), 0),
        "weight": f"{app._fmt(pd.to_numeric(scope['kg'], errors='coerce').fillna(0).sum(), 2)} Kg",
        "missing_weights": int(scope["kg"].isna().sum()),
    }


def viewer_state(ctx: dict, models: list[str], codes: list[str]) -> dict:
    """Qué elementos dibujar, cuáles están ejecutados (según app.py) y su texto de detalle."""
    scope, _ = _viewer_scope(ctx, models, codes)
    texts: dict[str, int] = {}
    output = []
    total_elements_scanned = 0
    total_elements_with_info = 0
    for path in ctx["ifc_models"]:
        if models and path.name not in models:
            continue
        executed, pending, info = [], [], {}
        part = scope[scope["archivo_ifc"] == path.name] if not scope.empty else scope
        for record in part.to_dict("records"):
            ifc_id = int(record["ifc_id"])
            done = bool(record["ejecutado"])
            (executed if done else pending).append(ifc_id)
            weight = 0.0 if pd.isna(record["kg"]) else record["kg"]
            text = "\n".join((
                f"{record['assembly_code'] or 'Sin código'} · {record['assembly_description'] or record['nombre']}",
                f"Peso: {app._fmt(weight, 2)} Kg",
                f"Estado: {'Ejecutado' if done else 'Pendiente'}",
            ))
            info[ifc_id] = texts.setdefault(text, len(texts))
            total_elements_scanned += 1
        total_elements_with_info += len(info)
        if info:
            output.append({"name": path.name, "executed": executed, "pending": pending, "info": info})
    # Aviso si hay elementos sin información de geometría (pueden no renderizarse)
    missing_geometry = None
    if total_elements_scanned > 0 and total_elements_with_info < total_elements_scanned:
        missing_geometry = total_elements_scanned - total_elements_with_info
    result = {"models": output, "texts": list(texts)}
    if missing_geometry:
        result["missing_geometry_warning"] = f"{missing_geometry} elementos IFC no tienen información completa y pueden no renderizarse."
    return result


_convert_lock = threading.Lock()
CACHE = Path(__file__).resolve().parent / "cache"
CONVERTER = Path(__file__).resolve().parent / "frontend" / "scripts" / "convert.mjs"


def fragment_file(source: Path) -> Path:
    """IFC convertido a Fragments (That Open). Se reconvierte solo si el IFC cambia."""
    target = CACHE / f"{source.stem}.frag"
    with _convert_lock:
        if target.is_file() and target.stat().st_mtime >= source.stat().st_mtime:
            return target
        node = shutil.which("node")
        if node is None:
            raise RuntimeError("No se encontró Node.js, necesario para convertir los modelos IFC.")
        CACHE.mkdir(exist_ok=True)
        result = subprocess.run(
            [node, str(CONVERTER), str(source), str(target)], capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=900,
        )
        if result.returncode != 0 or not target.is_file():
            raise RuntimeError(f"No se pudo convertir {source.name}: {result.stderr[-500:]}")
    return target
