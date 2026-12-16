"""API del tablero y servidor de la interfaz compilada.

Ejecutar desde la carpeta del proyecto:  python -m uvicorn web.api:server --port 8000
"""

from __future__ import annotations

from datetime import date
from pathlib import Path

from fastapi import FastAPI, HTTPException, Query
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles

from web import core

server = FastAPI(title="Seguimiento BIM · El Trébol")
server.add_middleware(GZipMiddleware, minimum_size=2000, compresslevel=1)


def _ctx(frente: str) -> dict:
    if frente not in core.app.FRENTES:
        raise HTTPException(404, "Frente desconocido")
    return core.load_frente(frente)


def _ready(frente: str) -> dict:
    ctx = _ctx(frente)
    if ctx["fatal"]:
        raise HTTPException(409, ctx["fatal"])
    return ctx


@server.get("/api/meta")
def meta():
    return {
        "frentes": list(core.app.FRENTES),
        "views": core.app.VIEWS,
        "estados": [{"key": k, "name": n, "plural": p} for k, n, p in core.app.ESTADOS],
        "tip_estados": core.app.TIP_ESTADOS,
        "cutoff": f"{date.today():%d-%m-%Y}",
    }


@server.get("/api/dashboard")
def dashboard(
    frente: str,
    view: str = "Planificación",
    frequency: str = Query("W", pattern="^[WD]$"),
    activity: int | None = None,
    unit: str | None = None,
    bars: bool = True,
    labels: bool = True,
    codes: list[str] = Query(default=[]),
):
    ctx = _ctx(frente)
    base = {"frente": frente, "view": view, "fatal": ctx["fatal"], "notes": ctx["notes"]}
    if ctx["fatal"]:
        return base
    if view == "BIM":
        return {**base, **core.bim_payload(ctx, codes)}
    data = core.planning_payload(ctx, view, frequency, activity, unit, bars, labels)
    data["notes"] = ctx["notes"] + data["notes"]
    return {**base, **data}


@server.get("/api/ficha")
def ficha(frente: str, code: str):
    try:
        return core.ficha_payload(_ready(frente), code)
    except KeyError:
        raise HTTPException(404, "Partida no encontrada")


@server.get("/api/export")
def export(frente: str, kind: str = Query(pattern="^(partidas|global)$")):
    try:
        data, name = core.export_file(_ready(frente), kind)
    except KeyError:
        raise HTTPException(404, "No hay datos para exportar")
    return Response(
        data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{name}"'},
    )


@server.get("/api/ifc")
def ifc(frente: str, models: list[str] = Query(default=[]), codes: list[str] = Query(default=[])):
    return core.viewer_options(_ready(frente), models, codes)


@server.get("/api/ifc/state")
def ifc_state(frente: str, models: list[str] = Query(default=[]), codes: list[str] = Query(default=[])):
    return core.viewer_state(_ready(frente), models, codes)


@server.get("/api/ifc/fragment")
def ifc_fragment(frente: str, name: str):
    # Solo se aceptan nombres de modelos ya listados en el frente.
    source = next((p for p in _ready(frente)["ifc_models"] if p.name == name), None)
    if source is None:
        raise HTTPException(404, "Modelo no encontrado")
    try:
        return FileResponse(core.fragment_file(source), media_type="application/octet-stream")
    except RuntimeError as exc:
        raise HTTPException(500, str(exc))


# ── Last Planner (plan semanal GT-005.4) ───────────────────────────────────
from web import last_planner  # noqa: E402

_LP_EDITABLE = {"unidad", "responsable", "subcontrato", "cantidad_lp", "cantidad_realizada", "inicio_idx", "fin_idx", "causa"}


@server.get("/api/lp")
def lp_semana():
    try:
        return last_planner.obtener_semana()
    except (FileNotFoundError, ValueError) as exc:
        raise HTTPException(409, str(exc))


@server.put("/api/lp/actividad/{act_id}")
def lp_actualizar(act_id: str, cambios: dict):
    semana = last_planner.obtener_semana()["semana"]
    limpio = {k: v for k, v in cambios.items() if k in _LP_EDITABLE}
    last_planner.actualizar_actividad(semana, act_id, limpio)
    return {"ok": True}


@server.post("/api/lp/actividad")
def lp_agregar(datos: dict):
    if not datos.get("frente") or not datos.get("actividad"):
        raise HTTPException(422, "Falta el frente o el nombre de la actividad")
    semana = last_planner.obtener_semana()["semana"]
    return last_planner.agregar_actividad(semana, {
        k: datos.get(k) for k in ("frente", "grupo", "actividad", "unidad", "responsable", "subcontrato", "cantidad_lp")
    })


@server.post("/api/lp/causa")
def lp_causa(datos: dict):
    semana = last_planner.obtener_semana()["semana"]
    last_planner.agregar_causa(semana, str(datos.get("nombre", "")).strip())
    return {"ok": True}


_dist = Path(__file__).resolve().parent / "frontend" / "dist"
if _dist.is_dir():
    server.mount("/", StaticFiles(directory=_dist, html=True), name="frontend")
