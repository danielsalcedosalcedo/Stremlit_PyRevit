"""Last Planner dentro de Streamlit, con el mismo diseño que la versión React (web/frontend).

Usa las mismas funciones que la versión web (web/last_planner.py), así que las ediciones
se guardan en la misma base (Supabase si SUPABASE_URL y SUPABASE_SERVICE_KEY están definidas,
o el JSON local si no lo están).
"""
from __future__ import annotations

import math
import os
from html import escape

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

try:  # En Streamlit Community Cloud las claves llegan por st.secrets, no por variables de entorno.
    for _clave in ("SUPABASE_URL", "SUPABASE_SERVICE_KEY"):
        if not os.environ.get(_clave) and _clave in st.secrets:
            os.environ[_clave] = str(st.secrets[_clave])
except Exception:  # noqa: BLE001 - sin secretos, se usa el JSON local
    pass

from web import last_planner as lp  # noqa: E402 - app.py agrega la raíz del repositorio a sys.path

NOMBRES_DIA = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
ETIQUETA_ESTADO = {"ok": "OK", "alerta": "Alerta", "critico": "Crítico", "sin_meta": "Sin meta"}
# (fondo, texto, borde) igual que TONO en LastPlanner.jsx
TONO = {
    "ok": ("#d1fae5", "#065f46", "#6ee7b7"),
    "alerta": ("#fef3c7", "#92400e", "#fcd34d"),
    "critico": ("#ffe4e6", "#9f1239", "#fda4af"),
    "sin_meta": ("#f1f5f9", "#475569", "#cbd5e1"),
}
COLOR_ESTADO = {"ok": "#2E7D32", "alerta": "#F9A825", "critico": "#C62828", "sin_meta": "#9E9E9E"}
CAUSA_SIN_REGISTRO = "Sin causa registrada"
PALETA_CAUSAS = ["#1F3A5F", "#F28E2B", "#9AA0A6", "#8CB8E0", "#5B9BD5", "#C9D6E8"]
_ANCHO: dict = {"use_container_width": True}  # se reemplaza con _STRETCH de app.py en render_last_planner
MENSAJE_KEY = "lp_mensaje"
VERSION_KEY = "lp_version"

# Tokens y clases tomados de web/frontend/src/index.css y LastPlanner.jsx.
LP_CSS = """<style>
@import url('https://fonts.googleapis.com/css2?family=Nunito+Sans:wght@400;600;700;800&display=swap');
.lp-head{background:linear-gradient(90deg,#0a2a62,#0b6bb5);color:#fff;border-radius:12px;padding:14px 18px;
  display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:14px;
  font-family:"Nunito Sans","Segoe UI",system-ui,sans-serif}
.lp-head h2{margin:0;font-size:20px;font-weight:800;color:#fff}
.lp-head p{margin:2px 0 0 0;font-size:13px;color:rgba(255,255,255,.8)}
.lp-tag{background:rgba(255,255,255,.15);border-radius:8px;padding:6px 10px;font-size:12px;white-space:nowrap}
.lp-ind{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:14px}
.lp-ind > div{border:1px solid #e4e8f2;background:#fff;border-radius:12px;padding:12px 16px}
.lp-ind .t{font-size:12px;color:#66718c}
.lp-ind .v{font-size:26px;font-weight:800;line-height:1.2;color:#121c3a}
.lp-ind .d{font-size:12px;color:#66718c}
.lp-card{background:#fff;border:1px solid #e4e8f2;border-radius:12px;padding:14px 16px;
  box-shadow:0 2px 10px rgba(18,28,58,.05);margin-bottom:12px;color:#121c3a}
.lp-card h3{margin:0 0 4px 0;font-size:15px;font-weight:800;color:#121c3a}
.lp-nota{font-size:12px;color:#66718c;margin-bottom:8px}
.lp-grid3{display:grid;grid-template-columns:repeat(3,1fr);gap:14px}
.lp-frente{border:1px solid #e4e8f2;border-radius:12px;overflow:hidden;background:#fff;margin-bottom:8px}
.lp-frente-h{background:#0a2a62;color:#fff;padding:10px 14px;display:flex;justify-content:space-between;
  flex-wrap:wrap;gap:8px;font-size:12px}
.lp-frente-h b.n{font-size:14px}
.lp-scroll{overflow-x:auto}
.lp-tbl{width:100%;border-collapse:collapse;font-size:13px;min-width:960px;color:#121c3a}
.lp-tbl th{background:#eef1f8;color:#66718c;text-align:left;font-weight:600;padding:8px;font-size:12px}
.lp-tbl td{border-top:1px solid #e4e8f2;padding:7px 8px;vertical-align:middle}
.lp-tbl tr.lp-grupo td{background:#f0f8ff;color:#0b6bb5;font-size:11px;font-weight:800;
  text-transform:uppercase;letter-spacing:.05em;padding:5px 8px}
.lp-pillc{display:inline-block;min-width:72px;text-align:center;border-radius:6px;padding:2px 8px;
  font-size:12px;font-weight:800}
.lp-dia{display:inline-block;width:34px;height:24px;line-height:24px;text-align:center;border-radius:4px;
  font-size:11px;font-weight:800;margin-right:3px;background:#eef1f8;color:#66718c}
.lp-dia.on{background:#0b6bb5;color:#fff}
.lp-bp{border-top:1px solid #e4e8f2;padding:8px 0}
.lp-bp:first-of-type{border-top:0}
.lp-bp-h{display:flex;justify-content:space-between;gap:8px;font-size:13px;font-weight:700}
.lp-bp-h span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.lp-bp-r{display:flex;align-items:center;gap:8px;font-size:12px;color:#66718c;margin-top:4px}
.lp-bp-r span{width:82px;flex-shrink:0}
.lp-bp-r b{width:24px;text-align:right;color:#121c3a}
.lp-bp-b{flex:1;height:12px;border-radius:4px;background:#eef1f8;overflow:hidden}
.lp-bp-b i{display:block;height:100%;border-radius:4px}
.lp-tbl2{width:100%;border-collapse:collapse;font-size:13px;color:#121c3a}
.lp-tbl2 th{text-align:left;color:#66718c;font-weight:600;font-size:12px;padding:4px 0}
.lp-tbl2 td{border-top:1px solid #e4e8f2;padding:6px 0;vertical-align:top}
@media (max-width: 900px) {
  .lp-ind{grid-template-columns:repeat(2,1fr)}
  .lp-grid3{grid-template-columns:1fr}
}
</style>"""


def _num(valor):
    if valor is None or (isinstance(valor, float) and math.isnan(valor)):
        return None
    return float(valor)


def _txt(valor) -> str:
    if valor is None or (isinstance(valor, float) and math.isnan(valor)):
        return ""
    return str(valor).strip()


def _fmt(valor, decimales: int = 1) -> str:
    return "—" if valor is None else f"{valor:.{decimales}f}"


def _causa_de(act: dict) -> str:
    return act.get("causa") or (act["causas"][0] if act.get("causas") else "")


def _valores(act: dict) -> dict:
    """Valores editables de una actividad, en el mismo formato que devuelve el editor."""
    return {
        "unidad": _txt(act.get("unidad")),
        "responsable": _txt(act.get("responsable")),
        "subcontrato": _txt(act.get("subcontrato")),
        "cantidad_lp": _num(act.get("cantidad_lp")),
        "cantidad_realizada": _num(act.get("cantidad_realizada")),
        "inicio_idx": act.get("inicio_idx"),
        "fin_idx": act.get("fin_idx"),
        "causa": _causa_de(act) or None,
    }


def _valores_fila(fila: pd.Series, dias: list[str]) -> dict:
    inicio = _txt(fila["Inicio"])
    fin = _txt(fila["Fin"])
    return {
        "unidad": _txt(fila["Unidad"]),
        "responsable": _txt(fila["Responsable"]),
        "subcontrato": _txt(fila["Subcontrato"]),
        "cantidad_lp": _num(fila["Cant. LP"]),
        "cantidad_realizada": _num(fila["Cant. realizada"]),
        "inicio_idx": dias.index(inicio) if inicio in dias else None,
        "fin_idx": dias.index(fin) if fin in dias else None,
        "causa": _txt(fila["Causa"]) or None,
    }


# ── Datos ────────────────────────────────────────────────────────────────────

def load_lps_data() -> tuple[dict, pd.DataFrame]:
    """Carga el plan desde la plataforma y lo adapta a una tabla plana (una fila por actividad).

    Columnas: semana, frente, actividad, responsable, subcontrato, programada, ppc, cumplida, causa.
    Sin datos inventados: una actividad sin cantidad Last Planner queda como no programada,
    y un PPC sin base válida queda como None.
    """
    plan = lp.obtener_semana()
    filas = []
    for frente in plan["frentes"]:
        for act in frente["actividades"]:
            ppc = act.get("ppc")
            programada = bool(act.get("cantidad_lp"))
            cumplida = programada and ppc is not None and ppc >= 100
            if not programada or cumplida:
                causa = ""
            else:
                causa = _causa_de(act) or CAUSA_SIN_REGISTRO
            filas.append({
                "semana": plan["semana"],
                "frente": frente["nombre"],
                "actividad": _txt(act.get("actividad")),
                "responsable": _txt(act.get("responsable")) or "Sin responsable",
                "subcontrato": _txt(act.get("subcontrato")) or "Sin subcontrato",
                "programada": programada,
                "ppc": ppc,
                "cumplida": cumplida,
                "causa": causa,
            })
    columnas = ["semana", "frente", "actividad", "responsable", "subcontrato",
                "programada", "ppc", "cumplida", "causa"]
    return plan, pd.DataFrame(filas, columns=columnas)


def _indicadores(df: pd.DataFrame) -> dict:
    prog = df[df["programada"]]
    n = len(prog)
    c = int(prog["cumplida"].sum())
    sin_causa = int((prog["causa"] == CAUSA_SIN_REGISTRO).sum())
    return {
        "ppc": round(c / n * 100, 1) if n else None,
        "programadas": n,
        "cumplidas": c,
        "no_cumplidas": n - c,
        "sin_causa": sin_causa,
    }


def _ppc_por_semana(df: pd.DataFrame) -> pd.DataFrame:
    prog = df[df["programada"]]
    grupo = prog.groupby("semana").agg(n=("cumplida", "size"), c=("cumplida", "sum")).reset_index()
    grupo["ppc"] = (grupo["c"] / grupo["n"] * 100).round(1)
    return grupo.sort_values("semana")


def _causas(df: pd.DataFrame) -> pd.Series:
    no_cumplidas = df[df["programada"] & ~df["cumplida"]]
    return no_cumplidas["causa"].value_counts()


def _grupo_stats(df: pd.DataFrame, columna: str) -> pd.DataFrame:
    prog = df[df["programada"]]
    grupo = prog.groupby(columna).agg(prog=("cumplida", "size"), comp=("cumplida", "sum")).reset_index()
    grupo["ppc"] = grupo["comp"] / grupo["prog"] * 100
    return grupo.sort_values("prog", ascending=False)


# ── Piezas HTML (mismo estilo que LastPlanner.jsx / LpDashboard.jsx) ─────────

def _pill_html(pct) -> str:
    fondo, color, borde = TONO[lp.semaforo(pct)]
    texto = "sin meta" if pct is None else f"{pct:.0f} %"
    return (f'<span class="lp-pillc" style="background:{fondo};color:{color};border:1px solid {borde}">'
            f"{texto}</span>")


def _frente_html(frente: dict, dias: list[str]) -> str:
    acts = frente["actividades"]
    programadas = [a for a in acts if a.get("cantidad_lp")]
    completadas = sum(1 for a in programadas if (a.get("ppc") or 0) >= 100)
    ppc = frente.get("ppc")
    ppc_txt = "—" if ppc is None else f"{ppc:.0f} %"
    cabecera = (
        '<div class="lp-frente"><div class="lp-frente-h">'
        f'<b class="n">{escape(frente["nombre"])}</b>'
        f'<span>PPC consolidado: <b>{ppc_txt}</b> · {completadas}/{len(programadas)} con meta completadas</span>'
        "</div>"
    )
    columnas = ["Actividad", "Unidad", "Responsable", "Subcontrato", "Cant. LP",
                "Cant. realizada", "% cumpl.", "Plan semana", "Causa no cumplimiento"]
    encabezado = "".join(f"<th>{c}</th>" for c in columnas)
    filas = []
    grupo_actual = ""
    for act in acts:
        grupo = act.get("grupo") or ""
        if grupo and grupo != grupo_actual:
            filas.append(f'<tr class="lp-grupo"><td colspan="{len(columnas)}">{escape(grupo)}</td></tr>')
            grupo_actual = grupo
        ini, fin = act.get("inicio_idx"), act.get("fin_idx")
        celdas_dia = []
        for d in range(min(len(dias), len(NOMBRES_DIA))):
            activo = ini is not None and fin is not None and ini <= d <= fin
            clase = "lp-dia on" if activo else "lp-dia"
            celdas_dia.append(f'<span class="{clase}">{NOMBRES_DIA[d]}</span>')
        pct = act.get("ppc")
        if pct is not None and pct >= 100:
            causa_html = '<span style="color:#66718c">Completada</span>'
        elif _causa_de(act):
            causa_html = escape(_causa_de(act))
        else:
            causa_html = '<span style="color:#66718c">— sin causa —</span>'
        filas.append(
            "<tr>"
            f'<td style="font-weight:700">{escape(_txt(act.get("actividad")))}</td>'
            f'<td>{escape(_txt(act.get("unidad")))}</td>'
            f'<td>{escape(_txt(act.get("responsable")))}</td>'
            f'<td>{escape(_txt(act.get("subcontrato")))}</td>'
            f'<td>{_fmt(_num(act.get("cantidad_lp")), 2)}</td>'
            f'<td>{_fmt(_num(act.get("cantidad_realizada")), 2)}</td>'
            f'<td style="text-align:center">{_pill_html(pct)}</td>'
            f'<td><div style="white-space:nowrap">{"".join(celdas_dia)}</div></td>'
            f"<td>{causa_html}</td>"
            "</tr>"
        )
    tabla = (
        '<div class="lp-scroll"><table class="lp-tbl"><thead><tr>' + encabezado + "</tr></thead><tbody>"
        + "".join(filas) + "</tbody></table></div>"
    )
    return cabecera + tabla + "</div>"


def _ind_card(titulo: str, valor: str, detalle: str) -> str:
    return (f'<div><div class="t">{escape(titulo)}</div><div class="v">{escape(valor)}</div>'
            f'<div class="d">{escape(detalle)}</div></div>')


def _barpair_html(etiqueta: str, prog: int, comp: int, ppc: float, maximo: int) -> str:
    def ancho(valor: int) -> str:
        return f"{(valor / maximo * 100) if maximo else 0:.1f}%"

    ppc_txt = "—" if pd.isna(ppc) else f"{ppc:.0f} % PPC"
    return (
        '<div class="lp-bp">'
        f'<div class="lp-bp-h"><span title="{escape(etiqueta)}">{escape(etiqueta)}</span><b>{ppc_txt}</b></div>'
        f'<div class="lp-bp-r"><span>Programadas</span><div class="lp-bp-b">'
        f'<i style="width:{ancho(prog)};background:#94a3b8"></i></div><b>{prog}</b></div>'
        f'<div class="lp-bp-r"><span>Completadas</span><div class="lp-bp-b">'
        f'<i style="width:{ancho(comp)};background:#059669"></i></div><b>{comp}</b></div>'
        "</div>"
    )


def _bloque_html(titulo: str, nota: str, cuerpo: str) -> str:
    return (f'<div class="lp-card"><h3>{escape(titulo)}</h3><div class="lp-nota">{escape(nota)}</div>'
            f"{cuerpo}</div>")


def _grupo_html(stats: pd.DataFrame, columna: str) -> str:
    if stats.empty:
        return '<p class="lp-nota">Sin actividades con meta.</p>'
    maximo = int(stats["prog"].max())
    return "".join(
        _barpair_html(str(r[columna]), int(r["prog"]), int(r["comp"]), r["ppc"], maximo)
        for _, r in stats.iterrows()
    )


def _pareto_html(df: pd.DataFrame) -> str:
    causas = _causas(df)
    causas = causas[causas.index != CAUSA_SIN_REGISTRO]
    if causas.empty:
        return '<p class="lp-nota">No hay causas registradas en esta semana.</p>'
    total = int(causas.sum())
    acumulado = 0.0
    filas = []
    for causa, n in causas.items():
        pct = n / total * 100
        acumulado += pct
        filas.append(
            "<tr>"
            f'<td><div>{escape(str(causa))}</div><div class="lp-bp-b" style="height:8px">'
            f'<i style="width:{pct:.1f}%;background:#e11d48"></i></div></td>'
            f'<td style="text-align:right;font-weight:800">{int(n)}</td>'
            f'<td style="text-align:right">{pct:.0f} %</td>'
            f'<td style="text-align:right;color:#66718c">{acumulado:.0f} %</td>'
            "</tr>"
        )
    return (
        f'<p class="lp-nota">{total} actividades con causa registrada.</p>'
        '<table class="lp-tbl2"><thead><tr><th>Causa</th><th style="text-align:right">N°</th>'
        '<th style="text-align:right">%</th><th style="text-align:right">Acum.</th></tr></thead>'
        "<tbody>" + "".join(filas) + "</tbody></table>"
    )


# ── Secciones ────────────────────────────────────────────────────────────────

def _resumen(df: pd.DataFrame, plan: dict) -> None:
    ind = _indicadores(df)
    if ind["programadas"] == 0:
        st.info("No hay actividades con cantidad Last Planner en el plan. No se calculan indicadores.")
        return

    st.markdown(
        '<div class="lp-ind">'
        + _ind_card("PPC global de la semana", f"{ind['ppc']:.1f} %",
                    f"{ind['cumplidas']} de {ind['programadas']} actividades con meta")
        + _ind_card("Actividades del plan", str(len(df)), f"{len(plan['frentes'])} frentes de trabajo")
        + _ind_card("Con meta (Last Planner)", str(ind["programadas"]),
                    "Actividades con cantidad comprometida")
        + _ind_card("Incumplidas sin causa", str(ind["sin_causa"]),
                    "Requieren una causa de no cumplimiento")
        + "</div>",
        unsafe_allow_html=True,
    )

    izq, der = st.columns([58, 42])
    with izq:
        semanal = _ppc_por_semana(df)
        etiquetas = [f"S{s}" for s in semanal["semana"]]
        fig = go.Figure()
        fig.add_bar(x=etiquetas, y=semanal["ppc"], marker_color="#0b6bb5", name="PPC",
                    texttemplate="%{y:.1f} %", textposition="outside", width=0.5)
        fig.add_scatter(x=etiquetas, y=semanal["ppc"], mode="lines+markers", name="Tendencia",
                        line=dict(color="#F28E2B", width=3),
                        marker=dict(size=9, color="#F28E2B", line=dict(color="#FFFFFF", width=2)))
        fig.update_layout(height=300, margin=dict(l=10, r=10, t=30, b=10), showlegend=False,
                          title=dict(text="PPC por semana", font=dict(size=15)),
                          font=dict(family="Nunito Sans, Segoe UI, sans-serif", color="#121c3a"),
                          plot_bgcolor="white", paper_bgcolor="white",
                          yaxis=dict(range=[0, 110], ticksuffix=" %", gridcolor="#e4e8f2"))
        st.plotly_chart(fig, **_ANCHO, theme=None)
        if len(semanal) == 1:
            st.caption("Solo hay un corte cargado. Las demás semanas aparecerán al cargar más cortes.")

    with der:
        causas = _causas(df)
        if causas.empty:
            st.info("No hay actividades no cumplidas.")
        else:
            total = int(causas.sum())
            nombres = [f"{c} ({v / total * 100:.0f} %)" for c, v in causas.items()]
            fig = go.Figure(go.Pie(
                labels=nombres, values=causas.values, hole=0.62, sort=False,
                marker=dict(colors=PALETA_CAUSAS[: len(causas)]), textinfo="none",
            ))
            fig.update_layout(height=300, margin=dict(l=10, r=10, t=30, b=10), showlegend=True,
                              title=dict(text="Causas de no cumplimiento", font=dict(size=15)),
                              font=dict(family="Nunito Sans, Segoe UI, sans-serif", color="#121c3a"),
                              legend=dict(font=dict(size=12)), paper_bgcolor="white",
                              annotations=[dict(text=f"<b>{total}</b><br>casos", showarrow=False,
                                                font=dict(size=16))])
            st.plotly_chart(fig, **_ANCHO, theme=None)


def _editor_frente(frente: dict, plan: dict, semana: int | None, stretch: dict) -> None:
    with st.expander(f"Editar valores · {frente['nombre']}"):
        _tabla_frente(frente, plan, semana, stretch)


def _tabla_frente(frente: dict, plan: dict, semana: int | None, stretch: dict) -> None:
    acts = frente["actividades"]
    dias = [str(d) for d in plan["dias"]]
    causas = [""] + list(plan["causas_catalogo"])
    filas = []
    for act in acts:
        ini, fin = act.get("inicio_idx"), act.get("fin_idx")
        filas.append({
            "Actividad": act["actividad"],
            "Unidad": _txt(act.get("unidad")),
            "Responsable": _txt(act.get("responsable")),
            "Subcontrato": _txt(act.get("subcontrato")),
            "Cant. LP": _num(act.get("cantidad_lp")),
            "Cant. realizada": _num(act.get("cantidad_realizada")),
            "PPC %": act.get("ppc"),
            "Estado": ETIQUETA_ESTADO.get(act.get("semaforo"), ""),
            "Inicio": dias[ini] if ini is not None and ini < len(dias) else "",
            "Fin": dias[fin] if fin is not None and fin < len(dias) else "",
            "Causa": _causa_de(act),
        })
    # Si una causa guardada no está en el catálogo, se agrega para que el selector no falle.
    for fila in filas:
        if fila["Causa"] and fila["Causa"] not in causas:
            causas.append(fila["Causa"])

    df = pd.DataFrame(filas, columns=[
        "Actividad", "Unidad", "Responsable", "Subcontrato", "Cant. LP", "Cant. realizada",
        "PPC %", "Estado", "Inicio", "Fin", "Causa",
    ])
    config = {
        "Actividad": st.column_config.TextColumn("Actividad", disabled=True, width="large"),
        "Unidad": st.column_config.TextColumn("Unidad"),
        "Responsable": st.column_config.TextColumn("Responsable"),
        "Subcontrato": st.column_config.TextColumn("Subcontrato"),
        "Cant. LP": st.column_config.NumberColumn("Cant. LP", min_value=0.0, format="%.2f"),
        "Cant. realizada": st.column_config.NumberColumn("Cant. realizada", min_value=0.0, format="%.2f"),
        "PPC %": st.column_config.NumberColumn("PPC %", disabled=True, format="%.1f"),
        "Estado": st.column_config.TextColumn("Estado", disabled=True),
        "Inicio": st.column_config.SelectboxColumn("Inicio", options=[""] + dias),
        "Fin": st.column_config.SelectboxColumn("Fin", options=[""] + dias),
        "Causa": st.column_config.SelectboxColumn("Causa (CNC)", options=causas),
    }
    version = st.session_state.get(VERSION_KEY, 0)
    clave = f"lp_editor_{semana}_{frente['nombre']}_{version}"
    editado = st.data_editor(df, column_config=config, hide_index=True, key=clave, **stretch)

    if st.button("Guardar cambios", key=f"lp_guardar_{frente['nombre']}"):
        guardadas = 0
        for i, act in enumerate(acts):
            original = _valores(act)
            nuevo = _valores_fila(editado.iloc[i], dias)
            cambios = {k: v for k, v in nuevo.items() if original.get(k) != v}
            if cambios:
                lp.actualizar_actividad(semana, act["id"], cambios)
                guardadas += 1
        st.session_state[VERSION_KEY] = version + 1
        st.session_state[MENSAJE_KEY] = f"{frente['nombre']}: {guardadas} actividad(es) guardada(s)."
        st.rerun()


def _formulario_nueva(plan: dict, semana: int | None) -> None:
    nombres = [f["nombre"] for f in plan["frentes"]]
    with st.expander("Agregar actividad"):
        with st.form("lp_nueva_actividad", clear_on_submit=True):
            frente = st.selectbox("Frente", nombres)
            actividad = st.text_input("Actividad")
            c1, c2, c3 = st.columns(3)
            unidad = c1.text_input("Unidad")
            responsable = c2.text_input("Responsable")
            subcontrato = c3.text_input("Subcontrato (opcional)")
            cantidad = st.number_input("Cantidad Last Planner", min_value=0.0, value=0.0)
            enviar = st.form_submit_button("Agregar")
        if enviar:
            if not actividad.strip():
                st.warning("Escribe el nombre de la actividad.")
            else:
                lp.agregar_actividad(semana, {
                    "frente": frente, "grupo": "", "actividad": actividad.strip(),
                    "unidad": unidad.strip(), "responsable": responsable.strip(),
                    "subcontrato": subcontrato.strip(), "cantidad_lp": cantidad or None,
                    "cantidad_realizada": None, "inicio_idx": None, "fin_idx": None,
                    "causa": None, "fila_excel": None,
                })
                st.session_state[VERSION_KEY] = st.session_state.get(VERSION_KEY, 0) + 1
                st.session_state[MENSAJE_KEY] = f"Actividad agregada en {frente}."
                st.rerun()


def _formulario_causa(semana: int | None) -> None:
    with st.expander("Agregar causa CNC al catálogo"):
        with st.form("lp_nueva_causa", clear_on_submit=True):
            nombre = st.text_input("Nombre de la causa")
            enviar = st.form_submit_button("Agregar causa")
        if enviar:
            if nombre.strip():
                lp.agregar_causa(semana, nombre.strip())
                st.session_state[VERSION_KEY] = st.session_state.get(VERSION_KEY, 0) + 1
                st.session_state[MENSAJE_KEY] = f"Causa agregada: {nombre.strip()}."
                st.rerun()
            else:
                st.warning("Escribe el nombre de la causa.")


def _tablero(plan: dict, semana: int | None, stretch: dict) -> None:
    dias = [str(d) for d in plan["dias"]]
    for frente in plan["frentes"]:
        if not frente["actividades"]:
            st.markdown(f'<div class="lp-card"><b>{escape(frente["nombre"])}</b> · Sin actividades.</div>',
                        unsafe_allow_html=True)
            continue
        st.markdown(_frente_html(frente, dias), unsafe_allow_html=True)
        _editor_frente(frente, plan, semana, stretch)

    col_a, col_b = st.columns(2)
    with col_a:
        _formulario_nueva(plan, semana)
    with col_b:
        _formulario_causa(semana)


def _dashboard(df: pd.DataFrame) -> None:
    if not df["programada"].any():
        st.info("No hay actividades con cantidad Last Planner para graficar.")
        return
    html = (
        '<div class="lp-grid3">'
        + _bloque_html("Desempeño por profesional",
                       "Actividades programadas frente a completadas al 100 %.",
                       _grupo_html(_grupo_stats(df, "responsable"), "responsable"))
        + _bloque_html("Desempeño por subcontrato",
                       "Mismo cálculo, agrupado por empresa contratista.",
                       _grupo_html(_grupo_stats(df, "subcontrato"), "subcontrato"))
        + _bloque_html("Causas de no cumplimiento (Pareto)",
                       "Solo actividades con meta bajo 100 % y causa registrada.",
                       _pareto_html(df))
        + "</div>"
    )
    st.markdown(html, unsafe_allow_html=True)


def render_last_planner(*, stretch: dict) -> None:
    """Punto de entrada: se llama desde app.py cuando se elige 'Last Planner'."""
    global _ANCHO
    _ANCHO = stretch
    st.markdown(LP_CSS, unsafe_allow_html=True)
    if MENSAJE_KEY in st.session_state:
        st.success(st.session_state.pop(MENSAJE_KEY))
    try:
        plan, df = load_lps_data()
    except Exception as exc:  # noqa: BLE001 - se muestra el motivo al usuario
        st.error(f"No se pudo leer Last Planner: {exc}")
        return

    semana = plan["semana"]
    guardado = "Ediciones en Supabase" if lp._supabase_activo() else "Ediciones en JSON local"
    st.markdown(
        '<div class="lp-head"><div>'
        f"<h2>Last Planner · Semana {escape(str(semana))}</h2>"
        f"<p>Período del plan {escape(str(plan.get('inicio')))} al {escape(str(plan.get('fin')))}"
        f" · Fuente: {escape(str(plan.get('fuente', '')))}</p></div>"
        f'<div class="lp-tag">{escape(guardado)}</div></div>',
        unsafe_allow_html=True,
    )

    _resumen(df, plan)
    st.divider()
    st.markdown("### Seguimiento por frente")
    _tablero(plan, semana, stretch)
    st.divider()
    st.markdown("### Dashboard")
    _dashboard(df)
