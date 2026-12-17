"""Last Planner dentro de Streamlit.

Usa las mismas funciones que la versión web (web/last_planner.py), así que las ediciones
se guardan en la misma base (Supabase si SUPABASE_URL y SUPABASE_SERVICE_KEY están definidas,
o el JSON local si no lo están).
"""
from __future__ import annotations

import math

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from web import last_planner as lp  # app.py agrega la raíz del repositorio a sys.path

NOMBRES_DIA = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
ETIQUETA_ESTADO = {"ok": "OK", "alerta": "Alerta", "critico": "Crítico", "sin_meta": "Sin meta"}
COLOR_ESTADO = {"ok": "#2E7D32", "alerta": "#F9A825", "critico": "#C62828", "sin_meta": "#9E9E9E"}
_ANCHO: dict = {"use_container_width": True}  # se reemplaza con _STRETCH de app.py en render_last_planner
MENSAJE_KEY = "lp_mensaje"
VERSION_KEY = "lp_version"


def _num(valor):
    if valor is None or (isinstance(valor, float) and math.isnan(valor)):
        return None
    return float(valor)


def _txt(valor) -> str:
    if valor is None or (isinstance(valor, float) and math.isnan(valor)):
        return ""
    return str(valor).strip()


def _causa_de(act: dict) -> str:
    return act.get("causa") or (act["causas"][0] if act.get("causas") else "")


def _valores(act: dict, dias: list[str]) -> dict:
    """Valores editables de una actividad, en el mismo formato que devuelve el editor."""
    ini, fin = act.get("inicio_idx"), act.get("fin_idx")
    return {
        "unidad": _txt(act.get("unidad")),
        "responsable": _txt(act.get("responsable")),
        "subcontrato": _txt(act.get("subcontrato")),
        "cantidad_lp": _num(act.get("cantidad_lp")),
        "cantidad_realizada": _num(act.get("cantidad_realizada")),
        "inicio_idx": ini if ini is not None else None,
        "fin_idx": fin if fin is not None else None,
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
            original = _valores(act, dias)
            nuevo = _valores_fila(editado.iloc[i], dias)
            cambios = {k: v for k, v in nuevo.items() if original.get(k) != v}
            if cambios:
                lp.actualizar_actividad(semana, act["id"], cambios)
                guardadas += 1
        st.session_state[VERSION_KEY] = version + 1
        st.session_state[MENSAJE_KEY] = f"{frente['nombre']}: {guardadas} actividad(es) guardada(s)."
        st.rerun()


def _gantt(frente: dict, dias: list[str]) -> None:
    filas = [a for a in frente["actividades"] if a.get("inicio_idx") is not None and a.get("fin_idx") is not None]
    if not filas:
        st.caption("Sin días marcados en el Excel para este frente.")
        return
    nombres_dia = NOMBRES_DIA[: len(dias)] if len(dias) <= len(NOMBRES_DIA) else dias
    fig = go.Figure()
    fig.add_bar(
        orientation="h",
        y=[a["actividad"][:95] + ("…" if len(a["actividad"]) > 95 else "") for a in filas],
        x=[a["fin_idx"] - a["inicio_idx"] + 1 for a in filas],
        base=[a["inicio_idx"] for a in filas],
        marker_color=[COLOR_ESTADO.get(a.get("semaforo"), "#9E9E9E") for a in filas],
        hovertemplate="%{y}<extra></extra>",
    )
    fig.update_layout(
        height=max(220, 34 * len(filas) + 90),
        margin=dict(l=10, r=10, t=30, b=10),
        plot_bgcolor="white", paper_bgcolor="white",
        xaxis=dict(
            tickmode="array", tickvals=list(range(len(dias))),
            ticktext=[f"{n} {d}" for n, d in zip(nombres_dia, dias)],
            side="top", range=[-0.2, len(dias) - 0.8], showgrid=True, gridcolor="#E5E7EB",
        ),
        yaxis=dict(autorange="reversed", tickfont=dict(size=12)),
        showlegend=False,
    )
    st.plotly_chart(fig, **_ANCHO, theme=None)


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
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("PPC global", f"{plan['ppc_global']:.1f} %" if plan["ppc_global"] is not None else "—")
    k2.metric("Actividades", plan["total_actividades"])
    k3.metric("Programadas", plan["programadas"])
    k4.metric("Completadas", plan["completadas"])

    for frente in plan["frentes"]:
        ppc = frente.get("ppc")
        st.subheader(frente["nombre"])
        st.caption(f"PPC del frente: {ppc:.1f} %" if ppc is not None else "PPC del frente: sin actividades programadas")
        if not frente["actividades"]:
            st.info("Este frente no tiene actividades.")
            continue
        izq, der = st.columns([3, 2])
        with izq:
            _tabla_frente(frente, plan, semana, stretch)
        with der:
            st.markdown("**Cronograma semanal**")
            _gantt(frente, dias)

    col_a, col_b = st.columns(2)
    with col_a:
        _formulario_nueva(plan, semana)
    with col_b:
        _formulario_causa(semana)


def _grafico_barras(df: pd.DataFrame, columna: str, titulo: str) -> None:
    resumen = df.groupby(columna).agg(
        Programadas=("Programada", "sum"), Completadas=("Completada", "sum")
    ).reset_index()
    resumen["PPC %"] = (resumen["Completadas"] / resumen["Programadas"] * 100).round(1)
    st.markdown(f"**{titulo}**")
    fig = go.Figure()
    fig.add_bar(x=resumen[columna], y=resumen["Programadas"], name="Programadas", marker_color="#6C7B8E")
    fig.add_bar(x=resumen[columna], y=resumen["Completadas"], name="Completadas", marker_color="#0B6BB5")
    fig.update_layout(barmode="group", height=320, margin=dict(l=10, r=10, t=10, b=10),
                      plot_bgcolor="white", paper_bgcolor="white",
                      legend=dict(orientation="h", y=1.1))
    st.plotly_chart(fig, **_ANCHO, theme=None)
    st.dataframe(resumen, **_ANCHO, hide_index=True,
                 column_config={"PPC %": st.column_config.ProgressColumn("PPC %", min_value=0, max_value=100, format="%.1f%%")})


def _dashboard(plan: dict) -> None:
    filas = []
    for frente in plan["frentes"]:
        for act in frente["actividades"]:
            if not act.get("cantidad_lp"):
                continue
            completada = (act.get("ppc") or 0) >= 100
            filas.append({
                "Responsable": act.get("responsable") or "Sin responsable",
                "Subcontrato": act.get("subcontrato") or "Sin subcontrato",
                "Programada": 1,
                "Completada": 1 if completada else 0,
                "Causa": "" if completada else _causa_de(act),
            })
    if not filas:
        st.info("No hay actividades con cantidad Last Planner para graficar.")
        return
    df = pd.DataFrame(filas)
    izq, der = st.columns(2)
    with izq:
        _grafico_barras(df, "Responsable", "Por responsable")
    with der:
        _grafico_barras(df, "Subcontrato", "Por subcontrato")

    causas = df[df["Causa"] != ""].groupby("Causa").size().sort_values(ascending=False)
    st.markdown("**Pareto de causas CNC**")
    if causas.empty:
        st.caption("Aún no hay causas registradas en actividades no completadas.")
        return
    acumulado = causas.cumsum() / causas.sum() * 100
    fig = go.Figure()
    fig.add_bar(x=causas.index, y=causas.values, name="Actividades", marker_color="#0B6BB5")
    fig.add_scatter(x=causas.index, y=acumulado.values, name="% acumulado", yaxis="y2",
                    mode="lines+markers", line=dict(color="#17212D"))
    fig.update_layout(height=360, margin=dict(l=10, r=10, t=10, b=10),
                      plot_bgcolor="white", paper_bgcolor="white",
                      yaxis=dict(title="Actividades"),
                      yaxis2=dict(title="%", overlaying="y", side="right", range=[0, 100]),
                      legend=dict(orientation="h", y=1.12))
    st.plotly_chart(fig, **_ANCHO, theme=None)


def render_last_planner(*, stretch: dict) -> None:
    """Punto de entrada: se llama desde app.py cuando se elige 'Last Planner'."""
    global _ANCHO
    _ANCHO = stretch
    if MENSAJE_KEY in st.session_state:
        st.success(st.session_state.pop(MENSAJE_KEY))
    try:
        plan = lp.obtener_semana()
    except Exception as exc:  # noqa: BLE001 - se muestra el motivo al usuario
        st.error(f"No se pudo leer Last Planner: {exc}")
        return
    semana = plan["semana"]
    st.markdown(f"**Semana {semana}** · {plan.get('inicio')} al {plan.get('fin')} · "
                f"Fuente: {plan.get('fuente', '')}")
    if lp._supabase_activo():
        st.caption("Ediciones guardadas en Supabase.")
    else:
        st.caption("Ediciones guardadas en el JSON local (Supabase no está configurado).")

    tablero, dashboard = st.tabs(["Tablero", "Dashboard"])
    with tablero:
        _tablero(plan, semana, stretch)
    with dashboard:
        _dashboard(plan)
