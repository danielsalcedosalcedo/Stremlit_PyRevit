"""Last Planner · lectura de la hoja PAC del Plan Semanal (GT-005.4) y cálculo de PPC.

Solo lee lo que trae el Excel; no inventa valores. Las ediciones se guardan aparte en
`data/last_planner/<semana>.json`, para no modificar el Excel original.
"""

from __future__ import annotations

import json
import re
import unicodedata
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

ROOT_DIR = Path(__file__).resolve().parent.parent
PLAN_PATH = ROOT_DIR / "data" / "GT-005.4 Plan Semanal 14-12-26 UNIFICADO.xlsx"
SHEET = "PAC 14.12"
EDITS_DIR = ROOT_DIR / "data" / "last_planner"
DAY_NAMES = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb"]
UMBRAL_OK = 100.0
UMBRAL_ALERTA = 80.0


def _norm(value) -> str:
    text = "" if value is None or (isinstance(value, float) and pd.isna(value)) else str(value)
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", text).strip().lower()


def _text(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def _number(value):
    try:
        if value is None or (isinstance(value, float) and pd.isna(value)) or str(value).strip() == "":
            return None
        return float(value)
    except (TypeError, ValueError):
        return None


def _find_header(raw: pd.DataFrame) -> int:
    for index in range(min(len(raw), 40)):
        row = [_norm(v) for v in raw.iloc[index].tolist()]
        if "actividad" in row and any(v.startswith("unidad") for v in row):
            return index
    raise ValueError("No se encontró la fila de encabezados (Actividad / Unidad) en la hoja PAC.")


def _col(row_norm: list[str], *starts: str) -> int | None:
    for start in starts:
        for index, value in enumerate(row_norm):
            if value.startswith(start):
                return index
    return None


def _week_info(raw: pd.DataFrame) -> dict:
    """Lee el período y el número de semana desde la cabecera del Excel."""
    info = {"semana": None, "inicio": None, "fin": None}
    for index in range(min(len(raw), 6)):
        for col, value in enumerate(raw.iloc[index].tolist()):
            text = _norm(value)
            if text.startswith("ppc semana"):
                nums = re.findall(r"\d+", text)
                if nums:
                    info["semana"] = int(nums[-1])
                nxt = raw.iloc[index, col + 1] if col + 1 < raw.shape[1] else None
                if info["semana"] is None and _number(nxt):
                    info["semana"] = int(_number(nxt))
            if text.startswith("inicio periodo"):
                info["inicio"] = _text(raw.iloc[index, col + 1])[:10]
            if text.startswith("fin periodo"):
                info["fin"] = _text(raw.iloc[index, col + 1])[:10]
    return info


def _day_columns(raw: pd.DataFrame, header: int) -> tuple[list[int], list[str]]:
    """Columnas de los días Lun–Sáb de la primera semana (la de la semana del plan)."""
    candidates = []
    for col in range(raw.shape[1]):
        for row in (header - 1, header, header + 1):
            if row < 0 or row >= len(raw):
                continue
            if _text(raw.iat[row, col]).upper() == "L":
                candidates.append(col)
                break
    # Cada semana son 6 columnas L M M J V S; tomamos el primer bloque.
    first = candidates[0] if candidates else None
    if first is None:
        return [], []
    cols = [first + offset for offset in range(6)]
    days = []
    for col in cols:
        value = _number(raw.iat[header + 1, col]) if header + 1 < len(raw) else None
        days.append(f"{int(value):02d}" if value is not None else "")
    return cols, days


def _cause_columns(raw: pd.DataFrame, header: int, day_cols: list[int]) -> tuple[list[int], list[str]]:
    """Columnas de causas de no cumplimiento (catálogo en la fila de encabezados)."""
    last_day = max(day_cols) if day_cols else -1
    cols, names = [], []
    for col in range(last_day + 1, raw.shape[1]):
        name = _text(raw.iat[header - 1, col]) or _text(raw.iat[header, col])
        # Una causa es un texto; las letras L-M-J-V-S y los números son días, no causas.
        if len(name) > 3 and not _norm(name).startswith(("semana", "dic", "nov", "f1", "f2", "f3", "causas")):
            cols.append(col)
            names.append(name)
    return cols, names


def cargar_plan(path: Path | None = None) -> dict:
    path = path or PLAN_PATH
    raw = pd.read_excel(path, sheet_name=SHEET, header=None)
    header = _find_header(raw)
    names = [_norm(v) for v in raw.iloc[header].tolist()]
    c_act = _col(names, "actividad")
    c_uni = _col(names, "unidad")
    c_lp = _col(names, "cant. last", "cant last")
    c_real = _col(names, "cant. realiz", "cant realiz")
    c_resp = _col(names, "responsable")
    c_sub = _col(names, "resp. subc", "resp subc")
    day_cols, day_labels = _day_columns(raw, header)
    cause_cols, cause_names = _cause_columns(raw, header, day_cols)
    info = _week_info(raw)

    frentes: list[dict] = []
    frente = None
    grupo = ""
    for index in range(header + 1, len(raw)):
        row = raw.iloc[index]
        first = _text(row.iloc[0]) if raw.shape[1] else ""
        label = _text(row.iat[c_act]) if c_act is not None else ""
        if first.upper().startswith("FRENTE") or label.upper().startswith("FRENTE"):
            frente = {"nombre": first or label, "grupos": [], "actividades": []}
            frentes.append(frente)
            grupo = ""
            continue
        if frente is None or not label:
            continue
        unidad = _text(row.iat[c_uni]) if c_uni is not None else ""
        if not unidad:
            grupo = label  # Subtítulo (EMPLANTILLADO, MOLDAJE, …)
            continue
        if _norm(label).startswith("n°") or _norm(label).startswith("n°"):
            continue

        dias = [
            1 if _text(row.iat[col]).lower() in {"x", "1", "si", "sí"} or _number(row.iat[col]) else 0
            for col in day_cols
        ] if day_cols else []
        marcados = [i for i, v in enumerate(dias) if v]
        causas = [
            name for col, name in zip(cause_cols, cause_names)
            if _text(row.iat[col]).lower() in {"x", "1", "si", "sí"}
        ]
        actividad = {
            "id": f"{len(frentes)}-{index}",
            "frente": frente["nombre"],
            "grupo": grupo,
            "actividad": label,
            "unidad": unidad,
            "cantidad_lp": _number(row.iat[c_lp]) if c_lp is not None else None,
            "cantidad_realizada": _number(row.iat[c_real]) if c_real is not None else None,
            "responsable": _text(row.iat[c_resp]) if c_resp is not None else "",
            "subcontrato": _text(row.iat[c_sub]) if c_sub is not None else "",
            "dias": dias,
            "inicio_idx": marcados[0] if marcados else None,
            "fin_idx": marcados[-1] if marcados else None,
            "causas": causas,
            "fila_excel": index + 1,
        }
        frente["actividades"].append(actividad)
        if grupo and grupo not in frente["grupos"]:
            frente["grupos"].append(grupo)

    return {
        "semana": info["semana"],
        "inicio": info["inicio"],
        "fin": info["fin"],
        "dias": day_labels,
        "catalogo_causas": cause_names,
        "frentes": [f for f in frentes if f["actividades"]],
        "fuente": path.name if path else PLAN_PATH.name,
    }


def cargar_ediciones(semana: int | None) -> dict:
    path = EDITS_DIR / f"semana_{semana or 0}.json"
    if path.is_file():
        return json.loads(path.read_text(encoding="utf-8"))
    return {"actividades": {}, "causas_extra": []}


def guardar_ediciones(semana: int | None, data: dict) -> None:
    EDITS_DIR.mkdir(parents=True, exist_ok=True)
    (EDITS_DIR / f"semana_{semana or 0}.json").write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def aplicar_ediciones(plan: dict, ediciones: dict) -> dict:
    """Superpone las ediciones guardadas sobre los valores del Excel."""
    cambios = ediciones.get("actividades", {})
    for frente in plan["frentes"]:
        for act in frente["actividades"]:
            extra = cambios.get(act["id"])
            if extra:
                act.update({k: v for k, v in extra.items() if k in {
                    "unidad", "responsable", "subcontrato", "cantidad_lp", "cantidad_realizada",
                    "inicio_idx", "fin_idx", "causa", "nueva", "actividad"}})
    plan["causas_catalogo"] = plan["catalogo_causas"] + [
        c for c in ediciones.get("causas_extra", []) if c not in plan["catalogo_causas"]
    ]
    return plan


def ppc_actividad(act: dict) -> float | None:
    lp, real = act.get("cantidad_lp"), act.get("cantidad_realizada")
    if not lp or lp <= 0:
        return None
    return round(min(100.0, (real or 0.0) / lp * 100), 1)


def semaforo(pct: float | None) -> str:
    if pct is None:
        return "sin_meta"
    if pct >= UMBRAL_OK:
        return "ok"
    if pct >= UMBRAL_ALERTA:
        return "alerta"
    return "critico"


def ppc_grupo(actividades: list[dict]) -> float | None:
    """PPC del grupo: actividades completadas al 100 % / actividades programadas."""
    programadas = [a for a in actividades if a.get("cantidad_lp")]
    if not programadas:
        return None
    completas = [a for a in programadas if ppc_actividad(a) is not None and ppc_actividad(a) >= 100]
    return round(len(completas) / len(programadas) * 100, 1)


def _actividad_nueva(ediciones: dict, frente: str) -> list[dict]:
    return [n for n in ediciones.get("nuevas", []) if n["frente"] == frente]


def obtener_semana() -> dict:
    """Plan de la semana con las ediciones aplicadas y los indicadores calculados."""
    plan = cargar_plan()
    ediciones = cargar_ediciones(plan["semana"])
    for frente in plan["frentes"]:
        frente["actividades"].extend(
            {**n, "dias": [], "inicio_idx": n.get("inicio_idx"), "fin_idx": n.get("fin_idx"), "causas": [], "fila_excel": None}
            for n in _actividad_nueva(ediciones, frente["nombre"])
        )
    aplicar_ediciones(plan, ediciones)
    todas = [a for f in plan["frentes"] for a in f["actividades"]]
    for frente in plan["frentes"]:
        for act in frente["actividades"]:
            act["ppc"] = ppc_actividad(act)
            act["semaforo"] = semaforo(act["ppc"])
        frente["ppc"] = ppc_grupo(frente["actividades"])
    plan["ppc_global"] = ppc_grupo(todas)
    plan["total_actividades"] = len(todas)
    plan["programadas"] = sum(1 for a in todas if a.get("cantidad_lp"))
    plan["completadas"] = sum(1 for a in todas if a.get("ppc") is not None and a["ppc"] >= 100)
    return plan


def actualizar_actividad(semana: int | None, actividad_id: str, cambios: dict) -> None:
    ediciones = cargar_ediciones(semana)
    actual = ediciones["actividades"].get(actividad_id, {})
    actual.update(cambios)
    ediciones["actividades"][actividad_id] = actual
    guardar_ediciones(semana, ediciones)


def agregar_actividad(semana: int | None, datos: dict) -> dict:
    ediciones = cargar_ediciones(semana)
    nueva = {**datos, "id": f"nueva-{len(ediciones.get('nuevas', [])) + 1}-{datos['frente'][:12]}"}
    ediciones.setdefault("nuevas", []).append(nueva)
    guardar_ediciones(semana, ediciones)
    return nueva


def agregar_causa(semana: int | None, nombre: str) -> None:
    ediciones = cargar_ediciones(semana)
    if nombre and nombre not in ediciones.setdefault("causas_extra", []):
        ediciones["causas_extra"].append(nombre)
    guardar_ediciones(semana, ediciones)
