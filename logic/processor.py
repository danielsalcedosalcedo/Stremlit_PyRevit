# logic/processor.py
# Procesamiento de datos y Curvas S – con vinculación ITEM ↔ Assembly Code
# Desarrollado por Daniel Salcedo - Coordinador BIM

import re

import pandas as pd
import numpy as np


# ─────────────────────────────────────────────────────────────────────────────
# CURVAS S DESDE EXCEL
# ─────────────────────────────────────────────────────────────────────────────

def _agregar_contractual(df: pd.DataFrame, valores) -> None:
    """Agrega la columna 'contractual' (meta contractual acumulada %) si hay datos."""
    if valores is not None and len(valores) == len(df) and any(v for v in valores):
        df["contractual"] = [float(v) for v in valores]


def _promedio_contractual(actividades: dict, raices: list, n: int):
    """Promedio de la meta contractual acumulada de las actividades raíz (None si no hay)."""
    series = [
        np.array(actividades[a]["contractual_acumulado"], dtype=float)
        for a in raices
        if a in actividades and len(actividades[a].get("contractual_acumulado") or []) == n
    ]
    return np.mean(series, axis=0).tolist() if series else None


def calcular_curva_s_semanal(datos_semanal: dict, actividad: str = None) -> pd.DataFrame:
    """
    Curva S semanal desde la hoja 'Avance Semanal' del Excel.
    Si actividad=None, promedia todas las actividades raíz.
    Retorna DataFrame: semana, semana_label, semana_rango, parcial, acumulado
    """
    actividades = datos_semanal["actividades"]
    semanas     = datos_semanal["semanas"]

    if actividad and actividad in actividades:
        d = actividades[actividad]
        df = pd.DataFrame({
            "semana":    semanas,
            "parcial":   d.get("parcial",   [0] * len(semanas)),
            "acumulado": d.get("acumulado", [0] * len(semanas)),
        })
        _agregar_contractual(df, d.get("contractual_acumulado"))
    else:
        raices = _filtrar_actividades_raiz(list(actividades.keys()))
        acum_sum = np.zeros(len(semanas))
        count = 0
        for act in raices:
            if act in actividades:
                a = actividades[act].get("acumulado", [])
                if len(a) == len(semanas):
                    acum_sum += np.array(a)
                    count += 1
        promedio = acum_sum / count if count > 0 else acum_sum
        df = pd.DataFrame({
            "semana":    semanas,
            "parcial":   [0] * len(semanas),
            "acumulado": promedio.tolist(),
        })
        _agregar_contractual(df, _promedio_contractual(actividades, raices, len(semanas)))

    df["semana_label"] = df["semana"].apply(lambda s: str(s).split("\n")[0])
    df["semana_rango"] = df["semana"].apply(
        lambda s: str(s).split("\n")[1] if "\n" in str(s) else ""
    )
    return df


def calcular_curva_s_diaria(datos_diario: dict, actividad: str = None) -> pd.DataFrame:
    """
    Curva S diaria desde la hoja 'Avance Diario' del Excel.
    Retorna DataFrame: fecha, parcial, acumulado
    """
    fechas      = datos_diario["fechas"]
    actividades = datos_diario["actividades"]

    if actividad and actividad in actividades:
        d = actividades[actividad]
        df = pd.DataFrame({
            "fecha":     fechas,
            "parcial":   d.get("parcial",   [0] * len(fechas)),
            "acumulado": d.get("acumulado", [0] * len(fechas)),
        })
        _agregar_contractual(df, d.get("contractual_acumulado"))
    else:
        raices = _filtrar_actividades_raiz(list(actividades.keys()))
        acum_sum = np.zeros(len(fechas))
        count = 0
        for act in raices:
            if act in actividades:
                a = actividades[act].get("acumulado", [])
                if len(a) == len(fechas):
                    acum_sum += np.array(a)
                    count += 1
        promedio = acum_sum / count if count > 0 else acum_sum
        df = pd.DataFrame({
            "fecha":     fechas,
            "parcial":   [0] * len(fechas),
            "acumulado": promedio.tolist(),
        })
        _agregar_contractual(df, _promedio_contractual(actividades, raices, len(fechas)))

    df["fecha"] = pd.to_datetime(df["fecha"], errors="coerce")
    return df


# ─────────────────────────────────────────────────────────────────────────────
# VINCULACIÓN PYREVIT ↔ EXCEL (ITEM = ASSEMBLY CODE)
# ─────────────────────────────────────────────────────────────────────────────

def extraer_unidad_y_cantidad_de_desc(
    assembly_desc, m2=0.0, m3=0.0, ml=0.0, default_qty=1.0, kg=0.0
):
    """
    Determina la unidad objetivo y la cantidad correspondiente según la
    descripción de montaje (o texto equivalente).
    Prioriza las unidades mencionadas en la descripción (m2, m3, ml, unid/ud).
    """
    if not assembly_desc:
        d = ""
    else:
        d = str(assembly_desc).lower().strip()

    if re.search(r"\bkg\b|\bkilogramos?\b", d):
        return "kg", kg

    # Patrones para m2
    if any(pat in d for pat in ["m2", "m²", "sqm", "metro cuadrado", "metros cuadrados"]):
        return "m2", m2

    # Patrones para m3
    if any(pat in d for pat in ["m3", "m³", "cum", "metro cubico", "metros cubicos", "metro cúbico", "metros cúbicos"]):
        return "m3", m3

    # Patrones para ml (metros lineales)
    if any(pat in d for pat in ["ml", "m.l", "linear", "metro lineal", "metros lineales"]):
        return "ml", ml

    # Patrones para unidad / conteo
    if re.search(r"\b(?:un|ud|unid|unidad|unidades|pza|piezas|stk)\b", d):
        return "unid", default_qty

    # Fallback por geometría si no hay unidad explícita en la descripción.
    if m3 > 0:
        return "m3", m3
    elif m2 > 0:
        return "m2", m2
    elif ml > 0:
        return "ml", ml
    else:
        return "unid", default_qty


def _normalizar_unidad(unidad: object) -> str | None:
    """Normaliza etiquetas de unidad BIM a las claves internas del dashboard."""
    text = str(unidad).strip().casefold().replace("²", "2").replace("³", "3")
    aliases = {
        "m2": "m2", "sqm": "m2",
        "m3": "m3", "cum": "m3",
        "ml": "ml", "m.l": "ml",
        "kg": "kg", "kgs": "kg", "kilogram": "kg",
        "kilograms": "kg", "kilogramo": "kg", "kilogramos": "kg",
        "unid": "unid", "ud": "unid", "un": "unid",
        "unidad": "unid", "unidades": "unid",
        "unit": "unid", "units": "unid", "ea": "unid", "pza": "unid",
    }
    return aliases.get(text)


def detectar_unidad_pyrevit(grupo: pd.DataFrame) -> str:
    """Determina la unidad de una partida sin mezclar magnitudes."""
    descripcion = ""
    if "assembly_description" in grupo.columns:
        descripciones = grupo["assembly_description"].dropna().astype(str)
        if not descripciones.empty:
            descripcion = str(descripciones.mode().iloc[0]).casefold()

    if re.search(r"\bkg\b|\bkilogramos?\b|\bkilograms?\b", descripcion):
        return "kg"

    patrones = (
        ("m2", ("m2", "m²", "sqm", "metro cuadrado", "metros cuadrados")),
        ("m3", ("m3", "m³", "cum", "metro cubico", "metros cubicos", "metro cúbico", "metros cúbicos")),
        ("ml", ("ml", "m.l", "linear", "metro lineal", "metros lineales")),
    )
    for unidad, valores in patrones:
        if any(valor in descripcion for valor in valores):
            return unidad
    if re.search(r"\b(?:un|ud|unid|unidad|unidades|pza|piezas|stk)\b", descripcion):
        return "unid"

    if "unidad" in grupo.columns:
        unidades = grupo["unidad"].dropna().astype(str).str.strip().str.casefold()
        if not unidades.empty:
            unidad = _normalizar_unidad(unidades.mode().iloc[0])
            if unidad:
                return unidad

    for unidad in ("kg", "m2", "m3", "ml"):
        if unidad in grupo.columns:
            cantidad = pd.to_numeric(grupo[unidad], errors="coerce").fillna(0)
            if cantidad.sum() > 0:
                return unidad
    return "unid"


def extraer_cantidad_pyrevit(grupo: pd.DataFrame, unidad: str) -> pd.Series:
    """Retorna únicamente la magnitud elegida para cada elemento de la partida."""
    if unidad == "unid":
        return pd.Series(1.0, index=grupo.index)
    if unidad in grupo.columns:
        return pd.to_numeric(grupo[unidad], errors="coerce").fillna(0.0)
    if "cantidad_total" in grupo.columns:
        if "unidad" in grupo.columns:
            matching_units = grupo["unidad"].map(_normalizar_unidad).eq(unidad)
            if matching_units.any():
                return pd.to_numeric(
                    grupo["cantidad_total"], errors="coerce"
                ).fillna(0.0).where(matching_units, 0.0)
        elif detectar_unidad_pyrevit(grupo) == unidad:
            return pd.to_numeric(grupo["cantidad_total"], errors="coerce").fillna(0.0)
    return pd.Series(0.0, index=grupo.index)


def vincular_item_pyrevit(df_datos: pd.DataFrame, df_pyrevit: pd.DataFrame) -> pd.DataFrame:
    """
    Une la hoja 'Datos' del Excel con los datos de PyRevit usando
    ITEM (Excel) = assembly_code (PyRevit).
    Ordena el resultado por 'assembly_description' / 'Nombre de tarea'.

    Retorna DataFrame con columnas:
      ITEM, Nombre de tarea, Comienzo, Fin,
      cantidad_total_revit, cantidad_ejecutada, pct_ejecutado,
      unidad, elementos_total, elementos_ejecutados
    """
    if df_datos is None or df_pyrevit is None:
        return pd.DataFrame()

    if "ITEM" not in df_datos.columns:
        raise ValueError("La hoja 'Datos' no tiene columna 'ITEM'.")
    if "assembly_code" not in df_pyrevit.columns:
        raise ValueError("Los datos PyRevit no tienen columna 'assembly_code'.")

    # Agrupar PyRevit por assembly_code
    agg = _agrupar_por_assembly_code(df_pyrevit)

    # Merge con datos del Excel
    df_merge = df_datos.merge(
        agg,
        left_on="ITEM",
        right_on="assembly_code",
        how="left"
    )

    # Rellenar NaN en columnas numéricas
    for col in ["cantidad_total_revit", "cantidad_ejecutada",
                "pct_ejecutado", "elementos_total", "elementos_ejecutados"]:
        if col in df_merge.columns:
            df_merge[col] = df_merge[col].fillna(0)

    if "pct_ejecutado" in df_merge.columns:
        df_merge["pct_ejecutado"] = df_merge["pct_ejecutado"].round(2)

    # Ordenar por Descripción de Montaje o Nombre de tarea si está presente
    if "assembly_description" in df_merge.columns and df_merge["assembly_description"].notna().any():
        df_merge["sort_key"] = df_merge["assembly_description"].fillna(df_merge.get("Nombre de tarea", ""))
        df_merge = df_merge.sort_values(by=["sort_key", "ITEM"]).drop(columns=["sort_key"])
    elif "Nombre de tarea" in df_merge.columns:
        df_merge = df_merge.sort_values(by=["Nombre de tarea", "ITEM"])
    elif "ITEM" in df_merge.columns:
        df_merge = df_merge.sort_values(by="ITEM")

    return df_merge


def _agrupar_por_assembly_code(df_pyrevit: pd.DataFrame) -> pd.DataFrame:
    """
    Agrupa los elementos de PyRevit por assembly_code.
    Determina las cantidades según la unidad expresada en la descripción de montaje.
    Calcula: cantidad_total_revit, cantidad_ejecutada, pct_ejecutado,
             elementos_total, elementos_ejecutados, unidad, assembly_description
    """
    if df_pyrevit.empty:
        return pd.DataFrame()

    tiene_ejecutado = "ejecutado" in df_pyrevit.columns
    tiene_cantidad  = "cantidad_total" in df_pyrevit.columns
    tiene_desc      = "assembly_description" in df_pyrevit.columns

    grupos = df_pyrevit.groupby("assembly_code")
    rows = []

    for code, grp in grupos:
        row = {"assembly_code": code}
        row["elementos_total"] = len(grp)

        # Descripción del montaje
        if tiene_desc:
            mode_desc = grp["assembly_description"].mode()
            desc = mode_desc.iloc[0] if not mode_desc.empty else ""
        else:
            desc = ""
        row["assembly_description"] = desc

        if tiene_ejecutado:
            ejec = grp[grp["ejecutado"] == True]
            row["elementos_ejecutados"] = len(ejec)
        else:
            ejec = pd.DataFrame()
            row["elementos_ejecutados"] = 0

        # Mantener la unidad del montaje, aunque el elemento tenga otras métricas geométricas.
        has_specific_metrics = any(c in grp.columns for c in ["m2", "m3", "ml"])
        if has_specific_metrics or tiene_cantidad:
            u_det = detectar_unidad_pyrevit(grp)
            total_qty = float(extraer_cantidad_pyrevit(grp, u_det).sum())
            ejec_qty = float(extraer_cantidad_pyrevit(ejec, u_det).sum())
            row["unidad"] = u_det
            row["cantidad_total_revit"] = round(total_qty, 3)
            row["cantidad_ejecutada"]   = round(ejec_qty, 3)
            row["pct_ejecutado"] = round(ejec_qty / total_qty * 100, 2) if total_qty > 0 else 0.0
        else:
            row["cantidad_total_revit"] = 0.0
            row["cantidad_ejecutada"]   = 0.0
            row["unidad"] = "-"
            if row["elementos_total"] > 0:
                row["pct_ejecutado"] = round(row["elementos_ejecutados"] / row["elementos_total"] * 100, 2)
            else:
                row["pct_ejecutado"] = 0.0

        rows.append(row)

    res_df = pd.DataFrame(rows)
    if not res_df.empty and "assembly_description" in res_df.columns:
        res_df = res_df.sort_values(by=["assembly_description", "assembly_code"])
    return res_df


def _detectar_columna_cantidad(df: pd.DataFrame) -> str:
    """
    Detecta qué columna de cantidad usar para el cálculo real de la curva S.
    Prioriza m2/m3/ml según la descripción de montaje (assembly_description).
    Fallback: cantidad_total.
    """
    desc = ""
    if "assembly_description" in df.columns:
        modos = df["assembly_description"].dropna()
        if not modos.empty:
            desc = str(modos.mode().iloc[0]).lower().strip()

    tiene_m2  = "m2"  in df.columns and df["m2"].sum()  > 0
    tiene_m3  = "m3"  in df.columns and df["m3"].sum()  > 0
    tiene_ml  = "ml"  in df.columns and df["ml"].sum()  > 0
    tiene_kg  = "kg"  in df.columns and df["kg"].sum()  > 0
    tiene_qty = "cantidad_total" in df.columns

    # Decidir por descripción
    if re.search(r"\bkg\b|\bkilogramos?\b|\bkilograms?\b", desc):
        if tiene_kg:
            return "kg"
        if tiene_qty:
            return "cantidad_total"
    if any(p in desc for p in ["[m2]", "m2", "m²", "sqm", "metro cuadrado"]):
        if tiene_m2:  return "m2"
    if any(p in desc for p in ["[m3]", "m3", "m³", "cum", "metro cubico", "metro cúbico"]):
        if tiene_m3:  return "m3"
    if any(p in desc for p in ["[ml]", "ml", "m.l", "linear", "metro lineal"]):
        if tiene_ml:  return "ml"

    if "unidad" in df.columns:
        unidades = df["unidad"].dropna().map(_normalizar_unidad)
        if not unidades.empty and unidades.mode().iloc[0] == "kg":
            if tiene_kg:
                return "kg"
            if tiene_qty:
                return "cantidad_total"

    # Fallback geométrico
    if tiene_kg:  return "kg"
    if tiene_m2:  return "m2"
    if tiene_m3:  return "m3"
    if tiene_ml:  return "ml"
    if tiene_qty: return "cantidad_total"
    return None


def calcular_cantidad_referencia_pyrevit(df_pyrevit: pd.DataFrame) -> float:
    """Retorna la cantidad BIM total usando la misma unidad de la curva real."""
    if df_pyrevit is None or df_pyrevit.empty:
        return 0.0

    col_qty = _detectar_columna_cantidad(df_pyrevit)
    if col_qty is None:
        return 0.0

    return float(pd.to_numeric(df_pyrevit[col_qty], errors="coerce").fillna(0).sum())


def _parse_fecha_contractual(value) -> pd.Timestamp:
    """Acepta fechas reales o texto tipo 'lun 21-09-26' (día-mes-año de 2 dígitos)."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return pd.NaT
    if isinstance(value, str):
        m = re.search(r"(\d{1,2})-(\d{1,2})-(\d{2,4})", value)
        if not m:
            return pd.NaT
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        y += 2000 if y < 100 else 0
        try:
            return pd.Timestamp(year=y, month=mo, day=d)
        except ValueError:
            return pd.NaT
    return pd.to_datetime(value, errors="coerce")


def calcular_comparativo_cantidades_periodo(
    planned_curve: pd.DataFrame,
    real_curve: pd.DataFrame,
    df_pyrevit: pd.DataFrame,
    actividades_programadas: dict[str, dict],
    codigos_actividad: dict[str, str],
    frecuencia: str,
    fecha_corte: pd.Timestamp,
    actividad: str | None = None,
    unidad: str | None = None,
) -> pd.DataFrame:
    """Distribuye cada cantidad BIM entre los días hábiles de su actividad."""
    if planned_curve.empty:
        return pd.DataFrame()

    scheduled_days_by_code: dict[str, list[pd.Timestamp]] = {}
    contract_days_by_code: dict[str, list[pd.Timestamp]] = {}
    chart_start = pd.Timestamp("2026-08-24")
    for name, details in actividades_programadas.items():
        if actividad and name != actividad:
            continue

        code = str(codigos_actividad.get(name) or details.get("item") or "").strip()
        if not code:
            continue

        c_start = _parse_fecha_contractual(details.get("inicio_contractual"))
        c_end = _parse_fecha_contractual(details.get("fin_contractual"))
        if pd.notna(c_start) and pd.notna(c_end) and c_end >= c_start:
            contract_days_by_code.setdefault(code, []).extend(
                pd.bdate_range(start=c_start.normalize(), end=c_end.normalize()).tolist()
            )

        start = pd.to_datetime(details.get("inicio"), errors="coerce")
        duration_value = pd.to_numeric(details.get("dias"), errors="coerce")
        if pd.isna(start) or pd.isna(duration_value) or duration_value <= 0:
            continue

        duration = int(round(float(duration_value)))
        if duration <= 0:
            continue
        workdays = pd.bdate_range(start=start.normalize(), periods=duration)
        scheduled_days_by_code.setdefault(code, []).extend(workdays.tolist())

    planned_by_date: dict[pd.Timestamp, dict[str, float]] = {}
    contract_by_date: dict[pd.Timestamp, dict[str, float]] = {}
    if "assembly_code" in df_pyrevit.columns:
        assembly_codes = df_pyrevit["assembly_code"].astype(str).str.strip()
        for code, workdays in scheduled_days_by_code.items():
            matching_elements = df_pyrevit.loc[assembly_codes == code]
            if matching_elements.empty or not workdays:
                continue

            item_unit = unidad or detectar_unidad_pyrevit(matching_elements)
            if item_unit not in {"m2", "m3", "ml", "kg", "unid"}:
                continue
            quantity_unit = "unidades" if item_unit == "unid" else item_unit
            quantity_total = float(
                extraer_cantidad_pyrevit(matching_elements, item_unit).sum()
            )
            quantity_per_day = quantity_total / len(workdays)
            for workday in workdays:
                day = pd.Timestamp(workday).normalize()
                if day < chart_start:
                    continue
                day_values = planned_by_date.setdefault(day, {})
                day_values[quantity_unit] = (
                    day_values.get(quantity_unit, 0.0) + quantity_per_day
                )

        # Meta contractual: misma cantidad BIM repartida entre los días hábiles
        # entre "Inicio Contractual" y "Fin Contractual".
        for code, workdays in contract_days_by_code.items():
            matching_elements = df_pyrevit.loc[assembly_codes == code]
            if matching_elements.empty or not workdays:
                continue
            item_unit = unidad or detectar_unidad_pyrevit(matching_elements)
            if item_unit not in {"m2", "m3", "ml", "kg", "unid"}:
                continue
            quantity_unit = "unidades" if item_unit == "unid" else item_unit
            quantity_total = float(
                extraer_cantidad_pyrevit(matching_elements, item_unit).sum()
            )
            quantity_per_day = quantity_total / len(workdays)
            for workday in workdays:
                day = pd.Timestamp(workday).normalize()
                if day < chart_start:
                    continue
                day_values = contract_by_date.setdefault(day, {})
                day_values[quantity_unit] = day_values.get(quantity_unit, 0.0) + quantity_per_day

    real_by_date: dict[pd.Timestamp, dict[str, float]] = {}
    if unidad in {"m2", "m3", "ml", "kg", "unid"}:
        quantity_unit = "unidades" if unidad == "unid" else unidad
        for _, row in real_curve.iterrows():
            day = pd.to_datetime(row["fecha"], errors="coerce")
            if pd.isna(day):
                continue
            day = day.normalize()
            day_values = real_by_date.setdefault(day, {})
            day_values[quantity_unit] = day_values.get(quantity_unit, 0.0) + float(
                row["cantidad_ejecutada_periodo"]
            )

    unit_labels = {
        "m2": "m²",
        "m3": "m³",
        "ml": "ml",
        "kg": "Kg",
        "unidades": "unidades",
    }

    if frecuencia == "D":
        planned_dates = pd.to_datetime(planned_curve["fecha"], errors="coerce").dropna()
        period_start = min(
            [chart_start, *real_by_date]
        )
        all_dates = [period_start, planned_dates.max().normalize()]
        all_dates.extend(real_by_date)
        all_dates.extend(contract_by_date)
        period_end = max(all_dates)
        periods = pd.date_range(period_start, period_end, freq="D")
        period_labels = periods.strftime("%d-%m-%Y")
        period_planned = [planned_by_date.get(period, {}) for period in periods]
        period_actual = [real_by_date.get(period, {}) for period in periods]
        period_contract = [contract_by_date.get(period, {}) for period in periods]
    else:
        months = {
            "ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
            "jul": 7, "ago": 8, "sep": 9, "oct": 10, "nov": 11, "dic": 12,
        }
        bounds = []
        for week_range in planned_curve.get(
            "semana_rango", pd.Series("", index=planned_curve.index)
        ):
            match = re.search(
                r"(\d{1,2})-([a-zñ]{3})\s+al\s+(\d{1,2})-([a-zñ]{3})",
                str(week_range).lower(),
            )
            if not match:
                bounds.append((None, None))
                continue

            start_day, start_month, end_day, end_month = match.groups()
            start_month_num = months.get(start_month)
            end_month_num = months.get(end_month)
            if start_month_num is None or end_month_num is None:
                bounds.append((None, None))
                continue

            start_year = fecha_corte.year
            start_date = pd.Timestamp(start_year, start_month_num, int(start_day))
            if start_date.date() > fecha_corte.date() + pd.Timedelta(days=180):
                start_year -= 1
            elif start_date.date() < fecha_corte.date() - pd.Timedelta(days=180):
                start_year += 1
            end_year = start_year + int(end_month_num < start_month_num)
            bounds.append((
                pd.Timestamp(start_year, start_month_num, int(start_day)),
                pd.Timestamp(end_year, end_month_num, int(end_day)),
            ))

        schedule_labels = (
            planned_curve["semana_label"].astype(str).tolist()
            if "semana_label" in planned_curve.columns
            else []
        )
        labels_by_start = {
            start.normalize(): schedule_labels[index]
            for index, (start, _) in enumerate(bounds)
            if start is not None and index < len(schedule_labels)
        }
        actual_by_start: dict[pd.Timestamp, dict[str, float]] = {}
        for actual_date, quantities in real_by_date.items():
            week_start = (
                actual_date - pd.Timedelta(days=actual_date.weekday())
            ).normalize()
            week_values = actual_by_start.setdefault(week_start, {})
            for unit, amount in quantities.items():
                week_values[unit] = week_values.get(unit, 0.0) + amount

        scheduled_starts = list(labels_by_start)
        actual_starts = list(actual_by_start)
        planned_starts = [
            (day - pd.Timedelta(days=day.weekday())).normalize()
            for day in [*planned_by_date, *contract_by_date]
        ]
        fixed_start = pd.Timestamp("2026-08-24")
        fixed_week_start = (
            fixed_start - pd.Timedelta(days=fixed_start.weekday())
        ).normalize()
        all_starts = [fixed_week_start] + scheduled_starts + actual_starts + planned_starts
        if not all_starts:
            return pd.DataFrame(columns=[
                "periodo", "cantidad_programada", "cantidad_real"
            ])

        first_week = min(all_starts)
        last_week = max(all_starts)
        week_starts = pd.date_range(first_week, last_week, freq="7D")
        first_scheduled_week = min(scheduled_starts) if scheduled_starts else None
        first_label_match = (
            re.search(r"(\d+)$", labels_by_start[first_scheduled_week])
            if first_scheduled_week is not None
            else None
        )
        first_week_number = int(first_label_match.group(1)) if first_label_match else None

        period_labels = []
        period_planned = []
        period_actual = []
        period_contract = []
        for week_start in week_starts:
            period_end = week_start + pd.Timedelta(days=6)
            label = labels_by_start.get(week_start)
            if (
                label is None
                and first_scheduled_week is not None
                and first_week_number is not None
            ):
                offset = (week_start - first_scheduled_week).days // 7
                week_number = first_week_number + offset
                if week_number > 0:
                    label = f"S{week_number:02d}"
            if label is None:
                label = f"{week_start:%d-%b} al {period_end:%d-%b}"
            period_labels.append(label)
            week_planned: dict[str, float] = {}
            for day, quantities in planned_by_date.items():
                if week_start <= day <= period_end:
                    for unit, quantity in quantities.items():
                        week_planned[unit] = week_planned.get(unit, 0.0) + quantity
            period_planned.append(week_planned)
            week_contract: dict[str, float] = {}
            for day, quantities in contract_by_date.items():
                if week_start <= day <= period_end:
                    for unit, quantity in quantities.items():
                        week_contract[unit] = week_contract.get(unit, 0.0) + quantity
            period_contract.append(week_contract)
            period_actual.append(actual_by_start.get(week_start, {}))

    units = sorted({
        unit
        for values in [*period_planned, *period_actual, *period_contract]
        for unit in values
    })
    result = pd.DataFrame({"periodo": period_labels})
    for unit in units:
        result[f"cantidad_programada_{unit}"] = [
            quantities.get(unit, 0.0) for quantities in period_planned
        ]
        result[f"cantidad_real_{unit}"] = [
            quantities.get(unit, 0.0) for quantities in period_actual
        ]
        if contract_by_date:
            result[f"cantidad_contractual_{unit}"] = [
                quantities.get(unit, 0.0) for quantities in period_contract
            ]
    result.attrs["unidades"] = {
        unit: unit_labels[unit] for unit in units
    }
    return result


def generar_reporte_diario_partidas(
    df_pyrevit: pd.DataFrame,
    actividades_programadas: dict[str, dict],
    codigos_actividad: dict[str, str],
    fecha_inicio: pd.Timestamp,
    fecha_fin: pd.Timestamp,
) -> dict[str, pd.DataFrame]:
    """Genera una hoja diaria por partida con cantidad BIM y distribución Gantt."""
    start_date = pd.Timestamp(fecha_inicio).normalize()
    end_date = pd.Timestamp(fecha_fin).normalize()
    if start_date > end_date:
        raise ValueError("La fecha inicial del reporte no puede ser posterior a la fecha final.")

    dates = pd.date_range(start_date, end_date, freq="D")
    if "assembly_code" not in df_pyrevit.columns:
        return {}

    normalized_codes = df_pyrevit["assembly_code"].astype(str).str.strip()
    reports = {}
    exported_codes = set()
    for name, details in actividades_programadas.items():
        code = str(codigos_actividad.get(name) or details.get("item") or "").strip()
        if not code or code in exported_codes:
            continue

        item = df_pyrevit.loc[normalized_codes == code]
        if item.empty:
            continue
        quantity_column = _detectar_columna_cantidad(item)
        if quantity_column is None:
            continue
        total_quantity = float(
            pd.to_numeric(item[quantity_column], errors="coerce").fillna(0).sum()
        )
        if total_quantity <= 0:
            continue

        scheduled_quantity_by_date: dict[pd.Timestamp, float] = {}
        activity_start = pd.to_datetime(details.get("inicio"), errors="coerce")
        duration_value = pd.to_numeric(details.get("dias"), errors="coerce")
        if (
            pd.notna(activity_start)
            and pd.notna(duration_value)
            and duration_value > 0
        ):
            duration = int(round(float(duration_value)))
            workdays = pd.bdate_range(
                start=activity_start.normalize(),
                periods=duration,
            )
            if duration:
                daily_quantity = total_quantity / duration
                for workday in workdays:
                    day = pd.Timestamp(workday).normalize()
                    if start_date <= day <= end_date:
                        scheduled_quantity_by_date[day] = daily_quantity

        actual_quantity_by_date: dict[pd.Timestamp, float] = {}
        actual_curve = calcular_curva_s_real_pyrevit(
            item,
            frecuencia="D",
            fecha_corte=end_date,
            unidad=detectar_unidad_pyrevit(item),
        )
        if not actual_curve.empty:
            for _, row in actual_curve.iterrows():
                day = pd.to_datetime(row["fecha"], errors="coerce")
                if pd.isna(day):
                    continue
                day = day.normalize()
                if start_date <= day <= end_date:
                    actual_quantity_by_date[day] = float(
                        row["cantidad_ejecutada_periodo"]
                    )

        scheduled = [scheduled_quantity_by_date.get(day, 0.0) for day in dates]
        actual = [actual_quantity_by_date.get(day, 0.0) for day in dates]
        report = pd.DataFrame({
            "Fecha": dates,
            "Avance programado (%)": [
                quantity / total_quantity * 100 for quantity in scheduled
            ],
            "Avance programado (cantidad)": scheduled,
            "Avance real (%)": [
                quantity / total_quantity * 100 for quantity in actual
            ],
            "Avance real (cantidad)": actual,
        })
        report.attrs["codigo_partida"] = code
        report.attrs["nombre_partida"] = name
        reports[code] = report
        exported_codes.add(code)

    return reports


def calcular_curva_s_real_pyrevit(df_pyrevit: pd.DataFrame,
                                   df_datos: pd.DataFrame = None,
                                   frecuencia: str = "D",
                                   fecha_corte: pd.Timestamp = None,
                                   unidad: str = None) -> pd.DataFrame:
    """
    Genera la Curva S real desde PyRevit.

    Usa la columna de cantidad correcta (m2 / m3 / ml / cantidad_total) según
    la descripción de montaje, exactamente igual que _agrupar_por_assembly_code.

    Parámetros:
      frecuencia: "D" = diario, "W" = semanal (fin de semana)
      fecha_corte: filtra hasta esta fecha inclusive
      unidad: categoría BIM para una curva global homogénea.
    """
    if df_pyrevit is None or df_pyrevit.empty:
        return pd.DataFrame()
    if "ejecutado" not in df_pyrevit.columns:
        return pd.DataFrame()

    if unidad is not None:
        if unidad not in {"m2", "m3", "ml", "kg", "unid"}:
            raise ValueError(f"Unidad de curva no soportada: {unidad}")
        if "assembly_code" not in df_pyrevit.columns:
            return pd.DataFrame()
        grupos = []
        for _, grupo in df_pyrevit.groupby("assembly_code", dropna=True):
            unidad_grupo = detectar_unidad_pyrevit(grupo)
            if unidad_grupo != unidad:
                continue
            grupo_medible = grupo.copy()
            grupo_medible["_cantidad_curva"] = extraer_cantidad_pyrevit(
                grupo, unidad
            )
            grupos.append(grupo_medible)
        if not grupos:
            return pd.DataFrame()
        df_medicion = pd.concat(grupos)
        columna_cantidad = "_cantidad_curva"
    else:
        columna_cantidad = _detectar_columna_cantidad(df_pyrevit)
        if columna_cantidad is None:
            return pd.DataFrame()
        df_medicion = df_pyrevit

    # El denominador incluye todos los elementos del alcance y la unidad elegida.
    total_ref = float(
        pd.to_numeric(df_medicion[columna_cantidad], errors="coerce")
        .fillna(0).sum()
    )

    # Filtrar solo ejecutados
    df_ejec = df_medicion[df_medicion["ejecutado"] == True].copy()
    if df_ejec.empty:
        return pd.DataFrame()

    # Manejo robusto de fechas — parseo día primero (DD-MM-YYYY) y fallback a ei_fecha_ejecucion
    if "fecha" in df_ejec.columns:
        df_ejec["fecha"] = pd.to_datetime(df_ejec["fecha"], format="mixed", dayfirst=True, errors="coerce")
        if "ei_fecha_ejecucion" in df_ejec.columns:
            df_ejec["fecha"] = df_ejec["fecha"].fillna(pd.to_datetime(df_ejec["ei_fecha_ejecucion"], format="mixed", dayfirst=True, errors="coerce"))
        min_date = df_ejec["fecha"].dropna().min()
        if pd.isna(min_date):
            min_date = pd.Timestamp.now().floor("D")
        df_ejec["fecha"] = df_ejec["fecha"].fillna(min_date)
    elif "ei_fecha_ejecucion" in df_ejec.columns:
        df_ejec["fecha"] = pd.to_datetime(df_ejec["ei_fecha_ejecucion"], format="mixed", dayfirst=True, errors="coerce")
        min_date = df_ejec["fecha"].dropna().min()
        if pd.isna(min_date):
            min_date = pd.Timestamp.now().floor("D")
        df_ejec["fecha"] = df_ejec["fecha"].fillna(min_date)
    else:
        df_ejec["fecha"] = pd.Timestamp.now().floor("D")

    # Filtrar hasta fecha de corte si aplica
    if fecha_corte is not None:
        df_ejec = df_ejec[df_ejec["fecha"] <= pd.to_datetime(fecha_corte)]
        if df_ejec.empty:
            return pd.DataFrame()

    # Agrupar por período usando la columna de cantidad correcta
    agrupado = df_ejec.groupby(
        pd.Grouper(key="fecha", freq=frecuencia)
    )[columna_cantidad].sum().reset_index()
    agrupado.columns = ["fecha", "cantidad_ejecutada_periodo"]

    agrupado = agrupado[agrupado["cantidad_ejecutada_periodo"] > 0]
    agrupado = agrupado.sort_values("fecha").reset_index(drop=True)
    agrupado["cantidad_ejecutada_acum"] = agrupado["cantidad_ejecutada_periodo"].cumsum()

    # % acumulado real
    if total_ref > 0:
        agrupado["pct_ejecutado_acum"] = (
            agrupado["cantidad_ejecutada_acum"] / total_ref * 100
        ).clip(0, 100).round(2)
    else:
        max_val = agrupado["cantidad_ejecutada_acum"].max()
        agrupado["pct_ejecutado_acum"] = (
            agrupado["cantidad_ejecutada_acum"] / max_val * 100
        ).clip(0, 100).round(2) if max_val > 0 else 0.0

    return agrupado


def tabla_avance_por_item(df_vinculado: pd.DataFrame,
                           df_pyrevit: pd.DataFrame = None) -> pd.DataFrame:
    """
    Genera tabla de control de avance por ITEM con semáforo de estado.
    Columnas: ITEM, Nombre, Inicio, Fin, Unidad, Total Revit, Ejecutado, % Avance, Estado
    """
    if df_vinculado is None or df_vinculado.empty:
        return pd.DataFrame()

    cols_mostrar = []
    for c in ["ITEM", "Nombre de tarea", "Comienzo", "Fin",
               "unidad", "cantidad_total_revit", "cantidad_ejecutada",
               "pct_ejecutado", "elementos_total", "elementos_ejecutados"]:
        if c in df_vinculado.columns:
            cols_mostrar.append(c)

    df_tabla = df_vinculado[cols_mostrar].copy()

    # Renombrar para display
    rename = {
        "Nombre de tarea":      "Actividad",
        "Comienzo":             "Inicio",
        "unidad":               "Unidad",
        "cantidad_total_revit": "Total (Revit)",
        "cantidad_ejecutada":   "Ejecutado",
        "pct_ejecutado":        "% Avance",
        "elementos_total":      "Elem. Total",
        "elementos_ejecutados": "Elem. Ejec.",
    }
    df_tabla = df_tabla.rename(columns={k: v for k, v in rename.items() if k in df_tabla.columns})

    # Semáforo
    if "% Avance" in df_tabla.columns:
        def _estado(p):
            if p == 0:    return "⬜ Sin inicio"
            if p < 25:    return "🔴 Crítico"
            if p < 75:    return "🟡 En progreso"
            if p < 100:   return "🟢 Avanzado"
            return             "✅ Completado"
        df_tabla["Estado"] = df_tabla["% Avance"].apply(_estado)

    # Formato fechas
    for col in ["Inicio", "Fin"]:
        if col in df_tabla.columns:
            df_tabla[col] = pd.to_datetime(df_tabla[col], errors="coerce").dt.strftime("%d-%m-%Y")

    return df_tabla


def avance_por_nivel_pyrevit(df_pyrevit: pd.DataFrame) -> pd.DataFrame:
    """
    Calcula avance ejecutado por nivel/piso desde PyRevit.
    Retorna: nivel, cantidad_total, cantidad_ejecutada, pct_ejecutado, elementos_total, elementos_ejec
    """
    if "nivel" not in df_pyrevit.columns:
        return pd.DataFrame()

    tiene_cantidad = "cantidad_total" in df_pyrevit.columns
    tiene_ejec     = "ejecutado" in df_pyrevit.columns
    rows = []

    for nivel, grp in df_pyrevit.groupby("nivel"):
        row = {"nivel": nivel, "elementos_total": len(grp)}
        ejec = grp[grp["ejecutado"] == True] if tiene_ejec else pd.DataFrame()
        row["elementos_ejec"] = len(ejec)

        if tiene_cantidad:
            total = grp["cantidad_total"].sum()
            ejec_qty = ejec["cantidad_total"].sum() if not ejec.empty else 0.0
            row["cantidad_total"]    = round(total, 3)
            row["cantidad_ejecutada"] = round(ejec_qty, 3)
            row["pct_ejecutado"] = round(ejec_qty / total * 100, 2) if total > 0 else 0.0
        else:
            row["cantidad_total"]    = 0.0
            row["cantidad_ejecutada"] = 0.0
            row["pct_ejecutado"] = round(len(ejec) / len(grp) * 100, 2) if len(grp) > 0 else 0.0

        rows.append(row)

    return pd.DataFrame(rows).sort_values("pct_ejecutado", ascending=False)


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _filtrar_actividades_raiz(nombres: list) -> list:
    if not nombres:
        return []
    profundidades = {n: n.count("/") for n in nombres}
    min_prof = min(profundidades.values())
    return [n for n, p in profundidades.items() if p == min_prof]


def obtener_lista_actividades(datos: dict) -> list:
    if "actividades" in datos:
        return list(datos["actividades"].keys())
    return []


def kpis_semanal(df: pd.DataFrame, semana_actual_idx: int = -1) -> dict:
    if df.empty:
        return {}
    idx = semana_actual_idx if semana_actual_idx >= 0 else len(df) - 1
    idx = min(idx, len(df) - 1)
    prog_actual  = df["acumulado"].iloc[idx]
    prog_total   = df["acumulado"].max()
    semana_label = df["semana_label"].iloc[idx] if "semana_label" in df.columns else f"S{idx+1}"
    return {
        "avance_actual_%":  round(prog_actual, 1),
        "avance_total_%":   round(prog_total, 1),
        "semana_actual":    semana_label,
        "semanas_totales":  len(df),
    }
