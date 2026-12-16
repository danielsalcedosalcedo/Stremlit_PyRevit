// Cálculos del Last Planner. Solo operan sobre los datos del plan; no inventan valores.

export const UMBRAL_OK = 100;
export const UMBRAL_ALERTA = 80;

// % de cumplimiento de una actividad: realizada / Last Planner. Sin meta, no hay porcentaje.
export function pctOf(act) {
  if (!act.cantidad_lp || act.cantidad_lp <= 0) return null;
  return Math.min(100, ((act.cantidad_realizada || 0) / act.cantidad_lp) * 100);
}

export function semaforo(pct) {
  if (pct === null) return "sin_meta";
  if (pct >= UMBRAL_OK) return "ok";
  if (pct >= UMBRAL_ALERTA) return "alerta";
  return "critico";
}

// PPC de un conjunto: actividades con meta completadas al 100 % / actividades con meta.
export function resumen(acts) {
  const programadas = acts.filter((a) => a.cantidad_lp > 0);
  const completadas = programadas.filter((a) => pctOf(a) >= UMBRAL_OK);
  return {
    programadas: programadas.length,
    completadas: completadas.length,
    ppc: programadas.length ? (completadas.length / programadas.length) * 100 : null,
  };
}

// Agrupa por un campo (responsable o subcontrato) y calcula el PPC de cada grupo.
export function porCampo(acts, campo, vacio) {
  const grupos = new Map();
  for (const act of acts) {
    const clave = (act[campo] || "").trim() || vacio;
    if (!grupos.has(clave)) grupos.set(clave, []);
    grupos.get(clave).push(act);
  }
  return [...grupos.entries()]
    .map(([nombre, lista]) => ({ nombre, ...resumen(lista) }))
    .filter((g) => g.programadas > 0)
    .sort((a, b) => b.programadas - a.programadas);
}

// Pareto de causas de no cumplimiento: actividades con meta bajo 100 % y causa registrada.
export function paretoCausas(acts) {
  const conteo = new Map();
  for (const act of acts) {
    if (!act.causa || !(act.cantidad_lp > 0) || pctOf(act) >= UMBRAL_OK) continue;
    conteo.set(act.causa, (conteo.get(act.causa) || 0) + 1);
  }
  const total = [...conteo.values()].reduce((s, n) => s + n, 0);
  let acumulado = 0;
  return [...conteo.entries()]
    .sort((a, b) => b[1] - a[1])
    .map(([causa, n]) => {
      acumulado += n;
      return { causa, n, pct: total ? (n / total) * 100 : 0, acumulado: total ? (acumulado / total) * 100 : 0 };
    });
}

// Rango de días al hacer clic: el primer clic fija un día; los siguientes amplían el rango.
export function nuevoRango(inicio, fin, dia) {
  if (inicio === null || inicio === undefined) return { inicio_idx: dia, fin_idx: dia };
  if (dia < inicio) return { inicio_idx: dia, fin_idx: fin };
  if (dia > fin) return { inicio_idx: inicio, fin_idx: dia };
  return { inicio_idx: dia, fin_idx: dia };
}

export const fmt = (value, decimals = 1) =>
  value === null || value === undefined || Number.isNaN(value)
    ? "—"
    : Number(value).toLocaleString("es-CL", { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
