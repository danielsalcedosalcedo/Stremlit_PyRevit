import { useEffect, useMemo, useState } from "react";
import { ArrowLeft, Loader2, Plus } from "lucide-react";
import { fmt, nuevoRango, pctOf, resumen, semaforo } from "./lpMetrics.js";
import LpDashboard from "./LpDashboard.jsx";

const TONO = {
  ok: "bg-emerald-100 text-emerald-800 ring-emerald-300",
  alerta: "bg-amber-100 text-amber-800 ring-amber-300",
  critico: "bg-rose-100 text-rose-800 ring-rose-300",
  sin_meta: "bg-slate-100 text-slate-600 ring-slate-300",
};
const DIAS = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb"];
const CAUSA_NUEVA = "__nueva__";

async function enviar(metodo, ruta, cuerpo) {
  const respuesta = await fetch(ruta, {
    method: metodo,
    headers: cuerpo ? { "Content-Type": "application/json" } : {},
    body: cuerpo ? JSON.stringify(cuerpo) : undefined,
  });
  if (!respuesta.ok) {
    const error = await respuesta.json().catch(() => ({}));
    throw new Error(error.detail || `Error ${respuesta.status} del servidor`);
  }
  return respuesta.json();
}

function Indicador({ titulo, valor, detalle }) {
  return (
    <div className="rounded-xl border border-line bg-white px-4 py-3">
      <div className="text-xs text-muted">{titulo}</div>
      <div className="text-2xl font-extrabold leading-tight">{valor}</div>
      {detalle && <div className="text-xs text-muted">{detalle}</div>}
    </div>
  );
}

function Pill({ pct }) {
  const estado = semaforo(pct);
  return (
    <span className={`inline-flex min-w-[4.5rem] justify-center rounded-md px-2 py-0.5 text-xs font-bold ring-1 ${TONO[estado]}`}>
      {pct === null ? "sin meta" : `${fmt(pct, 0)} %`}
    </span>
  );
}

// Celda editable que guarda al salir del campo.
function Campo({ valor, onGuardar, numero = false, ancho = "w-full", placeholder = "" }) {
  const [borrador, setBorrador] = useState(valor ?? "");
  useEffect(() => setBorrador(valor ?? ""), [valor]);
  return (
    <input
      className={`${ancho} rounded border border-transparent bg-transparent px-1.5 py-1 text-sm hover:border-line focus:border-brand focus:bg-white`}
      type={numero ? "number" : "text"}
      step={numero ? "any" : undefined}
      value={borrador}
      placeholder={placeholder}
      onChange={(e) => setBorrador(e.target.value)}
      onBlur={() => {
        const nuevo = numero ? (borrador === "" ? null : Number(borrador)) : borrador.trim();
        if (nuevo !== (valor ?? null) && !(numero && Number.isNaN(nuevo))) onGuardar(nuevo);
      }}
    />
  );
}

function Gantt({ act, onCambio }) {
  return (
    <div className="flex gap-1" role="group" aria-label="Días programados de la actividad">
      {DIAS.map((nombre, dia) => {
        const activo = act.inicio_idx !== null && act.inicio_idx !== undefined && dia >= act.inicio_idx && dia <= act.fin_idx;
        return (
          <button
            key={nombre}
            type="button"
            onClick={() => onCambio(nuevoRango(act.inicio_idx, act.fin_idx, dia))}
            aria-pressed={activo}
            title={`${nombre}: día ${dia + 1} de la semana`}
            className={`h-7 w-9 cursor-pointer rounded text-[11px] font-bold ${activo ? "bg-brand text-white" : "bg-canvas text-muted hover:bg-sky-100"}`}
          >
            {nombre}
          </button>
        );
      })}
    </div>
  );
}

function FilaActividad({ act, catalogo, onCambio, onNuevaCausa }) {
  const pct = pctOf(act);
  return (
    <tr className="border-t border-line align-middle">
      <td className="min-w-[16rem] py-1 pl-2 pr-1 text-sm font-semibold">{act.actividad}</td>
      <td className="w-20"><Campo valor={act.unidad} onGuardar={(v) => onCambio({ unidad: v })} ancho="w-20" /></td>
      <td className="min-w-[10rem]"><Campo valor={act.responsable} onGuardar={(v) => onCambio({ responsable: v })} placeholder="Sin responsable" /></td>
      <td className="min-w-[9rem]"><Campo valor={act.subcontrato} onGuardar={(v) => onCambio({ subcontrato: v })} placeholder="Sin subcontrato" /></td>
      <td className="w-24"><Campo valor={act.cantidad_lp} numero onGuardar={(v) => onCambio({ cantidad_lp: v })} /></td>
      <td className="w-24"><Campo valor={act.cantidad_realizada} numero onGuardar={(v) => onCambio({ cantidad_realizada: v })} /></td>
      <td className="w-28 text-center"><Pill pct={pct} /></td>
      <td className="px-2"><Gantt act={act} onCambio={onCambio} /></td>
      <td className="min-w-[13rem] pr-2">
        {pct !== null && pct >= 100 ? (
          <span className="text-xs text-muted">Completada</span>
        ) : (
          <select
            className="w-full rounded border border-line bg-white px-1.5 py-1 text-sm"
            value={act.causa || ""}
            onChange={(e) => {
              if (e.target.value === CAUSA_NUEVA) return onNuevaCausa(act);
              onCambio({ causa: e.target.value || null });
            }}
          >
            <option value="">— sin causa —</option>
            {catalogo.map((c) => <option key={c} value={c}>{c}</option>)}
            <option value={CAUSA_NUEVA}>+ Agregar causa…</option>
          </select>
        )}
      </td>
    </tr>
  );
}

function FormularioNueva({ frente, onAgregada }) {
  const vacio = { actividad: "", unidad: "", responsable: "", subcontrato: "", cantidad_lp: "" };
  const [datos, setDatos] = useState(vacio);
  const [error, setError] = useState("");
  const enviarNueva = async () => {
    if (!datos.actividad.trim()) return setError("Escribe el nombre de la actividad.");
    try {
      const nueva = await enviar("POST", "/api/lp/actividad", {
        frente: frente.nombre,
        grupo: "",
        actividad: datos.actividad.trim(),
        unidad: datos.unidad.trim(),
        responsable: datos.responsable.trim(),
        subcontrato: datos.subcontrato.trim(),
        cantidad_lp: datos.cantidad_lp === "" ? null : Number(datos.cantidad_lp),
      });
      onAgregada(nueva);
      setDatos(vacio);
      setError("");
    } catch (e) {
      setError(e.message);
    }
  };
  return (
    <div className="flex flex-wrap items-end gap-2 border-t border-line bg-canvas p-3">
      {[
        ["actividad", "Actividad", "min-w-[14rem] flex-1"],
        ["unidad", "Unidad", "w-20"],
        ["responsable", "Responsable", "w-44"],
        ["subcontrato", "Subcontrato", "w-40"],
        ["cantidad_lp", "Cant. LP", "w-24"],
      ].map(([clave, etiqueta, ancho]) => (
        <label key={clave} className={`${ancho} text-xs font-semibold text-muted`}>
          {etiqueta}
          <input
            className="mt-0.5 w-full rounded border border-line bg-white px-2 py-1 text-sm text-ink"
            type={clave === "cantidad_lp" ? "number" : "text"}
            value={datos[clave]}
            onChange={(e) => setDatos({ ...datos, [clave]: e.target.value })}
          />
        </label>
      ))}
      <button type="button" onClick={enviarNueva} className="inline-flex cursor-pointer items-center gap-1 rounded-lg bg-brand px-3 py-1.5 text-sm font-bold text-white">
        <Plus size={15} /> Agregar actividad
      </button>
      {error && <span className="w-full text-xs text-rose-700">{error}</span>}
    </div>
  );
}

function Frente({ frente, catalogo, onCambio, onNuevaCausa, onAgregada }) {
  const r = resumen(frente.actividades);
  let grupoActual = null;
  return (
    <section className="overflow-hidden rounded-xl border border-line bg-white">
      <header className="flex flex-wrap items-center justify-between gap-2 bg-navy px-4 py-2.5 text-white">
        <h2 className="text-sm font-extrabold">{frente.nombre}</h2>
        <div className="text-xs text-white/85">
          PPC consolidado: <b className="text-sm">{r.ppc === null ? "—" : `${fmt(r.ppc, 0)} %`}</b>
          <span className="ml-3">{r.completadas}/{r.programadas} con meta completadas</span>
        </div>
      </header>
      <div className="overflow-x-auto">
        <table className="w-full min-w-[1000px]">
          <thead className="bg-canvas text-left text-xs text-muted">
            <tr>
              <th className="py-2 pl-2">Actividad</th>
              <th>Unidad</th>
              <th>Responsable</th>
              <th>Subcontrato</th>
              <th>Cant. LP</th>
              <th>Cant. realizada</th>
              <th className="text-center">% cumpl.</th>
              <th className="px-2">Plan semana 17</th>
              <th className="pr-2">Causa no cumplimiento</th>
            </tr>
          </thead>
          <tbody>
            {frente.actividades.map((act) => {
              const cabecera = act.grupo && act.grupo !== grupoActual;
              grupoActual = act.grupo || grupoActual;
              return (
                <FilaGrupo key={act.id} cabecera={cabecera} grupo={act.grupo}>
                  <FilaActividad act={act} catalogo={catalogo} onCambio={(c) => onCambio(act.id, c)} onNuevaCausa={onNuevaCausa} />
                </FilaGrupo>
              );
            })}
          </tbody>
        </table>
      </div>
      <FormularioNueva frente={frente} onAgregada={onAgregada} />
    </section>
  );
}

function FilaGrupo({ cabecera, grupo, children }) {
  return (
    <>
      {cabecera && (
        <tr className="bg-sky-50">
          <td colSpan={9} className="px-2 py-1 text-[11px] font-extrabold uppercase tracking-wider text-brand">{grupo}</td>
        </tr>
      )}
      {children}
    </>
  );
}

export default function LastPlanner({ onBack }) {
  const [plan, setPlan] = useState(null);
  const [error, setError] = useState("");
  const [guardando, setGuardando] = useState(false);

  useEffect(() => {
    fetch("/api/lp")
      .then(async (r) => {
        if (!r.ok) throw new Error((await r.json().catch(() => ({}))).detail || `Error ${r.status}`);
        return r.json();
      })
      .then(setPlan)
      .catch((e) => setError(e.message));
  }, []);

  // Todas las actividades aplanadas; los indicadores se recalculan a partir de este estado.
  const acts = useMemo(() => (plan ? plan.frentes.flatMap((f) => f.actividades) : []), [plan]);
  const global = useMemo(() => resumen(acts), [acts]);
  const sinCausa = useMemo(() => acts.filter((a) => pctOf(a) !== null && pctOf(a) < 100 && !a.causa).length, [acts]);

  const cambiarActividad = async (id, cambios) => {
    setPlan((p) => ({
      ...p,
      frentes: p.frentes.map((f) => ({
        ...f,
        actividades: f.actividades.map((a) => (a.id === id ? { ...a, ...cambios } : a)),
      })),
    }));
    setGuardando(true);
    try {
      await enviar("PUT", `/api/lp/actividad/${encodeURIComponent(id)}`, cambios);
      setError("");
    } catch (e) {
      setError(`No se guardó cambio: ${e.message}`);
    } finally {
      setGuardando(false);
    }
  };

  const nuevaCausa = async (act) => {
    const nombre = window.prompt("Nueva causa de no cumplimiento:");
    if (!nombre || !nombre.trim()) return;
    try {
      await enviar("POST", "/api/lp/causa", { nombre: nombre.trim() });
      setPlan((p) => ({ ...p, causas_catalogo: [...new Set([...p.causas_catalogo, nombre.trim()])] }));
      await cambiarActividad(act.id, { causa: nombre.trim() });
    } catch (e) {
      setError(e.message);
    }
  };

  const agregarActividad = (nueva) => {
    setPlan((p) => ({
      ...p,
      frentes: p.frentes.map((f) =>
        f.nombre === nueva.frente
          ? { ...f, actividades: [...f.actividades, { ...nueva, dias: [], inicio_idx: null, fin_idx: null, causa: null }] }
          : f
      ),
    }));
  };

  if (error && !plan) return <p className="p-8 text-rose-700">No se pudo cargar el Last Planner: {error}</p>;
  if (!plan) return <p className="flex items-center gap-2 p-8 text-muted"><Loader2 className="animate-spin" size={18} /> Cargando plan semanal…</p>;

  return (
    <div className="min-h-screen p-4 md:p-6">
      <header className="mb-4 flex flex-wrap items-end justify-between gap-3">
        <div>
          <button type="button" onClick={onBack} className="mb-2 inline-flex cursor-pointer items-center gap-1 text-sm font-semibold text-brand">
            <ArrowLeft size={16} /> Volver al tablero
          </button>
          <h1 className="text-xl font-extrabold">Last Planner · Semana {plan.semana}</h1>
          <p className="text-sm text-muted">
            Período del plan {plan.inicio} al {plan.fin} · Fuente: {plan.fuente}
          </p>
        </div>
        <div className="text-xs text-muted">{guardando ? "Guardando…" : "Cambios guardados"}</div>
      </header>

      {error && <div className="mb-4 rounded-lg border border-rose-300 bg-rose-50 px-3 py-2 text-sm text-rose-800">{error}</div>}

      <div className="mb-4 grid gap-3 sm:grid-cols-2 lg:grid-cols-4">
        <Indicador titulo="PPC global de la semana" valor={global.ppc === null ? "—" : `${fmt(global.ppc, 0)} %`} detalle={`${global.completadas} de ${global.programadas} actividades con meta`} />
        <Indicador titulo="Actividades del plan" valor={acts.length} detalle={`${plan.frentes.length} frentes de trabajo`} />
        <Indicador titulo="Con meta (Last Planner)" valor={global.programadas} detalle="Actividades con cantidad comprometida" />
        <Indicador titulo="Incumplidas sin causa" valor={sinCausa} detalle="Requieren una causa de no cumplimiento" />
      </div>

      <div className="space-y-4">
        {plan.frentes.map((frente) => (
          <Frente
            key={frente.nombre}
            frente={frente}
            catalogo={plan.causas_catalogo}
            onCambio={cambiarActividad}
            onNuevaCausa={nuevaCausa}
            onAgregada={agregarActividad}
          />
        ))}
      </div>

      <LpDashboard acts={acts} />
    </div>
  );
}
