import { useEffect, useState } from "react";
import { Download, Search, X } from "lucide-react";
import { num, url, useApi } from "./api.js";
import { Card, Donut, ESTADO, Kpi, Pill, Plot, Progress, Table } from "./ui.jsx";

const devColor = (status) => ({ late: "#b42318", ahead: "#2a7d4f" })[status];

function Lead({ html }) {
  if (!html) return null;
  // La frase viene de _lead_html de app.py, con el texto ya escapado.
  return <p className="text-[15px] [&_span]:text-muted" dangerouslySetInnerHTML={{ __html: html }} />;
}

function Controls({ controls, params, set }) {
  return (
    <Card>
      <div className="grid gap-4 md:grid-cols-[auto_1fr_12rem] md:items-end">
        <div>
          <div className="mb-1 text-xs text-muted">Frecuencia</div>
          <div className="inline-flex rounded-lg bg-canvas p-1">
            {[["W", "Semanal"], ["D", "Diaria"]].map(([value, label]) => (
              <button key={value} onClick={() => set({ frequency: value, activity: null })}
                className={`cursor-pointer rounded-md px-3 py-1 text-sm font-semibold ${params.frequency === value ? "bg-navy text-white" : ""}`}>
                {label}
              </button>
            ))}
          </div>
        </div>
        <label className="min-w-0">
          <div className="mb-1 text-xs text-muted">Partida o vista global</div>
          <select className="control" value={params.activity ?? ""}
            onChange={(e) => set({ activity: e.target.value === "" ? null : Number(e.target.value) })}>
            <option value="">Global · Todas las partidas</option>
            {controls?.choices.map((c) => <option key={c.index} value={c.index}>{c.label}</option>)}
          </select>
        </label>
        {params.activity === null && (
          <label>
            <div className="mb-1 text-xs text-muted">Unidad de la curva global</div>
            <select className="control" value={controls?.unit ?? ""} onChange={(e) => set({ unit: e.target.value })}>
              {controls?.units.map((u) => <option key={u.value} value={u.value}>{u.label}</option>)}
            </select>
          </label>
        )}
      </div>
    </Card>
  );
}

function Kpis({ data }) {
  const k = data.kpis;
  if (!k) return null;
  const dev = devColor(k.status);
  const devText = k.dev_qty === "—" ? "Sin dato real para comparar"
    : { late: "Atraso a la fecha", ahead: "Adelanto a la fecha" }[k.status] || "En plazo a la fecha";
  return (
    <>
      <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 xl:grid-cols-4">
        <Kpi label="Programado a la fecha" value={k.prog} unit="%" sub={`${k.prog_qty} ${k.unit}`}
          tip="Avance que la obra debería llevar al corte según el Excel programado, ponderado por cantidad."
          spark={data.spark.prog} sparkColor="#6c7b8e" dashed />
        <Kpi label="Real ejecutado" value={k.real} unit="%" color="#0b6bb5" sub={`${k.real_qty} ${k.unit}`}
          tip="Avance medido en el modelo BIM al corte, ponderado por cantidad."
          spark={data.spark.real} sparkColor="#0b6bb5" />
        <Kpi label="Desvío" value={k.dev} unit="%" color={dev} sub={devText}
          tip="Real menos programado. Negativo indica atraso, positivo indica adelanto." />
        <Kpi label="Alcance" value={k.total} unit={k.unit} sub={`${k.n} ${k.n === 1 ? "partida" : "partidas"} en la vista`}
          tip="Cantidad total BIM del alcance filtrado en la unidad elegida." />
      </div>
      <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
        <Kpi label="Programado · cantidad" value={k.prog_qty} unit={k.unit} />
        <Kpi label="Real ejecutado · cantidad" value={k.real_qty} unit={k.unit} color="#0b6bb5" />
        <Kpi label="Atraso / adelanto · cantidad" value={k.dev_qty} unit={k.unit} color={dev} sub={devText} />
      </div>
    </>
  );
}

function StatesCard({ rows, tip }) {
  const parts = Object.entries(ESTADO)
    .map(([key, e]) => ({ label: e.name, color: e.color, value: rows.filter((r) => r.estado === key).length }))
    .filter((p) => p.value);
  return (
    <Card title="Partidas por estado" aside={<span title={tip} className="cursor-help underline decoration-dotted">¿Cómo se clasifica?</span>}>
      <Donut parts={parts} center={rows.length} caption="partidas" />
    </Card>
  );
}

function Critical({ rows }) {
  const list = rows.filter((r) => r.estado === "late" || r.estado === "risk").slice(0, 6);
  return (
    <Card title="Partidas críticas" aside="de mayor a menor atraso">
      {!list.length && <p className="text-sm text-muted">{rows.length ? "Ninguna partida está atrasada o en riesgo." : "No hay datos reales para evaluar el atraso."}</p>}
      <ul className="divide-y divide-line">
        {list.map((r) => (
          <li key={r.codigo} className="py-2.5">
            <div className="mb-2 flex justify-between gap-3 text-sm">
              <span className="min-w-0"><span className="mr-1.5 text-muted">{r.codigo}</span><b>{r.corto}</b></span>
              <b className="whitespace-nowrap text-late">{num(r.desvio)} %</b>
            </div>
            <Progress value={r.pct_real} mark={r.pct_prog} />
          </li>
        ))}
      </ul>
    </Card>
  );
}

function Curve({ data, params, set }) {
  return (
    <Card title="Curva S, programado y real"
      aside={data.kpis && (
        <div className="flex flex-wrap gap-4">
          {[["bars", "Barras de cantidad"], ["labels", "Etiquetas de datos"]].map(([key, label]) => (
            <label key={key} className="flex cursor-pointer items-center gap-1.5">
              <input type="checkbox" checked={params[key]} onChange={(e) => set({ [key]: e.target.checked })} />
              {label}
            </label>
          ))}
        </div>
      )}>
      {data.curve ? <Plot figure={data.curve} /> : <p className="text-sm text-muted">No hay curva disponible para esta selección.</p>}
      <p className="mt-2 text-xs text-muted">La curva programada se obtiene del Excel fijo del proyecto; la real, de la exportación PyRevit.</p>
    </Card>
  );
}

function Ficha({ frente, code, onClose }) {
  const { data, error } = useApi(url("/api/ficha", { frente, code }));
  useEffect(() => {
    const close = (e) => e.key === "Escape" && onClose();
    window.addEventListener("keydown", close);
    return () => window.removeEventListener("keydown", close);
  }, [onClose]);
  const r = data?.row;
  return (
    <div className="fixed inset-0 z-50 overflow-y-auto bg-ink/50 p-4" onClick={onClose}>
      <div className="card mx-auto max-w-4xl p-6" role="dialog" aria-modal="true" aria-label="Ficha de partida" onClick={(e) => e.stopPropagation()}>
        <div className="mb-4 flex items-start justify-between gap-4">
          <div>
            <h2 className="text-lg font-extrabold">{r ? `${r.codigo} · ${r.corto}` : "Ficha de partida"}</h2>
            {r && <><p className="my-1 text-sm text-muted">{r.nombre}</p><Pill state={r.estado} /></>}
          </div>
          <button className="btn" onClick={onClose} aria-label="Cerrar"><X size={16} /></button>
        </div>
        {error && <p className="text-late">{error}</p>}
        {!data && !error && <p className="text-muted">Cargando ficha…</p>}
        {r && (
          <div className="space-y-4">
            <div className="grid grid-cols-2 gap-3 sm:grid-cols-3">
              <Kpi label="Programado al corte" value={num(r.pct_prog)} unit="%" />
              <Kpi label="Real al corte" value={num(r.pct_real)} unit="%" color="#0b6bb5" />
              <Kpi label="Desvío" value={num(r.desvio)} unit="%" color={r.desvio < -0.05 ? "#b42318" : r.desvio > 0.05 ? "#2a7d4f" : undefined} />
              <Kpi label="Cantidad ejecutada" value={num(r.ejecutada, 0)} unit={data.unit} sub={`de ${num(r.total, 0)} ${data.unit}`} />
              <Kpi label="Inicio programado" value={r.inicio || "—"} />
              <Kpi label="Término programado" value={r.fin || "—"} />
            </div>
            {data.fig && <Plot figure={data.fig} />}
            {data.breakdown.length > 0 && (
              <>
                <h3 className="font-bold">Avance por zona y subcontratista</h3>
                <Table rows={data.breakdown} columns={[
                  { title: "Zona", cell: (x) => x.Zona },
                  { title: "Subcontratista", cell: (x) => x.Subcontratista },
                  { title: "Elementos", right: true, cell: (x) => x.Elementos },
                  { title: "Ejecutado", right: true, cell: (x) => num(x.Ejecutado, 2) },
                  { title: "Total", right: true, cell: (x) => num(x.Total, 2) },
                  { title: "% avance", right: true, cell: (x) => num(x["% avance"]) },
                ]} />
              </>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

function Followup({ rows, frente }) {
  const [state, setState] = useState("all");
  const [text, setText] = useState("");
  const [ficha, setFicha] = useState(null);
  const query = text.trim().toLowerCase();
  const active = rows.some((r) => r.estado === state) ? state : "all";
  const visible = rows.filter((r) =>
    (active === "all" || r.estado === active) && `${r.codigo} ${r.nombre}`.toLowerCase().includes(query));
  const filters = [["all", `Todas (${rows.length})`], ...Object.entries(ESTADO)
    .map(([key, e]) => [key, e.name, rows.filter((r) => r.estado === key).length])
    .filter(([, , n]) => n)
    .map(([key, name, n]) => [key, `${name} (${n})`])];
  return (
    <Card title="Seguimiento por partida" aside="Haz clic en una fila para abrir su ficha">
      <div className="mb-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap gap-1.5">
          {filters.map(([key, label]) => (
            <button key={key} onClick={() => setState(key)}
              className={`cursor-pointer rounded-full border px-3 py-1 text-xs font-bold ${active === key ? "border-navy bg-navy text-white" : "border-line"}`}>
              {label}
            </button>
          ))}
        </div>
        <label className="relative">
          <Search size={15} className="absolute left-3 top-2.5 text-muted" />
          <input className="control !w-64 !pl-9" placeholder="Buscar partida…" value={text} onChange={(e) => setText(e.target.value)} />
        </label>
      </div>
      <Table rows={visible} onRow={(r) => setFicha(r.codigo)} empty="No hay partidas con elementos del modelo en este alcance." columns={[
        { title: "Código", cell: (r) => <b>{r.codigo}</b> },
        { title: "Partida", cell: (r) => <button className="cursor-pointer text-left hover:underline">{r.corto}</button> },
        { title: "Estado", cell: (r) => <Pill state={r.estado} /> },
        { title: "Programado", right: true, cell: (r) => `${num(r.pct_prog)} %` },
        { title: "Real", cell: (r) => (
          <div className="flex min-w-36 items-center gap-2">
            <Progress value={r.pct_real} mark={r.pct_prog} color={ESTADO[r.estado]?.color} />
            <span className="w-16 shrink-0 whitespace-nowrap text-right text-xs">{num(r.pct_real)} %</span>
          </div>
        ) },
        { title: "Desvío", right: true, cell: (r) => (
          <b className={r.desvio < -0.05 ? "text-late" : r.desvio > 0.05 ? "text-ok" : ""}>{num(r.desvio)} %</b>
        ) },
        { title: "Ejecutado", right: true, cell: (r) => num(r.ejecutada, 2) },
        { title: "Total", right: true, cell: (r) => `${num(r.total, 2)} ${r.unidad === "kg" ? "Kg" : r.unidad}` },
        { title: "Inicio", right: true, cell: (r) => r.inicio || "—" },
        { title: "Término", right: true, cell: (r) => r.fin || "—" },
      ]} />
      {ficha && <Ficha frente={frente} code={ficha} onClose={() => setFicha(null)} />}
    </Card>
  );
}

function Exports({ info, frente }) {
  return (
    <Card title="Exportar evolución diaria de partidas">
      {info.message ? <p className="text-sm text-muted">{info.message}</p> : (
        <div className="flex flex-wrap gap-3">
          {info.partidas > 0 && (
            <a className="btn" href={url("/api/export", { frente, kind: "partidas" })}>
              <Download size={16} /> Excel diario por partida ({info.partidas})
            </a>
          )}
          {info.global > 0 && (
            <a className="btn" href={url("/api/export", { frente, kind: "global" })}>
              <Download size={16} /> Excel global ({info.units.join(", ")})
            </a>
          )}
          {!info.partidas && !info.global && <p className="text-sm text-muted">No hay cantidades BIM para exportar.</p>}
        </div>
      )}
    </Card>
  );
}

export default function Planning({ data, meta, params, set }) {
  const management = params.view === "Gerencia";
  return (
    <div className="space-y-4">
      <Controls controls={data.controls} params={params} set={set} />
      <Lead html={data.lead} />
      <div className="grid gap-4 2xl:grid-cols-[minmax(0,1fr)_20rem]">
        <div className="min-w-0 space-y-4">
          <Kpis data={data} />
          <Curve data={data} params={params} set={set} />
        </div>
        <div className="grid content-start gap-4 md:grid-cols-2 2xl:grid-cols-1">
          <StatesCard rows={data.rows} tip={meta.tip_estados} />
          <Critical rows={data.rows} />
        </div>
      </div>
      {!management && (
        <>
          <Card title="Cronograma por partida" aside="Barra clara: ventana programada. Azul: avance real. Raya: programado al corte.">
            {data.gantt ? <Plot figure={data.gantt} /> : <p className="text-sm text-muted">No hay fechas de inicio y término en el Excel para dibujar el cronograma.</p>}
          </Card>
          <Followup key={params.frente} rows={data.rows} frente={params.frente} />
          {data.exports && <Exports info={data.exports} frente={params.frente} />}
        </>
      )}
    </div>
  );
}
