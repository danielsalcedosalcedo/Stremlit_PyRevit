import { useEffect, useRef } from "react";
import Plotly from "plotly.js-dist-min";
import { AlertTriangle, Info } from "lucide-react";

export const ESTADO = {
  late: { name: "Atrasada", color: "#b42318" },
  risk: { name: "En riesgo", color: "#e08a1e" },
  ok: { name: "En plazo", color: "#17a2a8" },
  done: { name: "Ejecutada", color: "#2a7d4f" },
  sched: { name: "Programada", color: "#4c6fdc" },
  nodata: { name: "Sin dato real", color: "#9aa5bd" },
};

export function Plot({ figure }) {
  const ref = useRef(null);
  useEffect(() => {
    const node = ref.current;
    if (!node || !figure) return;
    const layout = { ...figure.layout, autosize: true };
    delete layout.width;
    Plotly.react(node, figure.data, layout, { responsive: true, displaylogo: false });
    const observer = new ResizeObserver(() => Plotly.Plots.resize(node));
    observer.observe(node);
    return () => {
      observer.disconnect();
      Plotly.purge(node);
    };
  }, [figure]);
  return <div ref={ref} className="w-full min-w-0" style={{ minHeight: figure?.layout?.height || 420 }} />;
}

export function Card({ title, aside, children, className = "" }) {
  return (
    <section className={`card min-w-0 p-5 ${className}`}>
      {(title || aside) && (
        <header className="mb-3 flex flex-wrap items-center justify-between gap-2">
          <h3 className="font-bold">{title}</h3>
          {aside && <div className="text-xs text-muted">{aside}</div>}
        </header>
      )}
      {children}
    </section>
  );
}

function Spark({ values, color, dashed }) {
  if (!values || values.length < 2) return <div className="h-12" />;
  const max = Math.max(...values, 1);
  const points = values.map((v, i) => `${(i / (values.length - 1)) * 100},${38 - (v / max) * 34}`).join(" ");
  return (
    <svg viewBox="0 0 100 40" preserveAspectRatio="none" className="h-12 w-full" aria-hidden="true">
      <polygon points={`0,40 ${points} 100,40`} fill={color} opacity="0.1" />
      <polyline
        points={points} fill="none" stroke={color} strokeWidth="2"
        strokeDasharray={dashed ? "4 3" : undefined} vectorEffect="non-scaling-stroke"
      />
    </svg>
  );
}

export function Kpi({ label, value, unit, sub, color, tip, spark, sparkColor, dashed }) {
  return (
    <div className="card flex min-w-0 flex-col overflow-hidden" title={tip}>
      <div className="p-4 pb-2">
        <div className="text-sm font-semibold">{label}</div>
        <div className="mt-1 text-3xl font-extrabold" style={{ color }}>
          {value}
          {unit && <span className="ml-1 text-base font-semibold text-muted">{unit}</span>}
        </div>
        {sub && <div className="mt-0.5 text-xs text-muted">{sub}</div>}
      </div>
      {spark && <div className="mt-auto"><Spark values={spark} color={sparkColor} dashed={dashed} /></div>}
    </div>
  );
}

export function Donut({ parts, center, caption }) {
  const total = parts.reduce((sum, p) => sum + p.value, 0);
  let offset = 25;
  return (
    <div className="flex flex-col items-center">
      <svg viewBox="0 0 42 42" className="h-40 w-40" role="img" aria-label={parts.map((p) => `${p.label}: ${p.value}`).join(", ")}>
        <circle cx="21" cy="21" r="15.915" fill="none" stroke="#e4e8f2" strokeWidth="5" />
        {total > 0 && parts.map((p) => {
          const share = (p.value / total) * 100;
          const segment = (
            <circle key={p.label} cx="21" cy="21" r="15.915" fill="none" stroke={p.color} strokeWidth="5"
              strokeDasharray={`${share} ${100 - share}`} strokeDashoffset={offset} />
          );
          offset -= share;
          return segment;
        })}
        <text x="21" y="21" textAnchor="middle" className="fill-ink text-[7px] font-extrabold">{center}</text>
        <text x="21" y="26" textAnchor="middle" className="fill-muted text-[3px]">{caption}</text>
      </svg>
      <ul className="mt-3 flex flex-wrap justify-center gap-x-4 gap-y-1 text-xs">
        {parts.map((p) => (
          <li key={p.label} className="flex items-center gap-1.5">
            <span className="h-2.5 w-2.5 rounded-full" style={{ background: p.color }} />
            {p.label}: <b>{p.value.toLocaleString("es-CL")}</b>
          </li>
        ))}
      </ul>
    </div>
  );
}

export function Pill({ state }) {
  const { name, color } = ESTADO[state] || ESTADO.nodata;
  return (
    <span className="inline-block whitespace-nowrap rounded-md px-2 py-0.5 text-xs font-bold"
      style={{ color, background: `${color}1a` }}>
      {name}
    </span>
  );
}

export function Progress({ value, mark, color = "#0b6bb5" }) {
  return (
    <div className="relative h-1.5 w-full min-w-16 rounded-full bg-line">
      <div className="h-full rounded-full" style={{ width: `${Math.min(value || 0, 100)}%`, background: color }} />
      {mark !== null && mark !== undefined && (
        <div className="absolute -top-1 h-3.5 w-0.5 bg-ink" style={{ left: `${Math.min(mark, 100)}%` }} title="Programado al corte" />
      )}
    </div>
  );
}

export function Notes({ notes }) {
  return notes?.map(([kind, message]) => {
    const Icon = kind === "warning" ? AlertTriangle : Info;
    const tone = kind === "warning" ? "border-amber-300 bg-amber-50 text-amber-900" : "border-sky-200 bg-sky-50 text-sky-900";
    return (
      <div key={message} className={`flex gap-3 rounded-xl border px-4 py-3 text-sm ${tone}`}>
        <Icon size={18} className="mt-0.5 shrink-0" />
        <span>{message}</span>
      </div>
    );
  });
}

export function Table({ columns, rows, onRow, empty = "Sin registros." }) {
  if (!rows.length) return <p className="text-sm text-muted">{empty}</p>;
  return (
    <div className="max-h-[30rem] overflow-auto rounded-lg border border-line">
      <table className="w-full text-sm">
        <thead className="sticky top-0 z-10 bg-canvas text-left">
          <tr>
            {columns.map((c) => (
              <th key={c.title} className={`whitespace-nowrap px-3 py-2.5 font-bold ${c.right ? "text-right" : ""}`}>{c.title}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map((row, i) => (
            <tr key={i} className={`border-t border-line ${onRow ? "cursor-pointer hover:bg-sky-50" : ""}`}
              onClick={onRow ? () => onRow(row) : undefined}>
              {columns.map((c) => (
                <td key={c.title} className={`px-3 py-2.5 ${c.right ? "text-right whitespace-nowrap" : ""}`}>{c.cell(row)}</td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
