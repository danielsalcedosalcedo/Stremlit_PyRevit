import { useState } from "react";
import { BarChart3, Box, Building2, CalendarRange, Droplets, Flame, Hammer, Layers, Loader2, Menu, Zap } from "lucide-react";
import { url, useApi } from "./api.js";
import { Card, Notes } from "./ui.jsx";
import Planning from "./Planning.jsx";
import Bim from "./Bim.jsx";
import LastPlanner from "./LastPlanner.jsx";

const VIEW_ICON = { Gerencia: BarChart3, "Planificación": CalendarRange, BIM: Box };
const FRENTE_ICON = { Demoliciones: Hammer, Hormigones: Layers, EEMM: Building2, Electricidad: Zap, Sanitario: Droplets, PCI: Flame };

const initial = { view: "Planificación", frente: "Demoliciones", frequency: "W", activity: null, unit: null, bars: true, labels: true, codes: [] };

function NavSection({ title, items, icons, active, onPick }) {
  return (
    <div className="mb-6">
      <div className="mb-2 px-3 text-[11px] font-extrabold uppercase tracking-wider text-muted">{title}</div>
      {items.map((item) => {
        const Icon = icons[item] || Layers;
        const on = item === active;
        return (
          <button key={item} onClick={() => onPick(item)} aria-current={on ? "page" : undefined}
            className={`mb-1 flex w-full cursor-pointer items-center gap-3 rounded-lg px-3 py-2.5 text-sm font-semibold ${on ? "bg-sky-100 text-brand" : "hover:bg-canvas"}`}>
            <Icon size={17} />
            {item}
            {on && <span className="ml-auto h-2 w-2 rounded-full bg-brand" />}
          </button>
        );
      })}
    </div>
  );
}

export default function App() {
  const [params, setParams] = useState(initial);
  const [open, setOpen] = useState(() => window.innerWidth >= 1024);
  const [modulo, setModulo] = useState("tablero");
  const { data: meta, error: metaError } = useApi("/api/meta?");
  const request = url("/api/dashboard", params);
  const { data, error, loading } = useApi(request);

  const set = (changes) => setParams((p) => ({ ...p, ...changes }));
  const navigate = (changes) => {
    set({ ...changes, activity: null, unit: null, codes: [] });
    if (window.innerWidth < 1024) setOpen(false);
  };
  const current = data && data.frente === params.frente && data.view === params.view ? data : null;

  if (metaError) return <p className="p-8">No se pudo conectar con el servidor del tablero: {metaError}</p>;
  if (!meta) return <p className="p-8 text-muted">Cargando tablero…</p>;
  if (modulo === "lp") return <LastPlanner onBack={() => setModulo("tablero")} />;

  return (
    <div className="min-h-screen">
      <header className="sticky top-0 z-40 flex h-16 items-center gap-4 bg-gradient-to-r from-navy to-brand px-4 text-white">
        <button onClick={() => setOpen(!open)} className="cursor-pointer rounded-lg p-2 hover:bg-white/15" aria-label="Mostrar u ocultar menú">
          <Menu size={20} />
        </button>
        <div className="min-w-0">
          <div className="truncate font-extrabold leading-tight">Boulevard Gastronómico Mall Plaza El Trébol</div>
          <div className="text-xs text-white/75">Seguimiento y control del avance BIM</div>
        </div>
        <button type="button" onClick={() => setModulo("lp")} className="ml-auto shrink-0 cursor-pointer rounded-lg bg-white/15 px-3 py-1.5 text-xs font-semibold hover:bg-white/25">
          Last Planner
        </button>
        <div className="shrink-0 rounded-lg bg-white/15 px-3 py-1.5 text-xs">Corte al <b>{meta.cutoff}</b></div>
      </header>

      <div className="flex">
        {open && (
          <nav className="fixed top-16 bottom-0 z-30 w-60 shrink-0 overflow-y-auto border-r border-line bg-white p-3 shadow-xl lg:sticky lg:h-[calc(100vh-4rem)] lg:shadow-none">
            <NavSection title="Vistas" items={Object.keys(meta.views)} icons={VIEW_ICON} active={params.view} onPick={(view) => navigate({ view })} />
            <NavSection title="Frentes de obra" items={meta.frentes} icons={FRENTE_ICON} active={params.frente} onPick={(frente) => navigate({ frente })} />
          </nav>
        )}

        <main className="min-w-0 flex-1 p-4 md:p-6">
          <div className="mb-4 flex flex-wrap items-end justify-between gap-2">
            <div>
              <h1 className="text-xl font-extrabold">{params.view} · {params.frente}</h1>
              <p className="text-sm text-muted">{meta.views[params.view]}</p>
            </div>
            {loading && (
              <span className="flex items-center gap-2 text-sm text-muted" role="status">
                <Loader2 size={16} className="animate-spin" />
                {params.frente === "EEMM" ? "Leyendo modelos IFC, la primera vez tarda…" : "Calculando…"}
              </span>
            )}
          </div>

          <div className="space-y-4">
            {error && <Card><p className="text-late">{error}</p></Card>}
            {current && <Notes notes={current.notes} />}
            {current?.fatal && <Card title="Sin información para este frente"><p className="text-sm text-muted">{current.fatal}</p></Card>}
            {current && !current.fatal && (
              <div className={loading ? "opacity-60" : ""}>
                {params.view === "BIM"
                  ? <Bim data={current} params={params} set={set} />
                  : <Planning data={current} meta={meta} params={params} set={set} />}
              </div>
            )}
          </div>

          <footer className="mt-8 border-t border-line pt-4 text-xs text-muted">
            © Desarrollado por Daniel Salcedo Salcedo 2026 · Coordinador BIM · Datos consultados automáticamente desde las fuentes locales del proyecto.
          </footer>
        </main>
      </div>
    </div>
  );
}
