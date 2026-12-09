import { lazy, Suspense, useState } from "react";
import { Box } from "lucide-react";
import { num, url, useApi } from "./api.js";
import { Card, Donut, Kpi, Plot, Progress, Table } from "./ui.jsx";

const IfcViewer = lazy(() => import("./IfcViewer.jsx"));

function CodeFilter({ label, options, value, onChange }) {
  return (
    <details className="mb-3 rounded-lg border border-line px-3 py-2 text-sm">
      <summary className="cursor-pointer font-semibold">
        {label}: {value.length ? `${value.length} seleccionados` : "todos"}
      </summary>
      <div className="mt-2 flex max-h-40 flex-wrap gap-x-4 gap-y-1 overflow-auto">
        {options.map((option) => (
          <label key={option} className="flex items-center gap-1.5">
            <input type="checkbox" checked={value.includes(option)}
              onChange={(e) => onChange(e.target.checked ? [...value, option] : value.filter((v) => v !== option))} />
            {option}
          </label>
        ))}
      </div>
      {value.length > 0 && <button className="btn mt-2" onClick={() => onChange([])}>Quitar filtro</button>}
    </details>
  );
}

const advance = {
  title: "Avance",
  cell: (r) => (
    <div className="flex min-w-32 items-center gap-2">
      <Progress value={r.Avance} />
      <span className="w-16 shrink-0 whitespace-nowrap text-right text-xs">{num(r.Avance)} %</span>
    </div>
  ),
};

function Viewer({ frente, initial }) {
  const [models, setModels] = useState([]);
  const [codes, setCodes] = useState([]);
  const [open, setOpen] = useState(false);
  const { data: options } = useApi(url("/api/ifc", { frente, models, codes }));
  const state = useApi(open ? url("/api/ifc/state", { frente, models, codes }) : null);
  const info = options || initial;
  return (
    <Card title="Visor IFC · elementos ejecutados en azul" aside="Motor Fragments de That Open Company">
      <CodeFilter label="Modelos activos" options={info.models} value={models} onChange={setModels} />
      <CodeFilter label="Códigos de montaje" options={info.codes} value={codes} onChange={setCodes} />
      <div className="mb-3 grid gap-3 sm:grid-cols-3">
        <Kpi label="Elementos visibles" value={info.visible} />
        <Kpi label="Elementos ejecutados" value={info.executed} color="#0b6bb5" />
        <Kpi label="Peso del alcance" value={info.weight} />
      </div>
      {info.missing_weights > 0 && (
        <p className="mb-3 text-sm text-risk">{info.missing_weights} elementos del alcance no tienen un peso numérico en la propiedad Weigth.</p>
      )}
      {!open && (
        <button className="btn" onClick={() => setOpen(true)}>
          <Box size={16} /> Abrir visor 3D
        </button>
      )}
      {open && state.error && <p className="text-sm text-late">No fue posible visualizar los modelos IFC: {state.error}</p>}
      {open && state.data && (
        <Suspense fallback={<p className="text-sm text-muted">Cargando visor…</p>}>
          <IfcViewer frente={frente} state={state.data} />
        </Suspense>
      )}
    </Card>
  );
}

export default function Bim({ data, params, set }) {
  const q = data.quality;
  return (
    <div className="space-y-4">
      {!q && <Card><p className="text-sm text-muted">No hay elementos del modelo en este alcance.</p></Card>}
      {q && (
        <>
          <p className="text-[15px]">
            <b>{q.problems.length ? "Hay datos por completar en el modelo." : "Los datos del modelo están completos."}</b>{" "}
            {q.problems.length > 0 && <span className="text-muted">Pendientes: {q.problems.join(", ")}.</span>}
          </p>
          <div className="grid gap-4 xl:grid-cols-[minmax(0,1fr)_20rem]">
            <div className="grid content-start gap-4 sm:grid-cols-2">
              <Kpi label="Elementos modelados" value={q.total} sub={`${q.pct} % ejecutado`} />
              <Kpi label="Elementos ejecutados" value={q.executed} color="#0b6bb5" sub={`${q.pending} pendientes`} />
              <Kpi label="Partidas con elementos BIM" value={q.linked} unit={q.schedule ? `de ${q.schedule}` : ""} sub="del cronograma" />
              <Kpi label="Sin subcontratista" value={q.no_contractor} sub={`${q.no_contractor_pct} % de los elementos`} />
              <Kpi label="Fuera de un frente" value={q.no_zone} sub={'zona "General" o vacía'} />
            </div>
            <Card title="Ejecución del modelo">
              <Donut center={`${q.pct} %`} caption="ejecutado" parts={[
                { label: "Ejecutados", value: q.executed_num, color: "#0b6bb5" },
                { label: "Pendientes", value: q.total_num - q.executed_num, color: "#c5cde0" },
              ]} />
            </Card>
          </div>
          <div className="grid gap-4 xl:grid-cols-2">
            <Card title="Elementos por modelo de origen">
              <Table rows={q.by_model} empty="Los datos no traen el modelo de origen." columns={[
                { title: "Modelo", cell: (r) => <span className="break-all">{r.Modelo}</span> },
                { title: "Elementos", right: true, cell: (r) => r.Elementos },
                { title: "Ejecutados", right: true, cell: (r) => r.Ejecutados },
                advance,
              ]} />
            </Card>
            <Card title="Elementos por zona y subcontratista">
              <Table rows={q.by_zone} empty="Los datos no traen zona o subcontratista." columns={[
                { title: "Zona", cell: (r) => r.Zona },
                { title: "Subcontratista", cell: (r) => r.Subcontratista },
                { title: "Elementos", right: true, cell: (r) => r.Elementos },
                { title: "Ejecutados", right: true, cell: (r) => r.Ejecutados },
                advance,
              ]} />
            </Card>
          </div>
          <Card title="Partidas del cronograma sin elementos en el modelo" aside={`${q.unlinked.length} de ${q.schedule} partidas`}>
            <Table rows={q.unlinked} empty="Todas las partidas del cronograma tienen elementos en el modelo." columns={[
              { title: "Código", cell: (r) => <b>{r.codigo}</b> },
              { title: "Partida", cell: (r) => r.partida },
              { title: "Inicio", right: true, cell: (r) => r.inicio },
              { title: "Término", right: true, cell: (r) => r.fin },
            ]} />
          </Card>
        </>
      )}
      {data.item_codes.length > 0 && (
        <Card title="Avance por código de montaje">
          <CodeFilter label="Códigos de montaje" options={data.item_codes} value={params.codes} onChange={(codes) => set({ codes })} />
          <Table rows={data.items} columns={[
            { title: "ITEM", cell: (r) => <b>{r.ITEM}</b> },
            { title: "Descripción", cell: (r) => r.assembly_description },
            { title: "Unidad", cell: (r) => (r.Unidad === "kg" ? "Kg" : r.Unidad) },
            { title: "Cantidad total", right: true, cell: (r) => num(r["Cantidad total"], 2) },
            { title: "Cantidad ejecutada", right: true, cell: (r) => num(r["Cantidad ejecutada"], 2) },
            { title: "% Avance", right: true, cell: (r) => `${num(r.pct_ejecutado)} %` },
            { title: "Elementos", right: true, cell: (r) => r.Elementos },
            { title: "Ejecutados", right: true, cell: (r) => r["Elementos ejecutados"] },
          ]} />
          {data.item_fig && <div className="mt-4"><Plot figure={data.item_fig} /></div>}
        </Card>
      )}
      {data.viewer && <Viewer key={params.frente} frente={params.frente} initial={data.viewer} />}
    </div>
  );
}
