import { fmt, paretoCausas, porCampo } from "./lpMetrics.js";

function BarPair({ label, programadas, completadas, ppc, max }) {
  const width = (value) => (max ? `${(value / max) * 100}%` : "0%");
  return (
    <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-x-3 gap-y-1 border-t border-line py-2 first:border-0">
      <div className="truncate text-sm font-semibold" title={label}>{label}</div>
      <div className="text-right text-sm font-extrabold">{ppc === null ? "—" : `${fmt(ppc, 0)} % PPC`}</div>
      <div className="col-span-2 space-y-1">
        <div className="flex items-center gap-2 text-xs text-muted">
          <span className="w-24 shrink-0">Programadas</span>
          <div className="h-3 flex-1 rounded bg-canvas"><div className="h-3 rounded bg-slate-400" style={{ width: width(programadas) }} /></div>
          <span className="w-6 text-right font-bold">{programadas}</span>
        </div>
        <div className="flex items-center gap-2 text-xs text-muted">
          <span className="w-24 shrink-0">Completadas</span>
          <div className="h-3 flex-1 rounded bg-canvas"><div className="h-3 rounded bg-emerald-600" style={{ width: width(completadas) }} /></div>
          <span className="w-6 text-right font-bold">{completadas}</span>
        </div>
      </div>
    </div>
  );
}

function Bloque({ titulo, nota, children }) {
  return (
    <section className="rounded-xl border border-line bg-white p-4">
      <h3 className="text-sm font-extrabold">{titulo}</h3>
      {nota && <p className="mb-2 text-xs text-muted">{nota}</p>}
      {children}
    </section>
  );
}

export default function LpDashboard({ acts }) {
  const porResponsable = porCampo(acts, "responsable", "Sin responsable");
  const porSubcontrato = porCampo(acts, "subcontrato", "Sin subcontrato");
  const pareto = paretoCausas(acts);
  const maxResp = Math.max(1, ...porResponsable.map((g) => g.programadas));
  const maxSub = Math.max(1, ...porSubcontrato.map((g) => g.programadas));
  const totalCausas = pareto.reduce((s, c) => s + c.n, 0);

  return (
    <div className="mt-6 grid gap-4 lg:grid-cols-3">
      <Bloque titulo="Desempeño por profesional" nota="Actividades programadas frente a completadas al 100 %.">
        {porResponsable.length === 0 && <p className="text-sm text-muted">Sin actividades con meta.</p>}
        {porResponsable.map((g) => (
          <BarPair key={g.nombre} label={g.nombre} programadas={g.programadas} completadas={g.completadas} ppc={g.ppc} max={maxResp} />
        ))}
      </Bloque>

      <Bloque titulo="Desempeño por subcontrato" nota="Mismo cálculo, agrupado por empresa contratista.">
        {porSubcontrato.length === 0 && <p className="text-sm text-muted">Sin actividades con meta.</p>}
        {porSubcontrato.map((g) => (
          <BarPair key={g.nombre} label={g.nombre} programadas={g.programadas} completadas={g.completadas} ppc={g.ppc} max={maxSub} />
        ))}
      </Bloque>

      <Bloque titulo="Causas de no cumplimiento (Pareto)" nota="Solo actividades con meta bajo 100 % y causa registrada.">
        {pareto.length === 0 && <p className="text-sm text-muted">No hay causas registradas en esta semana.</p>}
        {pareto.length > 0 && (
          <>
            <p className="mb-2 text-xs text-muted">{totalCausas} actividades con causa registrada.</p>
            <table className="w-full text-sm">
              <thead className="text-left text-xs text-muted">
                <tr><th className="py-1">Causa</th><th className="text-right">N°</th><th className="text-right">%</th><th className="text-right">Acum.</th></tr>
              </thead>
              <tbody>
                {pareto.map((c) => (
                  <tr key={c.causa} className="border-t border-line">
                    <td className="py-1.5 pr-2">
                      <div className="truncate" title={c.causa}>{c.causa}</div>
                      <div className="h-2 rounded bg-canvas"><div className="h-2 rounded bg-rose-600" style={{ width: `${c.pct}%` }} /></div>
                    </td>
                    <td className="text-right font-bold">{c.n}</td>
                    <td className="text-right">{fmt(c.pct, 0)} %</td>
                    <td className="text-right text-muted">{fmt(c.acumulado, 0)} %</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </>
        )}
      </Bloque>
    </div>
  );
}
