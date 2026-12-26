'use client';
// Torre de control: lo que un directivo necesita ver al abrir, sin escoger filtros.
// Todos los indicadores vienen de una sola función en la base (torre_control), exacta y rápida.
// La última consulta queda guardada en el teléfono para verla sin señal.
import { useEffect, useMemo, useState } from 'react';
import { ResponsiveContainer, ComposedChart, Bar, Line, XAxis, YAxis, Tooltip, CartesianGrid } from 'recharts';
import { supabase } from '@/lib/supabase';
import { Icono } from '@/components/Icono';

type Serie = { fecha: string; presentes: number; ausentes: number; reportes: number; horas_perdidas: number; zodme_m3: number };
type Meta = { actividad: string; esp: string; unidad: string | null; meta: number; acumulado: number; en_rango: number; pct: number };
type EspR = { esp: string; reportes: number; ultimo: string | null; presentes: number; ausentes: number; horas_perdidas: number };
type Hoy = { esp: string; programada: boolean; reporte: 'aprobado' | 'enviado' | null };
type Datos = {
  rango: { reportes: number; aprobados: number; presentes: number; ausentes: number; horas_trabajadas: number; horas_perdidas: number;
           incidentes: number; zodme_entrada: number; zodme_salida: number; viajes: number; inspecciones_kit: number };
  global: { hallazgos_abiertos: number; hallazgos_vencidos: number; ultimo_accidente: string | null; ultimo_incidente: string | null;
            ultima_aprobacion: string | null; por_aprobar: number };
  hoy: Hoy[]; serie: Serie[]; metas: Meta[]; especialidades: EspR[];
};

const CLAVE = 'pds360:torre';
const fechaLocal = (d: Date) => d.toLocaleDateString('en-CA');
const diasEntre = (a: string, b: string) => Math.round((new Date(b + 'T12:00').getTime() - new Date(a + 'T12:00').getTime()) / 86400000);
const n0 = (v: number) => Math.round(v).toLocaleString('es-CO');
const fCorta = (f: string) => new Date(f + 'T12:00').toLocaleDateString('es-CO', { day: 'numeric', month: 'short' }).replace('.', '');

const PERIODOS = [
  { k: 'semana', t: '7 días' }, { k: 'mes', t: 'Este mes' }, { k: 'trimestre', t: '90 días' }, { k: 'todo', t: 'Todo el proyecto' },
] as const;
type Periodo = typeof PERIODOS[number]['k'];

function rangoDe(p: Periodo, hoy: string): [string, string] {
  const d = new Date(hoy + 'T12:00');
  if (p === 'semana') { const x = new Date(d); x.setDate(x.getDate() - 6); return [fechaLocal(x), hoy]; }
  if (p === 'trimestre') { const x = new Date(d); x.setDate(x.getDate() - 89); return [fechaLocal(x), hoy]; }
  if (p === 'todo') return ['2026-01-01', hoy];
  return [hoy.slice(0, 8) + '01', hoy];
}

function Kpi({ titulo, valor, detalle, tono = 'normal', icono }: { titulo: string; valor: string; detalle?: string; tono?: 'normal' | 'bien' | 'alerta' | 'aviso'; icono: string }) {
  const c = { normal: 'bg-marca-claro text-marca', bien: 'bg-verde-claro text-verde', alerta: 'bg-alerta-claro text-alerta', aviso: 'bg-sol-claro text-sol-osc' }[tono];
  return (
    <div className="card p-3.5 sm:p-4">
      <div className="flex items-center gap-2">
        <span className={`grid place-items-center w-8 h-8 rounded-lg shrink-0 ${c}`}><Icono nombre={icono} className="w-4 h-4" /></span>
        <span className="text-[13px] text-suave font-medium leading-tight">{titulo}</span>
      </div>
      <div className="text-2xl font-bold tracking-tight leading-tight tabular-nums mt-2">{valor}</div>
      {detalle && <div className="text-[12px] text-tenue leading-snug">{detalle}</div>}
    </div>
  );
}

export function TorreControl() {
  const hoy = fechaLocal(new Date());
  const [periodo, setPeriodo] = useState<Periodo>('mes');
  const [datos, setDatos] = useState<Datos | null>(() => {
    try { const g = JSON.parse(localStorage.getItem(CLAVE) || 'null'); return g?.periodo === 'mes' ? g.datos : null; } catch { return null; }
  });
  const [guardadoEl, setGuardadoEl] = useState<string | null>(null);
  const [cargando, setCargando] = useState(false);
  const [error, setError] = useState('');
  const [desde, hasta] = rangoDe(periodo, hoy);

  useEffect(() => {
    let vivo = true;
    (async () => {
      setCargando(true); setError('');
      const { data, error: e } = await supabase.rpc('torre_control', { p_desde: desde, p_hasta: hasta, p_hoy: hoy });
      if (!vivo) return;
      if (e || !data) {
        try {
          const g = JSON.parse(localStorage.getItem(CLAVE) || 'null');
          if (g?.periodo === periodo && g?.desde === desde) { setDatos(g.datos); setGuardadoEl(g.cuando); }
          else setError('Sin señal: no hay datos guardados de este período.');
        } catch { setError('No se pudieron cargar los indicadores.'); }
      } else {
        setDatos(data as Datos); setGuardadoEl(null);
        try { localStorage.setItem(CLAVE, JSON.stringify({ periodo, desde, cuando: new Date().toLocaleString('es-CO'), datos: data })); } catch {}
      }
      setCargando(false);
    })();
    return () => { vivo = false; };
  }, [desde, hasta, hoy, periodo]);

  const alertas = useMemo(() => {
    if (!datos) return [];
    const a: { t: string; d: string; tono: 'alerta' | 'aviso' }[] = [];
    const g = datos.global;
    const sinReporte = datos.hoy.filter((h) => h.programada && !h.reporte);
    if (sinReporte.length) a.push({ tono: 'aviso', t: `${sinReporte.length} ${sinReporte.length === 1 ? 'especialidad programada' : 'especialidades programadas'} hoy sin reporte`, d: sinReporte.map((h) => h.esp).join(', ') });
    if (g.ultima_aprobacion && diasEntre(g.ultima_aprobacion, hoy) > 7)
      a.push({ tono: 'alerta', t: `Aprobación de reportes detenida hace ${diasEntre(g.ultima_aprobacion, hoy)} días`, d: `${g.por_aprobar} reportes del último mes esperan aprobación. Último aprobado: ${fCorta(g.ultima_aprobacion)}.` });
    if (g.hallazgos_vencidos) a.push({ tono: 'alerta', t: `${g.hallazgos_vencidos} hallazgos ambientales vencidos`, d: `Pasó la fecha de compromiso y siguen abiertos (${g.hallazgos_abiertos} abiertos en total).` });
    const superadas = datos.metas.filter((m) => m.acumulado > m.meta * 1.2);
    if (superadas.length) a.push({ tono: 'aviso', t: `${superadas.length} metas superadas por más del 20 %`, d: 'Revisar si la meta está desactualizada: ' + superadas.slice(0, 3).map((m) => m.actividad.trim()).join(', ') + (superadas.length > 3 ? '…' : '') });
    const quietas = datos.especialidades.filter((e) => e.ultimo && diasEntre(e.ultimo, hoy) > 5);
    if (quietas.length && periodo !== 'semana') a.push({ tono: 'aviso', t: `${quietas.length} especialidades sin reportar hace más de 5 días`, d: quietas.map((e) => `${e.esp} (${fCorta(e.ultimo!)})`).join(', ') });
    return a;
  }, [datos, hoy, periodo]);

  const r = datos?.rango;
  const asistPct = r && r.presentes + r.ausentes > 0 ? Math.round((r.presentes / (r.presentes + r.ausentes)) * 100) : null;
  const diasSinAcc = datos?.global.ultimo_incidente ? diasEntre(datos.global.ultimo_incidente, hoy) : null;
  const serie = useMemo(() => (datos?.serie || []).filter((s, i, arr) => periodo !== 'todo' || s.presentes || s.reportes || i === arr.length - 1)
    .map((s) => ({ ...s, dia: fCorta(s.fecha) })), [datos, periodo]);

  return (
    <section className="space-y-4" aria-label="Torre de control">
      <div className="rounded-2xl bg-bosque text-white p-5 sm:p-6">
        <div className="flex flex-wrap items-end justify-between gap-3">
          <div>
            <div className="text-sol text-[13px] font-semibold">Torre de control</div>
            <h2 className="text-2xl sm:text-3xl font-bold tracking-tight leading-tight">
              {!datos ? 'Cargando el estado del proyecto…' : alertas.some((x) => x.tono === 'alerta') ? 'El proyecto avanza, con frentes que requieren atención' : 'El proyecto avanza sin alertas críticas'}
            </h2>
            <p className="text-[13px] text-white/70 mt-1">{fCorta(desde)} – {fCorta(hasta)}{guardadoEl ? ` · sin señal, datos guardados el ${guardadoEl}` : cargando ? ' · actualizando…' : ''}</p>
          </div>
          <div className="flex flex-wrap gap-1.5 print:hidden" role="tablist" aria-label="Período">
            {PERIODOS.map((p) => (
              <button key={p.k} role="tab" aria-selected={periodo === p.k} onClick={() => setPeriodo(p.k)}
                className={`px-3 py-2 rounded-lg text-[13px] font-semibold min-h-[40px] transition ${periodo === p.k ? 'bg-sol text-sol-osc' : 'bg-white/10 hover:bg-white/20 text-white'}`}>{p.t}</button>
            ))}
            <button onClick={() => window.print()} className="px-3 py-2 rounded-lg text-[13px] font-semibold min-h-[40px] bg-white/10 hover:bg-white/20">PDF</button>
          </div>
        </div>
        {datos && (
          <div className="mt-4 flex flex-wrap gap-2">
            {datos.hoy.length === 0 && <span className="text-[13px] text-white/70">Hoy no hay actividades programadas.</span>}
            {datos.hoy.map((h) => (
              <span key={h.esp} className={`inline-flex items-center gap-1.5 rounded-full px-3 py-1 text-[13px] font-semibold ${h.reporte === 'aprobado' ? 'bg-verde text-white' : h.reporte ? 'bg-white text-bosque' : 'bg-white/10 text-white/80 ring-1 ring-white/25'}`}>
                <span className={`w-2 h-2 rounded-full ${h.reporte === 'aprobado' ? 'bg-white' : h.reporte ? 'bg-verde' : 'bg-sol'}`} />
                {h.esp}<span className="font-normal opacity-80">· {h.reporte === 'aprobado' ? 'aprobado' : h.reporte ? 'reportó' : 'pendiente'}</span>
              </span>
            ))}
          </div>
        )}
      </div>

      {error && <div className="card p-4 text-sm text-alerta">{error}</div>}

      {alertas.length > 0 && (
        <div className="grid gap-2 sm:grid-cols-2 [&>*]:min-w-0">
          {alertas.map((a) => (
            <div key={a.t} className={`rounded-xl p-3.5 border ${a.tono === 'alerta' ? 'bg-alerta-claro border-alerta/30' : 'bg-sol-claro border-sol/50'}`}>
              <div className={`font-semibold text-[14px] ${a.tono === 'alerta' ? 'text-alerta' : 'text-sol-osc'}`}>{a.t}</div>
              <div className="text-[13px] text-suave leading-snug mt-0.5">{a.d}</div>
            </div>
          ))}
        </div>
      )}

      {r && datos && (
        <>
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-2.5 [&>*]:min-w-0">
            <Kpi icono="asistencia" titulo="Asistencia" valor={asistPct === null ? '—' : `${asistPct} %`} detalle={`${n0(r.presentes)} presentes · ${n0(r.ausentes)} ausencias`} tono={asistPct !== null && asistPct < 90 ? 'aviso' : 'bien'} />
            <Kpi icono="reloj" titulo="Horas-hombre" valor={n0(r.horas_trabajadas)} detalle={`${n0(r.horas_perdidas)} h perdidas por clima u otras causas`} />
            <Kpi icono="escudo" titulo="Días sin incidentes" valor={diasSinAcc === null ? '—' : n0(diasSinAcc)} detalle={`${r.incidentes} novedades de seguridad en el período`} tono={diasSinAcc !== null && diasSinAcc >= 30 ? 'bien' : 'aviso'} />
            <Kpi icono="reporte" titulo="Reportes del día" valor={n0(r.reportes)} detalle={`${r.aprobados} aprobados · ${r.reportes - r.aprobados} sin aprobar`} tono={r.reportes && r.aprobados / r.reportes < 0.5 ? 'alerta' : 'normal'} />
            <Kpi icono="maquina" titulo="ZODME" valor={`${n0(r.zodme_entrada)} m³`} detalle={`entrada · ${n0(r.zodme_salida)} m³ salida · ${n0(r.viajes)} viajes`} />
            <Kpi icono="alerta" titulo="Hallazgos ambientales" valor={n0(datos.global.hallazgos_abiertos)} detalle={`abiertos · ${datos.global.hallazgos_vencidos} vencidos`} tono={datos.global.hallazgos_vencidos ? 'alerta' : 'bien'} />
            <Kpi icono="check" titulo="Inspecciones de kit" valor={n0(r.inspecciones_kit)} detalle="en el período" />
            <Kpi icono="avance" titulo="Metas cumplidas" valor={`${datos.metas.filter((m) => m.pct >= 100).length} de ${datos.metas.length}`} detalle="actividades con meta definida" />
          </div>

          {serie.length > 1 && (
            <div className="card p-4">
              <div className="flex flex-wrap items-baseline justify-between gap-2 mb-2">
                <h3 className="font-bold">Personal en campo y reportes por día</h3>
                <span className="text-[12px] text-tenue">barras: personas presentes · línea: reportes enviados</span>
              </div>
              <div className="h-56">
                <ResponsiveContainer width="100%" height="100%">
                  <ComposedChart data={serie} margin={{ top: 6, right: 6, left: -18, bottom: 0 }}>
                    <CartesianGrid stroke="#e6e9f0" vertical={false} />
                    <XAxis dataKey="dia" tick={{ fontSize: 11, fill: '#5b6478' }} interval="preserveStartEnd" minTickGap={18} />
                    <YAxis yAxisId="p" tick={{ fontSize: 11, fill: '#5b6478' }} allowDecimals={false} />
                    <YAxis yAxisId="r" orientation="right" tick={{ fontSize: 11, fill: "#b08400" }} allowDecimals={false} width={28} />
                    <Tooltip formatter={(v, k) => [v as number, k === 'presentes' ? 'Presentes' : k === 'reportes' ? 'Reportes' : String(k)]} labelStyle={{ fontWeight: 600 }} />
                    <Bar yAxisId="p" dataKey="presentes" fill="#003b7a" radius={[4, 4, 0, 0]} maxBarSize={22} />
                    <Line yAxisId="r" dataKey="reportes" stroke="#e0a800" strokeWidth={2.5} dot={false} />
                  </ComposedChart>
                </ResponsiveContainer>
              </div>
            </div>
          )}

          <div className="grid gap-4 lg:grid-cols-2 [&>*]:min-w-0">
            {datos.metas.length > 0 && (
              <div className="card p-4">
                <h3 className="font-bold mb-1">Avance contra la meta</h3>
                <p className="text-[12px] text-tenue mb-3">Acumulado del proyecto · lo hecho en el período entre paréntesis</p>
                <div className="space-y-3">
                  {datos.metas.map((m) => (
                    <div key={m.actividad + m.esp}>
                      <div className="flex justify-between gap-3 text-[13px]">
                        <span className="font-semibold truncate">{m.actividad.trim()}<span className="font-normal text-tenue"> · {m.esp}</span></span>
                        <span className="tabular-nums shrink-0 font-semibold">{m.pct} %</span>
                      </div>
                      <div className="h-2.5 rounded-full bg-linea mt-1 overflow-hidden">
                        <div className={`h-full rounded-full ${m.pct >= 100 ? 'bg-verde' : m.pct >= 60 ? 'bg-marca' : 'bg-sol'}`} style={{ width: `${Math.max(2, m.pct)}%` }} />
                      </div>
                      <div className="text-[12px] text-tenue mt-0.5 tabular-nums">{n0(m.acumulado)} de {n0(m.meta)} {m.unidad?.trim() || ''} (+{n0(m.en_rango)}){m.acumulado > m.meta * 1.2 ? ' · revisar meta' : ''}</div>
                    </div>
                  ))}
                </div>
              </div>
            )}
            {datos.especialidades.length > 0 && (
              <div className="card p-4">
                <h3 className="font-bold mb-3">Por especialidad</h3>
                <div className="overflow-x-auto">
                  <table className="w-full text-[13px]">
                    <thead><tr className="text-left text-suave border-b border-linea">
                      <th className="py-2 pr-2 font-semibold">Especialidad</th><th className="py-2 px-2 font-semibold text-right">Reportes</th>
                      <th className="py-2 px-2 font-semibold text-right">Asistencia</th><th className="py-2 px-2 font-semibold text-right">H. perdidas</th><th className="py-2 pl-2 font-semibold text-right">Último</th>
                    </tr></thead>
                    <tbody>
                      {datos.especialidades.map((e) => {
                        const tot = e.presentes + e.ausentes; const pct = tot ? Math.round((e.presentes / tot) * 100) : null;
                        const dias = e.ultimo ? diasEntre(e.ultimo, hoy) : null;
                        return (
                          <tr key={e.esp} className="border-b border-linea last:border-0">
                            <td className="py-2 pr-2 font-semibold">{e.esp}</td>
                            <td className="py-2 px-2 text-right tabular-nums">{e.reportes}</td>
                            <td className={`py-2 px-2 text-right tabular-nums ${pct !== null && pct < 90 ? 'text-alerta font-semibold' : ''}`}>{pct === null ? '—' : `${pct} %`}</td>
                            <td className="py-2 px-2 text-right tabular-nums">{n0(e.horas_perdidas)}</td>
                            <td className={`py-2 pl-2 text-right whitespace-nowrap ${dias !== null && dias > 5 ? 'text-alerta font-semibold' : 'text-suave'}`}>{dias === 0 ? 'hoy' : dias === 1 ? 'ayer' : e.ultimo ? fCorta(e.ultimo) : '—'}</td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        </>
      )}
    </section>
  );
}
