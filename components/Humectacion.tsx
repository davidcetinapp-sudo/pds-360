'use client';
// Ambiental · Registros · Humectación de vías (F-AM-509-12).
// Operador: elige inspector, carrotanque y clima → Iniciar / Pausar / Se acabó el agua / Finalizar.
// Traccar Client manda la ubicación todo el tiempo; PDS 360 parte el recorrido por vías y reparte el agua por tiempo.
// En vivo: dónde va cada carrotanque y si está regando o solo transitando. Recorridos: filtros, mapa y exportes.
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { supabase, type Profile } from '@/lib/supabase';
import { Icono } from '@/components/Icono';
import { Badge, Encabezado, Modal } from '@/components/KitAmbiental';
import { MapaHum, type Linea, type Marcador } from '@/components/MapaHum';
import { aCTM12, textoCTM } from '@/lib/humectacion/ctm12';
import {
  IndiceVias, calcularTramos, distanciaRecorrida, textoPasadas, tramoSinGPS, viasDesdeDXF,
  type Posicion, type Tramo, type Via,
} from '@/lib/humectacion/vias';
import {
  agregarPunto, encolar, enviarColaHum, esErrorDeRed, guardarActual, guardarCatalogos, guardarUltimo, leerActual, leerCarros, leerCola,
  leerHoy, leerInspectores, leerPuntos, leerUltimo, leerVias, pendientesHum,
  type Carrotanque, type Clima, type Inspector, type Recorrido,
} from '@/lib/humectacion/cola';
import {
  CODIGO_FORMATO, csvPuntos, descargarBlob, descargarExcel, duracion, excelHumectacion, fechaDMY, filasRegistro, fmt, geojson, hora12, horaHM, kml, textoMes,
} from '@/lib/humectacion/formato';
import { PROYECTO_NOMBRE } from '@/lib/proyecto';

type Toast = (k: 'ok' | 'err' | 'info', m: string) => void;
export type VistaHum = 'operador' | 'vivo' | 'recorridos' | 'config';

const iso = (d: Date) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const hoyISO = () => iso(new Date());
const sumarDias = (f: string, n: number) => { const [y, m, d] = f.split('-').map(Number); return iso(new Date(y, m - 1, d + n)); };
const uuid = () => (typeof crypto !== 'undefined' && 'randomUUID' in crypto) ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); });
const CLIMAS: { v: Clima; e: string }[] = [{ v: 'Soleado', e: '☀️' }, { v: 'Nublado', e: '☁️' }, { v: 'Lluvia', e: '🌧️' }];
const hace = (ts: string | null | undefined, ahora = Date.now()) => {
  if (!ts) return 'nunca'; const s = Math.max(0, Math.round((ahora - Date.parse(ts)) / 1000));
  if (s < 60) return `hace ${s} s`; if (s < 3600) return `hace ${Math.round(s / 60)} min`;
  if (s < 86400) return `hace ${Math.floor(s / 3600)} h ${Math.round((s % 3600) / 60)} min`; return `el ${new Date(ts).toLocaleDateString('es-CO')}`;
};

export const puedeRegistrarHum = (u: Profile) => ['admin', 'lider', 'tecnico', 'registrador'].includes(u.rol);
const puedeConfigurar = (u: Profile) => ['admin', 'lider'].includes(u.rol);

/** Segundos regando de un recorrido (de Iniciar a Se acabó el agua o Finalizar, sin pausas). */
function segundosRegando(r: Pick<Recorrido, 'inicio' | 'agua_agotada' | 'fin' | 'pausas'>, ahora = Date.now()) {
  const fin = Date.parse(r.agua_agotada || r.fin || new Date(ahora).toISOString());
  let s = fin - Date.parse(r.inicio);
  for (const p of r.pausas || []) { const a = Date.parse(p.desde), b = p.hasta ? Date.parse(p.hasta) : fin; s -= Math.max(0, Math.min(b, fin) - Math.max(a, Date.parse(r.inicio))); }
  return Math.max(0, s / 1000);
}

/** Ubicaciones de un carrotanque entre dos instantes (Traccar y app), en orden. */
async function posicionesDe(carro: string, desde: string, hasta: string): Promise<Posicion[]> {
  const out: Posicion[] = [];
  for (let i = 0; ; i += 1000) {
    const { data, error } = await supabase.from('hum_posiciones').select('ts,lat,lon,velocidad,precision_m,fuente')
      .eq('carrotanque_id', carro).gte('ts', desde).lte('ts', hasta).order('ts').range(i, i + 999);
    if (error) throw error;
    out.push(...(data || []).map(p => ({ ts: p.ts as string, lat: p.lat as number, lon: p.lon as number, velocidad: p.velocidad as number | null, precision: p.precision_m as number | null, fuente: p.fuente as string | null })));
    if (!data || data.length < 1000) break;
  }
  return out;
}
/** Une las ubicaciones del servidor con las tomadas por la app que aún no se han enviado. */
function conLocales(carro: string, desde: string, hasta: string, pos: Posicion[]) {
  const a = Date.parse(desde), b = Date.parse(hasta);
  const loc = leerPuntos().filter(p => p.carro === carro && Date.parse(p.ts) >= a && Date.parse(p.ts) <= b)
    .map(p => ({ ts: p.ts, lat: p.lat, lon: p.lon, velocidad: p.vel ?? null, precision: p.prec ?? null, fuente: 'app' }));
  return [...pos, ...loc].sort((x, y) => x.ts.localeCompare(y.ts));
}
/** Menos puntos para mapas y exportes (uno cada `seg` segundos). */
function adelgazar(p: Posicion[], seg = 10) {
  const out: Posicion[] = []; let t = -Infinity;
  for (const x of p) { const v = Date.parse(x.ts); if (v - t >= seg * 1000) { out.push(x); t = v; } }
  if (p.length && out[out.length - 1] !== p[p.length - 1]) out.push(p[p.length - 1]);
  return out;
}

/** Tramos del recorrido: los guardados, o calculados con las ubicaciones. */
function tramosDe(r: Recorrido, pos: Posicion[], indice: IndiceVias | null): Tramo[] {
  if (r.tramos && r.tramos.length) return r.tramos;
  const agua = r.agua_total_m3 ?? (r.agua_agotada ? r.capacidad_m3 : 0);
  const datos = { ...r, agua_total_m3: agua };
  const t = indice && pos.length ? calcularTramos(datos, pos, indice) : [];
  return t.length ? t : (r.fin || r.agua_agotada) ? [tramoSinGPS(datos)] : [];
}

/** Trazo resumido para guardar en el recorrido: un punto cada 15 s. */
function hacerTrazo(pos: Posicion[]): [number, number, number][] {
  return adelgazar(pos, 15).map(p => [Math.round(Date.parse(p.ts) / 1000), Math.round(p.lat * 1e6) / 1e6, Math.round(p.lon * 1e6) / 1e6]);
}
/** Ubicaciones de un recorrido: las guardadas; si ya se borraron (pasados 3 días), su trazo resumido. */
async function posicionesRec(r: Recorrido): Promise<Posicion[]> {
  const p = r.carrotanque_id ? await posicionesDe(r.carrotanque_id, r.inicio, r.fin || r.agua_agotada || new Date().toISOString()).catch(() => [] as Posicion[]) : [];
  if (p.length || !r.trazo?.length) return p;
  return r.trazo.map(([t, lat, lon]) => ({ ts: new Date(t * 1000).toISOString(), lat, lon }));
}
/**
 * Fija los tramos (y el trazo) de los recorridos finalizados que aún no los tienen, cuando ya llegó todo:
 * Traccar mandó ubicaciones posteriores al fin, o pasaron 3 días. Desde ese momento las ubicaciones
 * sueltas del recorrido se pueden borrar (la base las borra 3 días después).
 */
async function fijarPendientes(recs: Recorrido[], indice: IndiceVias | null, uid: string, todos: boolean, pos: Record<string, Posicion[]> = {}) {
  const pend = recs.filter(r => r.estado === 'finalizado' && r.fin && !r.tramos?.length && r.carrotanque_id && (todos || r.usuario_id === uid));
  if (!indice || !pend.length) return 0;
  const { data: frescos, error } = await supabase.from('hum_carrotanques').select('id,ult_ts');
  if (error) return 0;
  let n = 0;
  for (const r of pend) {
    const c = (frescos || []).find(x => x.id === r.carrotanque_id) as { ult_ts?: string | null } | undefined;
    const listo = (c?.ult_ts && Date.parse(c.ult_ts) >= Date.parse(r.fin!)) || Date.now() - Date.parse(r.fin!) > 72 * 3600000;
    if (!listo) continue;
    const p = pos[r.id] ?? await posicionesDe(r.carrotanque_id!, r.inicio, r.fin!).catch(() => null);
    if (!p) continue;
    const t = tramosDe(r, p, indice);
    if (!t.length) continue;
    const trazo = p.length ? hacerTrazo(p) : null;
    const { error: e } = await supabase.from('hum_recorridos').update({ tramos: t, trazo }).eq('id', r.id);
    if (!e) { r.tramos = t; r.trazo = trazo; n++; }
  }
  return n;
}

// ══════════════════════════════════════════════════════════════════════
export function HumectacionModule({ user, showToast, inicial }: { user: Profile; showToast: Toast; inicial?: VistaHum }) {
  const registra = puedeRegistrarHum(user);
  const esCliente = user.rol === 'cliente';
  const[vista, setVista] = useState<VistaHum>(inicial || (registra ? 'operador' : 'vivo'));
  const[insp, setInsp] = useState<Inspector[]>(() => typeof window !== 'undefined' ? leerInspectores() : []);
  const[carros, setCarros] = useState<Carrotanque[]>(() => typeof window !== 'undefined' ? leerCarros() : []);
  const[vias, setVias] = useState<Via[]>(() => typeof window !== 'undefined' ? leerVias() : []);
  const[faltaBase, setFaltaBase] = useState(false);

  const cargar = useCallback(async () => {
    const [a, b, c] = await Promise.all([
      supabase.from('hum_inspectores').select('id,nombre,activo,orden').order('orden').order('nombre'),
      supabase.from('hum_carrotanques').select('*').order('placa'),
      supabase.from('hum_vias').select('id,nombre,capa,color,lineas,longitud_m,activo,orden').eq('activo', true).order('orden'),
    ]);
    if (a.error?.code === '42P01' || a.error?.message?.includes('hum_inspectores')) { setFaltaBase(true); return; }
    if (!a.error && a.data) setInsp(a.data as Inspector[]);
    if (!b.error && b.data) setCarros(b.data as Carrotanque[]);
    if (!c.error && c.data) setVias((c.data as Via[]).map(v => ({ ...v, longitud_m: +v.longitud_m })));
    guardarCatalogos({ insp: a.data as Inspector[] | undefined, carros: b.data as Carrotanque[] | undefined, vias: c.data as Via[] | undefined });
  }, []);
  useEffect(() => { if (esCliente) return; const t = setTimeout(() => { void cargar(); }, 0); return () => clearTimeout(t); }, [cargar, esCliente]);
  const indice = useMemo(() => vias.length ? new IndiceVias(vias) : null, [vias]);

  const tabs: { k: VistaHum; t: string; show: boolean }[] = [
    { k: 'operador', t: 'Registrar', show: registra },
    { k: 'vivo', t: 'En vivo', show: true },
    { k: 'recorridos', t: 'Recorridos', show: true },
    { k: 'config', t: 'Configuración', show: puedeConfigurar(user) },
  ];
  if (esCliente) return (
    <div className="space-y-4 max-w-6xl mx-auto">
      <Encabezado titulo="Humectación de vías" sub={`${CODIGO_FORMATO} · Registro de humectación de vías`} />
      <div className="card p-4 text-sm text-suave">Este registro es de uso interno del equipo del proyecto.</div>
    </div>
  );
  return (
    <div className="space-y-4 max-w-6xl mx-auto">
      <Encabezado titulo="Humectación de vías" sub={`${CODIGO_FORMATO} · Registro de humectación de vías`} />
      {faltaBase && <div className="rounded-xl bg-sol-claro border border-[#f2d675] text-sol-osc px-4 py-3 text-sm">El módulo aún no está activado en la base de datos. Pide al administrador que lo active.</div>}
      <div className="flex gap-1 bg-white border border-linea rounded-xl p-1 overflow-x-auto">
        {tabs.filter(t => t.show).map(t => <button key={t.k} onClick={() => setVista(t.k)}
          className={`flex-1 shrink-0 whitespace-nowrap rounded-lg px-2.5 py-2 text-[13px] sm:text-sm font-semibold ${vista === t.k ? 'bg-marca text-white' : 'text-suave hover:bg-fondo'}`}>{t.t}</button>)}
      </div>
      {vista === 'operador' && registra && <Operador user={user} insp={insp.filter(i => i.activo !== false)} carros={carros.filter(c => c.activo !== false)} vias={vias} indice={indice} showToast={showToast} />}
      {vista === 'vivo' && <EnVivo carros={carros.filter(c => c.activo !== false)} vias={vias} indice={indice} />}
      {vista === 'recorridos' && <Recorridos user={user} carros={carros} insp={insp} vias={vias} indice={indice} showToast={showToast} />}
      {vista === 'config' && puedeConfigurar(user) && <Configuracion insp={insp} carros={carros} vias={vias} onCambio={cargar} showToast={showToast} />}
    </div>
  );
}

// ══ OPERADOR ═══════════════════════════════════════════════════════════
function obtenerPosicion(ultima: GeolocationPosition | null): Promise<{ lat: number; lon: number } | null> {
  if (ultima && Date.now() - ultima.timestamp < 30000) return Promise.resolve({ lat: ultima.coords.latitude, lon: ultima.coords.longitude });
  if (typeof navigator === 'undefined' || !navigator.geolocation) return Promise.resolve(null);
  return new Promise(res => navigator.geolocation.getCurrentPosition(
    p => res({ lat: p.coords.latitude, lon: p.coords.longitude }),
    () => res(ultima ? { lat: ultima.coords.latitude, lon: ultima.coords.longitude } : null),
    { enableHighAccuracy: true, timeout: 8000, maximumAge: 15000 }));
}

function Operador({ user, insp, carros, vias, indice, showToast }: { user: Profile; insp: Inspector[]; carros: Carrotanque[]; vias: Via[]; indice: IndiceVias | null; showToast: Toast }) {
  const ult = typeof window !== 'undefined' ? leerUltimo() : {};
  const[actual, setActual] = useState<Recorrido | null>(() => typeof window !== 'undefined' ? leerActual() : null);
  const[inspector, setInspector] = useState(ult.inspector || '');
  const[carroId, setCarroId] = useState(ult.carro || '');
  const[clima, setClima] = useState<Clima | null>(null);
  const[pos, setPos] = useState<GeolocationPosition | null>(null);
  const[errGPS, setErrGPS] = useState('');
  const[track, setTrack] = useState<Posicion[]>([]);
  const[ahora, setAhora] = useState(() => Date.now());
  const[traccarTs, setTraccarTs] = useState<string | null | undefined>(undefined);
  const[finalizando, setFinalizando] = useState<{ fin: string; lat: number | null; lon: number | null } | null>(null);
  const[obs, setObs] = useState('');
  const[aguaUsada, setAguaUsada] = useState('');
  const[resumen, setResumen] = useState<{ r: Recorrido; tramos: Tramo[]; provisional: boolean } | null>(null);
  const[hoy, setHoy] = useState<Recorrido[]>(() => typeof window !== 'undefined' ? leerHoy(hoyISO()) : []);
  const[ocupado, setOcupado] = useState(false);
  const posRef = useRef<GeolocationPosition | null>(null);
  const indiceRef = useRef(indice);
  useEffect(() => { indiceRef.current = indice; }, [indice]);
  const carro = carros.find(c => c.id === (actual?.carrotanque_id || carroId)) || null;

  useEffect(() => { const t = setInterval(() => setAhora(Date.now()), 5000); return () => clearInterval(t); }, []);

  // Recorridos de hoy (del teléfono y del servidor)
  const cargarHoy = useCallback(async () => {
    const f = hoyISO(); const loc = leerHoy(f);
    const { data } = await supabase.from('hum_recorridos').select('*').eq('fecha', f).eq('usuario_id', user.id).order('inicio', { ascending: false });
    const m = new Map<string, Recorrido>(); for (const r of (data || []) as Recorrido[]) m.set(r.id, r); for (const r of loc) m.set(r.id, r);
    setHoy([...m.values()].filter(r => r.estado === 'finalizado').sort((a, b) => b.inicio.localeCompare(a.inicio)));
    // Los recorridos propios de los últimos días que quedaron sin tramos se completan solos
    const { data: pend } = await supabase.from('hum_recorridos').select('*').eq('usuario_id', user.id).eq('estado', 'finalizado').is('tramos', null).gte('fecha', sumarDias(f, -5));
    if (pend?.length) void fijarPendientes(pend as Recorrido[], indiceRef.current, user.id, false);
  }, [user.id]);
  useEffect(() => { const t = setTimeout(() => { void cargarHoy(); }, 0); return () => clearTimeout(t); }, [cargarHoy]);

  // Recorrido que quedó abierto en el servidor (teléfono perdido, sin batería o datos borrados)
  const[sinTerminar, setSinTerminar] = useState<Recorrido[]>([]);
  useEffect(() => {
    if (actual) return;
    let vivo = true;
    supabase.from('hum_recorridos').select('*').eq('usuario_id', user.id).neq('estado', 'finalizado')
      .gte('inicio', new Date(Date.now() - 36 * 3600000).toISOString()).order('inicio', { ascending: false })
      .then(({ data }) => { if (vivo) setSinTerminar(((data || []) as Recorrido[]).filter(r => !leerCola().some(q => q.id === r.id && q.estado === 'finalizado'))); });
    return () => { vivo = false; };
  }, [actual, user.id]);
  function continuar(r: Recorrido) {
    try { guardarActual(r); } catch (e) { showToast('err', String((e as Error).message)); return; }
    setTrack([]); setResumen(null); setActual(r); showToast('ok', 'Recorrido retomado en este teléfono');
  }

  // Estado de Traccar del carrotanque elegido
  const trackRef = useRef<Posicion[]>([]);
  useEffect(() => { trackRef.current = track; }, [track]);
  useEffect(() => {
    if (!carro) return;
    let vivo = true;
    const ver = async () => {
      const { data, error } = await supabase.from('hum_posiciones').select('ts').eq('carrotanque_id', carro.id).eq('fuente', 'traccar').order('ts', { ascending: false }).limit(1);
      if (!vivo) return; if (error) { setTraccarTs(undefined); return; }
      setTraccarTs(data?.[0]?.ts ?? null);
      // Lo nuevo que llegó de Traccar se suma al recorrido en pantalla
      const a = leerActual();
      if (a && a.estado !== 'finalizado' && a.carrotanque_id === carro.id) {
        const t = trackRef.current; const desde = t.length ? t[t.length - 1].ts : a.inicio;
        const nuevos = await posicionesDe(carro.id, desde, new Date(Date.now() + 60000).toISOString()).catch(() => [] as Posicion[]);
        if (vivo && nuevos.length) setTrack(prev => { const m = new Map<string, Posicion>(); for (const x of [...prev, ...nuevos]) m.set(x.ts.slice(0, 19) + (x.fuente || ''), x); return [...m.values()].sort((x, y) => x.ts.localeCompare(y.ts)); });
      }
    };
    void ver(); const t = setInterval(() => { void ver(); }, 20000);
    return () => { vivo = false; clearInterval(t); };
  }, [carro]);

  // GPS del teléfono mientras la pantalla está abierta (respaldo de Traccar y vía actual en pantalla)
  const activo = !!actual && actual.estado !== 'finalizado';
  const[puntosTel, setPuntosTel] = useState(0);
  const registrar = useCallback((p: GeolocationPosition, tsForzado?: number) => {
    posRef.current = p; setPos(p); setErrGPS('');
    const a = leerActual();
    if (!a || a.estado === 'finalizado' || !a.carrotanque_id || (p.coords.accuracy ?? 999) > 100) return;
    const pt = { ts: new Date(tsForzado ?? p.timestamp).toISOString(), lat: p.coords.latitude, lon: p.coords.longitude, vel: p.coords.speed != null ? Math.round(p.coords.speed * 36) / 10 : undefined, rumbo: p.coords.heading ?? undefined, prec: Math.round(p.coords.accuracy) };
    if (agregarPunto({ ...pt, carro: a.carrotanque_id })) setPuntosTel(n => n + 1);
    setTrack(t => { const u = t[t.length - 1]; return u && Date.parse(pt.ts) - Date.parse(u.ts) < 4000 ? t : [...t, { ts: pt.ts, lat: pt.lat, lon: pt.lon, velocidad: pt.vel ?? null, precision: pt.prec, fuente: 'app' }]; });
  }, []);
  useEffect(() => {
    if (typeof navigator === 'undefined' || !navigator.geolocation) return;
    const id = navigator.geolocation.watchPosition(p => registrar(p),
      e => setErrGPS(e.code === 1 ? 'El teléfono no da permiso de ubicación a PDS 360: actívalo en el navegador (candado junto a la dirección › Ubicación › Permitir).' : 'Buscando señal de GPS…'),
      { enableHighAccuracy: true, maximumAge: 5000, timeout: 30000 });
    return () => navigator.geolocation.clearWatch(id);
  }, [registrar]);
  // Con el carro quieto el navegador no avisa: se pide la ubicación cada 15 s mientras hay recorrido
  useEffect(() => {
    if (!activo || typeof navigator === 'undefined' || !navigator.geolocation) return;
    const t = setInterval(() => {
      navigator.geolocation.getCurrentPosition(p => registrar(p), () => {
        // Quieto, el GPS a veces no entrega una lectura nueva: se repite la última (si es de hace menos de 2 min)
        const u = posRef.current;
        if (u && Date.now() - u.timestamp < 120000) registrar(u, Date.now());
      }, { enableHighAccuracy: true, maximumAge: 5000, timeout: 10000 });
    }, 15000);
    return () => clearInterval(t);
  }, [activo, registrar]);
  // La pantalla no se apaga mientras hay un recorrido (si se apaga, el navegador deja de tomar ubicaciones)
  const[pantallaFija, setPantallaFija] = useState<boolean | null>(null);
  useEffect(() => {
    if (!activo) return;
    type WL = { release: () => Promise<void> };
    const nav = navigator as Navigator & { wakeLock?: { request: (t: 'screen') => Promise<WL> } };
    if (!nav.wakeLock) { const t = setTimeout(() => setPantallaFija(false), 0); return () => clearTimeout(t); }
    let lock: WL | null = null; let vivo = true;
    const pedir = () => { if (document.visibilityState !== 'visible') return; nav.wakeLock!.request('screen').then(l => { if (vivo) { lock = l; setPantallaFija(true); } else void l.release(); }).catch(() => setPantallaFija(false)); };
    pedir();
    document.addEventListener('visibilitychange', pedir);
    return () => { vivo = false; document.removeEventListener('visibilitychange', pedir); void lock?.release(); };
  }, [activo]);
  // Envío periódico
  useEffect(() => {
    if (!activo) return;
    const t = setInterval(() => { void enviarColaHum(); }, 30000);
    return () => clearInterval(t);
  }, [activo]);
  // Al volver a abrir con un recorrido en curso: el track hasta ahora
  useEffect(() => {
    if (!actual?.carrotanque_id) return;
    let vivo = true;
    posicionesDe(actual.carrotanque_id, actual.inicio, new Date(Date.now() + 60000).toISOString())
      .catch(() => [] as Posicion[])
      .then(p => { if (vivo) setTrack(t => { const m = new Map<string, Posicion>(); for (const x of [...conLocales(actual.carrotanque_id!, actual.inicio, new Date(Date.now() + 60000).toISOString(), p), ...t]) m.set(x.ts.slice(0, 19) + (x.fuente || ''), x); return [...m.values()].sort((a, b) => a.ts.localeCompare(b.ts)); }); });
    return () => { vivo = false; };
  }, [actual?.id]); // eslint-disable-line react-hooks/exhaustive-deps

  function guardar(r: Recorrido) {
    const x = { ...r, updated_at: new Date().toISOString() };
    try { encolar(x); guardarActual(x.estado === 'finalizado' ? null : x); } catch (e) { showToast('err', String((e as Error).message)); return null; }
    setActual(x.estado === 'finalizado' ? null : x);
    void enviarColaHum().then(res => { if (res.error) showToast('err', `No se pudo enviar el recorrido: ${res.error}`); });
    return x;
  }

  async function iniciar() {
    if (!inspector) { showToast('err', 'Elige el inspector'); return; }
    if (!carro) { showToast('err', 'Elige el carrotanque'); return; }
    if (!clima) { showToast('err', 'Elige la condición climática'); return; }
    setOcupado(true);
    const { data: otros } = await supabase.from('hum_recorridos').select('inspector,inicio').eq('carrotanque_id', carro.id).neq('estado', 'finalizado')
      .gte('inicio', new Date(Date.now() - 18 * 3600000).toISOString()).limit(1);
    if (otros?.length && !window.confirm(`${carro.placa} ya tiene un recorrido abierto (${otros[0].inspector}, desde ${hora12(otros[0].inicio as string)}). Si es un error, ciérralo primero en Recorridos. ¿Iniciar otro de todas formas?`)) { setOcupado(false); return; }
    const p = await obtenerPosicion(posRef.current);
    const r: Recorrido = {
      id: uuid(), fecha: hoyISO(), inspector, carrotanque_id: carro.id, placa: carro.placa, capacidad_m3: +carro.capacidad_m3, clima,
      estado: 'en_curso', inicio: new Date().toISOString(), agua_agotada: null, fin: null, pausas: [],
      inicio_lat: p?.lat ?? null, inicio_lon: p?.lon ?? null, agua_lat: null, agua_lon: null, fin_lat: null, fin_lon: null,
      agua_total_m3: null, observacion: null, tramos: null, usuario_id: user.id,
    };
    guardarUltimo({ inspector, carro: carro.id, clima });
    setTrack([]); setResumen(null);
    if (guardar(r)) showToast('ok', p ? 'Recorrido iniciado' : 'Recorrido iniciado (sin ubicación del teléfono; se usará la de Traccar)');
    setOcupado(false);
  }
  function pausar() {
    if (!actual) return;
    if (actual.estado === 'pausado') {
      const pausas = actual.pausas.map((x, i) => i === actual.pausas.length - 1 && !x.hasta ? { ...x, hasta: new Date().toISOString() } : x);
      guardar({ ...actual, pausas, estado: 'en_curso' }); showToast('ok', 'Recorrido reanudado');
    } else { guardar({ ...actual, pausas: [...actual.pausas, { desde: new Date().toISOString() }], estado: 'pausado' }); showToast('info', 'En pausa: este tiempo no cuenta como riego'); }
  }
  async function sinAgua() {
    if (!actual || !window.confirm('¿Se acabó el agua del carrotanque? Desde ahora el tiempo ya no cuenta como riego.')) return;
    const t = new Date().toISOString(); const p = await obtenerPosicion(posRef.current);
    const pausas = actual.pausas.map(x => x.hasta ? x : { ...x, hasta: t });
    guardar({ ...actual, pausas, estado: 'sin_agua', agua_agotada: t, agua_lat: p?.lat ?? null, agua_lon: p?.lon ?? null });
    showToast('ok', 'Marcado: se acabó el agua. Al terminar, toca Finalizar.');
  }
  async function pedirFin() {
    if (!actual) return;
    const t = new Date().toISOString(); const p = await obtenerPosicion(posRef.current);
    setFinalizando({ fin: t, lat: p?.lat ?? null, lon: p?.lon ?? null });
    setAguaUsada(actual.agua_agotada ? String(actual.capacidad_m3) : ''); setObs('');
  }
  async function finalizar() {
    if (!actual || !finalizando) return;
    let agua = +actual.capacidad_m3;
    if (!actual.agua_agotada) {
      agua = Number(aguaUsada.replace(',', '.'));
      if (!Number.isFinite(agua) || agua < 0 || agua > +actual.capacidad_m3 * 1.05) { showToast('err', `Escribe el agua usada (entre 0 y ${actual.capacidad_m3} m³)`); return; }
    }
    setOcupado(true);
    const pausas = actual.pausas.map(x => x.hasta ? x : { ...x, hasta: finalizando.fin });
    const base: Recorrido = { ...actual, pausas, estado: 'finalizado', fin: finalizando.fin, fin_lat: finalizando.lat, fin_lon: finalizando.lon, agua_total_m3: agua, observacion: obs.trim() || null };
    // Tramos con lo que haya: si Traccar ya mandó todo hasta el final, se guardan fijos; si no, se calculan después.
    let tramos: Tramo[] = []; let fijo = false; let todasPos: Posicion[] = [];
    try {
      const p = actual.carrotanque_id ? await posicionesDe(actual.carrotanque_id, actual.inicio, finalizando.fin) : [];
      const todas = actual.carrotanque_id ? conLocales(actual.carrotanque_id, actual.inicio, finalizando.fin, p) : [];
      todasPos = todas.length ? todas : track;
      tramos = tramosDe({ ...base, tramos: null }, todasPos, indice);
      const { data: u } = actual.carrotanque_id ? await supabase.from('hum_posiciones').select('ts').eq('carrotanque_id', actual.carrotanque_id).eq('fuente', 'traccar').order('ts', { ascending: false }).limit(1) : { data: null };
      const ultTs = (u?.[0]?.ts as string | undefined) ?? null;
      fijo = !!ultTs && ultTs >= finalizando.fin;
    } catch { tramos = tramosDe({ ...base, tramos: null }, track, indice); }
    const r = guardar({ ...base, tramos: fijo ? tramos : null, trazo: fijo && todasPos.length ? hacerTrazo(todasPos) : null });
    setOcupado(false); setFinalizando(null);
    if (r) { setResumen({ r, tramos, provisional: !fijo }); showToast('ok', 'Recorrido guardado'); void cargarHoy(); }
  }

  const viaActual = useMemo(() => {
    if (!pos || !indice) return null;
    const c = aCTM12(pos.coords.latitude, pos.coords.longitude); const v = indice.cercana(c.e, c.n, 25);
    return v ? indice.vias[v.via] : null;
  }, [pos, indice]);
  const regando = actual ? segundosRegando(actual, ahora) : 0;
  const km = useMemo(() => distanciaRecorrida(track) / 1000, [track]);
  const lineas: Linea[] = useMemo(() => track.length > 1 ? [{ id: 'yo', puntos: track.map(p => [p.lat, p.lon] as [number, number]), color: '#22c55e' }] : [], [track]);
  const marcadores: Marcador[] = pos ? [{ id: 'yo', lat: pos.coords.latitude, lon: pos.coords.longitude, color: '#1d7a46', texto: 'Aquí' }] : [];
  const traccarOk = traccarTs && ahora - Date.parse(traccarTs) < 120000;

  // ── Resumen al guardar ──
  if (resumen && !actual) return (
    <div className="max-w-lg mx-auto space-y-3">
      <div className="card p-4 space-y-1">
        <div className="flex justify-between items-start"><h2 className="font-bold text-lg">Recorrido guardado</h2><Badge tono="verde">{fechaDMY(resumen.r.fecha)}</Badge></div>
        <p className="text-sm text-suave">{resumen.r.inspector} · {resumen.r.placa} · {resumen.r.clima}</p>
        <div className="grid grid-cols-3 gap-2 pt-2 text-sm">
          <div><div className="text-suave text-xs">Inicio</div><b>{hora12(resumen.r.inicio)}</b></div>
          <div><div className="text-suave text-xs">Se acabó el agua</div><b>{resumen.r.agua_agotada ? hora12(resumen.r.agua_agotada) : '—'}</b></div>
          <div><div className="text-suave text-xs">Fin</div><b>{hora12(resumen.r.fin)}</b></div>
        </div>
      </div>
      <ListaTramos tramos={resumen.tramos} total={resumen.r.agua_total_m3} />
      {resumen.provisional && <p className="text-xs text-suave text-center">Valores provisionales: se ajustan solos cuando lleguen todas las ubicaciones de Traccar.</p>}
      <button className="btn-primary w-full" onClick={() => setResumen(null)}>Nuevo recorrido</button>
    </div>
  );

  // ── Antes de salir ──
  if (!actual) return (
    <div className="max-w-lg mx-auto space-y-3">
      <div className="card p-4 space-y-2">
        <label className="label">Inspector</label>
        <select className="input" value={inspector} onChange={e => setInspector(e.target.value)}>
          <option value="">Elige…</option>
          {insp.map(i => <option key={i.id} value={i.nombre}>{i.nombre}</option>)}
          {inspector && !insp.some(i => i.nombre === inspector) && <option value={inspector}>{inspector}</option>}
        </select>
        {!insp.length && <p className="text-xs text-suave">Aún no hay inspectores: los agrega el administrador en Configuración.</p>}
        {ult.inspector && <p className="text-xs text-suave">Recordado en este teléfono</p>}
      </div>
      <div className="card p-4 space-y-2">
        <label className="label">Carrotanque</label>
        <select className="input" value={carroId} onChange={e => setCarroId(e.target.value)}>
          <option value="">Elige…</option>
          {carros.map(c => <option key={c.id} value={c.id}>{c.placa} · {fmt(c.capacidad_m3)} m³</option>)}
        </select>
        {carro && <EstadoTraccar ts={traccarTs} ahora={ahora} />}
      </div>
      <div className="card p-4 space-y-2">
        <label className="label">Condición climática</label>
        <div className="grid grid-cols-3 gap-2">
          {CLIMAS.map(c => <button key={c.v} onClick={() => setClima(c.v)} className={`rounded-xl border py-2.5 text-sm font-semibold ${clima === c.v ? 'bg-marca text-white border-marca' : 'border-linea bg-white'}`}>{c.e} {c.v}</button>)}
        </div>
      </div>
      {sinTerminar.map(r => <div key={r.id} className="rounded-xl bg-sol-claro border border-[#f2d675] text-sol-osc p-3 text-sm space-y-2">
        <div>Tienes un recorrido sin terminar: <b>{r.placa}</b> · desde {hora12(r.inicio)} ({fechaDMY(r.fecha)}).</div>
        <button className="btn-primary w-full" onClick={() => continuar(r)}>Continuar ese recorrido en este teléfono</button>
      </div>)}
      <p className="text-xs text-suave px-1">El recorrido empieza siempre con el tanque lleno. {errGPS && <b className="text-alerta">{errGPS}</b>}</p>
      <button disabled={ocupado} className="w-full rounded-2xl py-4 text-lg font-extrabold text-white bg-verde disabled:opacity-60" onClick={() => { void iniciar(); }}>▶ Iniciar recorrido</button>
      {hoy.length > 0 && <div className="card p-4">
        <h3 className="font-semibold text-sm text-suave mb-1">Hoy</h3>
        {hoy.map(r => <div key={r.id} className="flex justify-between py-1.5 border-b border-linea last:border-0 text-sm">
          <span>{horaHM(r.inicio)} – {horaHM(r.fin)} · {r.placa}{r.tramos ? ` · ${r.tramos.length} ${r.tramos.length === 1 ? 'vía' : 'vías'}` : ''}</span><b>{fmt(r.agua_total_m3)} m³</b></div>)}
      </div>}
    </div>
  );

  // ── Finalizar ──
  if (finalizando) return (
    <div className="max-w-lg mx-auto space-y-3">
      <div className="card p-4 space-y-3">
        <h2 className="font-bold text-lg">Finalizar recorrido</h2>
        <p className="text-sm text-suave">Fin a las {hora12(finalizando.fin)}{finalizando.lat !== null ? ` · ${textoCTM(aCTM12(finalizando.lat, finalizando.lon!))}` : ''}</p>
        {!actual.agua_agotada && <div>
          <label className="label">¿Cuánta agua se usó? (m³)</label>
          <input className="input" inputMode="decimal" value={aguaUsada} onChange={e => setAguaUsada(e.target.value)} placeholder={`Tanque de ${actual.capacidad_m3} m³`} />
          <button className="text-xs text-marca font-semibold mt-1" onClick={() => setAguaUsada(String(actual.capacidad_m3))}>Se usó todo el tanque ({actual.capacidad_m3} m³)</button>
        </div>}
        <div><label className="label">Observación (opcional)</label>
          <textarea className="textarea" rows={3} value={obs} onChange={e => setObs(e.target.value)} placeholder="Ej.: se humectó también el acceso al campamento…" /></div>
        <button disabled={ocupado} className="btn-primary w-full" onClick={() => { void finalizar(); }}>{ocupado ? 'Guardando…' : 'Guardar recorrido'}</button>
        <button className="btn-ghost w-full" onClick={() => setFinalizando(null)}>Volver al recorrido</button>
      </div>
    </div>
  );

  // ── Durante el recorrido ──
  const pausado = actual.estado === 'pausado', sinAguaYa = actual.estado === 'sin_agua';
  return (
    <div className="max-w-lg mx-auto space-y-3">
      <div className={`rounded-2xl p-4 text-white ${pausado ? 'bg-suave' : sinAguaYa ? 'bg-[#8a6100]' : 'bg-marca'}`}>
        <div className="text-xs opacity-80">{pausado ? 'En pausa' : sinAguaYa ? 'Sin agua · regresando' : 'Ahora va por'}</div>
        <div className="text-2xl font-extrabold flex items-center gap-2">
          {viaActual ? <><span className="w-3.5 h-3.5 rounded-full border-2 border-white" style={{ background: viaActual.color }} />{viaActual.nombre}</> : pos ? 'Fuera de las vías del plano' : 'Buscando GPS…'}
        </div>
        <div className="text-xs opacity-80">{actual.inspector} · {actual.placa} · desde {hora12(actual.inicio)}</div>
      </div>
      <MapaHum vias={vias} lineas={lineas} marcadores={marcadores} centrar={pos ? [pos.coords.latitude, pos.coords.longitude] : null} alto={240} />
      <div className="grid grid-cols-2 gap-2">
        <div className="card p-3"><div className="text-xs text-suave">Tiempo regando</div><div className="text-2xl font-extrabold">{duracion(regando)}</div></div>
        <div className="card p-3"><div className="text-xs text-suave">Recorrido</div><div className="text-2xl font-extrabold">{fmt(km, 1)} km</div></div>
      </div>
      <EstadoTraccar ts={traccarTs} ahora={ahora} />
      <div className={`rounded-xl px-3 py-2 text-xs ${errGPS ? 'bg-alerta-claro text-alerta' : 'bg-fondo text-suave'}`}>
        <b>GPS de este teléfono:</b> {errGPS || `${puntosTel} ${puntosTel === 1 ? 'punto grabado' : 'puntos grabados'} en este recorrido`}.
        {' '}{pantallaFija ? 'La pantalla se mantiene encendida.' : 'Deja esta pantalla abierta y encendida: si se apaga, el teléfono deja de grabar.'}
        {!traccarOk && ' Traccar no está enviando, así que el recorrido depende de esta pantalla.'}
      </div>
      {!sinAguaYa && <button className="w-full rounded-2xl py-4 text-lg font-extrabold bg-[#f59e0b] text-tinta" onClick={() => { void sinAgua(); }}>💧 Se acabó el agua</button>}
      <div className="grid grid-cols-2 gap-2">
        {!sinAguaYa && <button className="rounded-2xl py-3.5 font-bold text-white bg-suave" onClick={pausar}>{pausado ? '▶ Reanudar' : '⏸ Pausar'}</button>}
        <button className={`rounded-2xl py-3.5 font-bold text-white bg-alerta ${sinAguaYa ? 'col-span-2' : ''}`} onClick={() => { void pedirFin(); }}>■ Finalizar</button>
      </div>
      <p className="text-xs text-suave text-center">Sin señal se sigue grabando y se envía al volver la conexión. {pendientesHum(user.id) ? `(${pendientesHum(user.id)} por enviar)` : ''}</p>
    </div>
  );
}

function EstadoTraccar({ ts, ahora }: { ts: string | null | undefined; ahora: number }) {
  if (ts === undefined) return <p className="text-xs text-suave">Sin señal: no se puede comprobar Traccar ahora.</p>;
  if (ts === null) return <p className="text-xs font-semibold text-sol-osc">● Traccar aún no ha enviado ubicación de este carrotanque.</p>;
  const ok = ahora - Date.parse(ts) < 120000;
  return <p className={`text-xs font-semibold ${ok ? 'text-verde' : 'text-sol-osc'}`}>● Traccar {ok ? 'enviando ubicación' : 'sin enviar'} ({hace(ts, ahora)})</p>;
}

function ListaTramos({ tramos, total }: { tramos: Tramo[]; total?: number | null }) {
  if (!tramos.length) return <div className="card p-4 text-sm text-suave">Todavía no hay ubicaciones para calcular las vías.</div>;
  return (
    <div className="card p-4">
      <h3 className="font-semibold text-sm text-suave mb-1">Vías humectadas</h3>
      {tramos.map((t, i) => <div key={i} className="flex justify-between items-center gap-2 py-2 border-b border-linea last:border-0">
        <div className="text-sm min-w-0"><div className="font-semibold flex items-center gap-1.5"><span className="w-2.5 h-2.5 rounded-full shrink-0" style={{ background: t.color }} />{t.nombre}</div>
          <div className="text-xs text-suave">{horaHM(t.entrada)}–{horaHM(t.salida)} · {textoPasadas(t.pasadas).toLowerCase()} · {fmt(t.metros_humectados / 1000, 2)} km</div></div>
        <b className="text-sm whitespace-nowrap">{fmt(t.agua_m3)} m³</b></div>)}
      <div className="flex justify-between pt-2 font-bold text-sm"><span>Total</span><span>{fmt(total ?? tramos.reduce((s, t) => s + t.agua_m3, 0))} m³</span></div>
    </div>
  );
}

// ══ EN VIVO ════════════════════════════════════════════════════════════
type EstadoVivo = 'regando' | 'pausa' | 'transito' | 'detenido' | 'sin_senal';
const ESTADOS: Record<EstadoVivo, { t: string; c: string }> = {
  regando: { t: 'Regando', c: '#16a34a' }, pausa: { t: 'En pausa', c: '#64748b' }, transito: { t: 'En tránsito', c: '#2563eb' },
  detenido: { t: 'Detenido', c: '#d97706' }, sin_senal: { t: 'Sin señal', c: '#9ca3af' },
};

function EnVivo({ carros, vias, indice }: { carros: Carrotanque[]; vias: Via[]; indice: IndiceVias | null }) {
  const[lista, setLista] = useState<Carrotanque[]>(carros);
  const[abiertos, setAbiertos] = useState<Recorrido[]>([]);
  const[recientes, setRecientes] = useState<Record<string, Posicion[]>>({});
  const[sel, setSel] = useState<string | null>(null);
  const[ahora, setAhora] = useState(() => Date.now());
  const[sinRed, setSinRed] = useState(false);

  const refrescar = useCallback(async () => {
    const desde = new Date(Date.now() - 5 * 60000).toISOString();
    const [c, r, p] = await Promise.all([
      supabase.from('hum_carrotanques').select('*').eq('activo', true).order('placa'),
      supabase.from('hum_recorridos').select('*').neq('estado', 'finalizado').gte('inicio', new Date(Date.now() - 18 * 3600000).toISOString()),
      supabase.from('hum_posiciones').select('carrotanque_id,ts,lat,lon,velocidad').gte('ts', desde).order('ts').limit(3000),
    ]);
    setAhora(Date.now());
    if (c.error) { setSinRed(esErrorDeRed(c.error)); return; }
    setSinRed(false);
    setLista(c.data as Carrotanque[]); setAbiertos((r.data || []) as Recorrido[]);
    const m: Record<string, Posicion[]> = {};
    for (const x of p.data || []) (m[x.carrotanque_id as string] ||= []).push({ ts: x.ts, lat: x.lat, lon: x.lon, velocidad: x.velocidad });
    setRecientes(m);
  }, []);
  useEffect(() => {
    const t0 = setTimeout(() => { void refrescar(); }, 0);
    const t = setInterval(() => { if (document.visibilityState === 'visible') void refrescar(); }, 15000);
    return () => { clearTimeout(t0); clearInterval(t); };
  }, [refrescar]);

  const estadoDe = useCallback((c: Carrotanque): EstadoVivo => {
    if (!c.ult_ts || ahora - Date.parse(c.ult_ts) > 10 * 60000) return 'sin_senal';
    const r = abiertos.find(x => x.carrotanque_id === c.id);
    if (r?.estado === 'en_curso') return 'regando';
    const pts = recientes[c.id] || [];
    const mov = (c.ult_vel ?? 0) > 3 || (pts.length > 1 && distanciaRecorrida([pts[0], pts[pts.length - 1]]) > 40);
    if (mov) return 'transito';
    return r?.estado === 'pausado' ? 'pausa' : 'detenido';
  }, [abiertos, recientes, ahora]);

  const viaDe = (c: Carrotanque) => {
    if (!indice || c.ult_lat == null || c.ult_lon == null) return null;
    const p = aCTM12(c.ult_lat, c.ult_lon); const v = indice.cercana(p.e, p.n, 25); return v ? indice.vias[v.via] : null;
  };
  const conPos = lista.filter(c => c.ult_lat != null && c.ult_lon != null);
  const marcadores: Marcador[] = conPos.map(c => ({ id: c.id, lat: c.ult_lat!, lon: c.ult_lon!, color: ESTADOS[estadoDe(c)].c, texto: c.placa, grande: true, onClick: () => setSel(c.id) }));
  const cuenta = (e: EstadoVivo) => lista.filter(c => estadoDe(c) === e).length;
  const elegido = lista.find(c => c.id === sel) || null;

  return (
    <div className="space-y-3">
      <div className="flex flex-wrap gap-2 text-xs">
        {(Object.keys(ESTADOS) as EstadoVivo[]).map(e => <span key={e} className="inline-flex items-center gap-1.5 bg-white border border-linea rounded-full px-3 py-1 font-semibold">
          <span className="w-2.5 h-2.5 rounded-full" style={{ background: ESTADOS[e].c }} />{ESTADOS[e].t} · {cuenta(e)}</span>)}
        <span className="text-suave self-center">{sinRed ? 'Sin señal: mostrando la última información' : 'Se actualiza cada 15 s'}</span>
      </div>
      <div className="grid lg:grid-cols-[1fr_340px] gap-3">
        <MapaHum vias={vias} marcadores={marcadores} alto="min(68vh,620px)" encuadre={conPos.length ? 'marcadores' : 'vias'} />
        <div className="space-y-2">
          {!lista.length && <div className="card p-4 text-sm text-suave">No hay carrotanques registrados. Se agregan en Configuración.</div>}
          {lista.map(c => {
            const e = estadoDe(c); const v = viaDe(c); const r = abiertos.find(x => x.carrotanque_id === c.id);
            return <button key={c.id} onClick={() => setSel(c.id)} className={`card p-3 w-full text-left ${sel === c.id ? 'ring-2 ring-marca' : ''}`}>
              <div className="flex justify-between items-center"><b>{c.placa}</b><span className="text-xs font-bold px-2 py-0.5 rounded-full text-white" style={{ background: ESTADOS[e].c }}>{ESTADOS[e].t}</span></div>
              <div className="text-xs text-suave mt-0.5">{r ? r.inspector + ' · ' : ''}{v ? v.nombre : c.ult_lat != null ? 'Fuera de las vías del plano' : 'Sin ubicación'} · {hace(c.ult_ts, ahora)}</div>
              {r && <div className="text-xs mt-0.5">Regando {duracion(segundosRegando(r, ahora))}{r.estado === 'sin_agua' ? ' · ya sin agua' : ''}</div>}
            </button>;
          })}
        </div>
      </div>
      {elegido && <DetalleCarro carro={elegido} estado={estadoDe(elegido)} indice={indice} vias={vias} onCerrar={() => setSel(null)} />}
    </div>
  );
}

function DetalleCarro({ carro, estado, indice, vias, onCerrar }: { carro: Carrotanque; estado: EstadoVivo; indice: IndiceVias | null; vias: Via[]; onCerrar: () => void }) {
  const[recs, setRecs] = useState<Recorrido[]>([]);
  const[pos, setPos] = useState<Posicion[]>([]);
  const[cargando, setCargando] = useState(true);
  useEffect(() => {
    let vivo = true; const f = hoyISO(); const desde = new Date(`${f}T00:00:00`).toISOString();
    Promise.all([
      supabase.from('hum_recorridos').select('*').eq('carrotanque_id', carro.id).gte('inicio', desde).order('inicio'),
      posicionesDe(carro.id, desde, new Date(Date.now() + 60000).toISOString()).catch(() => [] as Posicion[]),
    ]).then(([r, p]) => { if (!vivo) return; setRecs((r.data || []) as Recorrido[]); setPos(p); setCargando(false); });
    return () => { vivo = false; };
  }, [carro.id]);
  const ventanas = recs.map(r => ({ a: Date.parse(r.inicio), b: Date.parse(r.agua_agotada || r.fin || new Date().toISOString()), pausas: r.pausas || [] }));
  const regandoEn = (t: number) => ventanas.some(w => t >= w.a && t <= w.b && !w.pausas.some(p => t >= Date.parse(p.desde) && t < (p.hasta ? Date.parse(p.hasta) : Infinity)));
  // Tiempo en tránsito: moviéndose fuera de los ratos de riego
  let transito = 0, kmTransito = 0;
  for (let i = 1; i < pos.length; i++) {
    const dt = (Date.parse(pos[i].ts) - Date.parse(pos[i - 1].ts)) / 1000; if (dt > 600) continue;
    const d = distanciaRecorrida([pos[i - 1], pos[i]]);
    if (!regandoEn(Date.parse(pos[i].ts)) && d / Math.max(dt, 1) > 0.8) { transito += dt; kmTransito += d / 1000; }
  }
  const regando = recs.reduce((s, r) => s + segundosRegando(r), 0);
  const tramos = recs.flatMap(r => tramosDe(r, pos.filter(p => p.ts >= r.inicio && p.ts <= (r.fin || r.agua_agotada || '9999')), indice));
  const kmHum = tramos.reduce((s, t) => s + (t.via_id ? t.metros_humectados : 0), 0) / 1000;
  const m3 = recs.reduce((s, r) => s + (r.agua_total_m3 ?? (r.agua_agotada ? +r.capacidad_m3 : 0)), 0);
  const fuera = tramos.filter(t => !t.via_id && t.nombre !== 'Sin recorrido GPS').reduce((s, t) => s + t.segundos, 0);
  // Track del día por partes: verde regando, azul en tránsito
  const lineas: Linea[] = [];
  for (const p of adelgazar(pos, 8)) {
    const rg = regandoEn(Date.parse(p.ts)); const color = rg ? '#22c55e' : '#3b82f6';
    const ultima: Linea | undefined = lineas[lineas.length - 1];
    if (!ultima || ultima.color !== color) {
      const previo: [number, number] | undefined = ultima ? ultima.puntos[ultima.puntos.length - 1] : undefined;
      lineas.push({ id: `${lineas.length}`, color, puntos: previo ? [previo] : [], discontinua: !rg, grosor: rg ? 5 : 3 });
    }
    lineas[lineas.length - 1].puntos.push([p.lat, p.lon]);
  }
  const marc: Marcador[] = carro.ult_lat != null ? [{ id: carro.id, lat: carro.ult_lat, lon: carro.ult_lon!, color: ESTADOS[estado].c, texto: carro.placa, grande: true }] : [];
  return (
    <Modal titulo={`${carro.placa} · hoy`} onCerrar={onCerrar}>
      <div className="space-y-3">
        <div className="flex flex-wrap gap-2 items-center text-sm">
          <span className="text-xs font-bold px-2 py-0.5 rounded-full text-white" style={{ background: ESTADOS[estado].c }}>{ESTADOS[estado].t}</span>
          <span className="text-suave">Última ubicación {hace(carro.ult_ts)}{carro.ult_vel != null ? ` · ${fmt(carro.ult_vel, 0)} km/h` : ''}{carro.ult_bateria != null ? ` · batería ${fmt(carro.ult_bateria, 0)} %` : ''}</span>
        </div>
        <MapaHum vias={vias} lineas={lineas} marcadores={marc} alto={260} encuadre={lineas.length ? 'lineas' : 'marcadores'} />
        <p className="text-xs text-suave"><span className="inline-block w-4 h-1 bg-[#22c55e] align-middle mr-1" />regando · <span className="inline-block w-4 h-1 bg-[#3b82f6] align-middle mx-1" />en tránsito</p>
        {cargando ? <p className="text-sm text-suave">Cargando…</p> : <>
          <div className="grid grid-cols-2 gap-2 text-sm">
            <div className="rounded-xl bg-verde-claro p-3"><div className="text-xs text-suave">Tiempo regando</div><b className="text-lg">{duracion(regando)}</b></div>
            <div className="rounded-xl bg-marca-claro p-3"><div className="text-xs text-suave">Tiempo en tránsito</div><b className="text-lg">{duracion(transito)}</b><div className="text-xs text-suave">{fmt(kmTransito, 1)} km</div></div>
            <div className="rounded-xl bg-fondo p-3"><div className="text-xs text-suave">Vías humectadas</div><b className="text-lg">{fmt(kmHum, 2)} km</b></div>
            <div className="rounded-xl bg-fondo p-3"><div className="text-xs text-suave">Agua aprox.</div><b className="text-lg">{fmt(m3)} m³</b><div className="text-xs text-suave">{recs.length} {recs.length === 1 ? 'recorrido' : 'recorridos'}</div></div>
          </div>
          {fuera > 60 && <div className="rounded-xl bg-sol-claro text-sol-osc text-sm px-3 py-2"><b>{duracion(fuera)}</b> con el recorrido iniciado pero fuera de las vías del plano. Revisar si regó fuera del proyecto o si olvidó pausar.</div>}
          {recs.map(r => <div key={r.id} className="border border-linea rounded-xl p-3 text-sm">
            <div className="flex justify-between"><b>{horaHM(r.inicio)} – {r.fin ? horaHM(r.fin) : 'en curso'}</b><span className="text-suave">{r.inspector}</span></div>
            <div className="text-xs text-suave">{[...new Set(tramosDe(r, pos.filter(p => p.ts >= r.inicio && p.ts <= (r.fin || r.agua_agotada || '9999')), indice).map(t => t.nombre))].join(' · ') || 'Sin vías aún'}</div>
          </div>)}
        </>}
      </div>
    </Modal>
  );
}

// ══ RECORRIDOS ═════════════════════════════════════════════════════════
function Recorridos({ user, carros, insp, vias, indice, showToast }: { user: Profile; carros: Carrotanque[]; insp: Inspector[]; vias: Via[]; indice: IndiceVias | null; showToast: Toast }) {
  const[desde, setDesde] = useState(sumarDias(hoyISO(), -6));
  const[hasta, setHasta] = useState(hoyISO());
  const[fInsp, setFInsp] = useState('');
  const[fCarro, setFCarro] = useState('');
  const[fVia, setFVia] = useState('');
  const[recs, setRecs] = useState<Recorrido[]>([]);
  const[posDe, setPosDe] = useState<Record<string, Posicion[]>>({});
  const[cargando, setCargando] = useState(false);
  const[sel, setSel] = useState<string | null>(null);
  const[exportando, setExportando] = useState('');
  const[responsable, setResponsable] = useState(() => { try { return localStorage.getItem('pds360:hum:responsable') || ''; } catch { return ''; } });

  const cargar = useCallback(async () => {
    setCargando(true);
    const out: Recorrido[] = [];
    for (let i = 0; ; i += 1000) {
      const { data, error } = await supabase.from('hum_recorridos').select('*').gte('fecha', desde).lte('fecha', hasta).order('inicio').range(i, i + 999);
      if (error) { showToast('err', esErrorDeRed(error) ? 'Sin señal: no se pueden cargar los recorridos' : error.message); setCargando(false); return; }
      out.push(...(data as Recorrido[])); if (!data || data.length < 1000) break;
    }
    setRecs(out); setCargando(false);
    // Los recorridos sin tramos fijos se calculan con sus ubicaciones (y se fijan si ya llegó todo)
    const faltan = out.filter(r => !r.tramos?.length && r.carrotanque_id);
    const m: Record<string, Posicion[]> = {};
    for (const r of faltan) m[r.id] = await posicionesRec(r);
    setPosDe(p => ({ ...p, ...m }));
    if (await fijarPendientes(faltan, indice, user.id, puedeConfigurar(user), m)) setRecs([...out]);
  }, [desde, hasta, indice, user, showToast]);
  useEffect(() => { const t = setTimeout(() => { void cargar(); }, 0); return () => clearTimeout(t); }, [cargar]);

  const conTramos = useMemo(() => recs.map(r => ({ ...r, tramos: tramosDe(r, posDe[r.id] || [], indice) })), [recs, posDe, indice]);
  const filtrados = conTramos.filter(r => (!fInsp || r.inspector === fInsp) && (!fCarro || r.carrotanque_id === fCarro) && (!fVia || r.tramos.some(t => t.nombre === fVia)));
  const nombresVia = [...new Set([...vias.map(v => v.nombre), ...conTramos.flatMap(r => r.tramos.map(t => t.nombre))])].sort();
  const tot = {
    m3: filtrados.reduce((s, r) => s + (r.agua_total_m3 ?? 0), 0),
    km: filtrados.reduce((s, r) => s + r.tramos.reduce((a, t) => a + (t.via_id ? t.metros_humectados : 0), 0), 0) / 1000,
    seg: filtrados.reduce((s, r) => s + segundosRegando(r), 0),
  };
  const porVia = (() => {
    const m = new Map<string, { color: string; m3: number; metros: number; veces: number }>();
    for (const r of filtrados) for (const t of r.tramos) {
      const x = m.get(t.nombre) || { color: t.color, m3: 0, metros: 0, veces: 0 };
      x.m3 += t.agua_m3; x.metros += t.metros_humectados; x.veces++; m.set(t.nombre, x);
    }
    return [...m.entries()].sort((a, b) => b[1].m3 - a[1].m3);
  })();
  const elegido = filtrados.find(r => r.id === sel) || null;
  const[posSel, setPosSel] = useState<Posicion[]>([]);
  useEffect(() => {
    if (!elegido?.carrotanque_id) return;
    let vivo = true;
    const p = posDe[elegido.id];
    if (p) { const t = setTimeout(() => setPosSel(p), 0); return () => clearTimeout(t); }
    posicionesRec(elegido).then(x => { if (vivo) setPosSel(x); }).catch(() => {});
    return () => { vivo = false; };
  }, [elegido?.id]); // eslint-disable-line react-hooks/exhaustive-deps
  const lineasSel: Linea[] = elegido && posSel.length > 1 ? [{ id: elegido.id, color: '#22c55e', puntos: adelgazar(posSel, 5).map(p => [p.lat, p.lon]) }] : [];
  const marcSel: Marcador[] = elegido ? elegido.tramos.filter(t => t.inicio).map((t, i) => ({ id: `${i}`, lat: t.inicio!.lat, lon: t.inicio!.lon, color: t.color, texto: t.nombre })) : [];

  /** Cerrar un recorrido que quedó abierto (el operador no lo finalizó). */
  async function cerrar(r: Recorrido) {
    const ultima = posSel.length ? posSel[posSel.length - 1].ts : null;
    const sugerida = horaHM(r.agua_agotada || ultima || new Date().toISOString());
    const h = window.prompt(`¿A qué hora terminó el recorrido de ${r.placa} del ${fechaDMY(r.fecha)}? (HH:MM, 24 horas)`, sugerida);
    if (!h) return;
    const m = /^(\d{1,2})[:.](\d{2})$/.exec(h.trim());
    const [y, mo, d] = r.fecha.split('-').map(Number);
    const fin = m ? new Date(y, mo - 1, d, +m[1], +m[2]) : null;
    if (!fin || +m![1] > 23 || +m![2] > 59 || fin.getTime() <= Date.parse(r.inicio) || fin.getTime() > Date.now() + 60000) { showToast('err', 'Hora no válida: debe ser después del inicio y no en el futuro'); return; }
    let agua = +r.capacidad_m3;
    if (!r.agua_agotada) {
      const a = window.prompt(`¿Cuánta agua se usó? (m³, tanque de ${r.capacidad_m3})`, String(r.capacidad_m3));
      if (a === null) return;
      agua = Number(a.replace(',', '.'));
      if (!Number.isFinite(agua) || agua < 0 || agua > +r.capacidad_m3 * 1.05) { showToast('err', 'Cantidad de agua no válida'); return; }
    }
    const finIso = fin.toISOString();
    const pausas = (r.pausas || []).map(x => x.hasta ? x : { ...x, hasta: finIso });
    const obs = [r.observacion, 'Cerrado desde Recorridos'].filter(Boolean).join(' · ');
    const { error } = await supabase.from('hum_recorridos').update({ estado: 'finalizado', fin: finIso, pausas, agua_total_m3: agua, observacion: obs, tramos: null }).eq('id', r.id);
    if (error) { showToast('err', esErrorDeRed(error) ? 'Sin señal: inténtalo de nuevo con conexión' : error.message); return; }
    showToast('ok', 'Recorrido cerrado'); void cargar();
  }

  async function tracks() {
    const out: { rec: Recorrido; puntos: Posicion[] }[] = [];
    for (const r of filtrados) {
      let p = posDe[r.id];
      if (!p) p = await posicionesRec(r);
      out.push({ rec: r, puntos: adelgazar(p || [], 5) });
    }
    return out;
  }
  async function exportar(tipo: 'excel' | 'csv' | 'geojson' | 'kml') {
    if (!filtrados.length) { showToast('info', 'No hay recorridos con esos filtros'); return; }
    setExportando(tipo);
    try {
      const nombre = `Humectacion_${desde}_a_${hasta}`;
      if (tipo === 'excel') {
        try { localStorage.setItem('pds360:hum:responsable', responsable); } catch {}
        const cerrados = filtrados.filter(r => r.estado === 'finalizado');
        if (!cerrados.length) { showToast('info', 'Solo hay recorridos en curso: el formato se llena con los finalizados'); setExportando(''); return; }
        const filas = filasRegistro(cerrados).filter(f => !fVia || f.via === fVia);
        await descargarExcel(await excelHumectacion(filas, PROYECTO_NOMBRE, responsable, textoMes(desde, hasta)), `${CODIGO_FORMATO}_${nombre}.xlsx`);
      } else {
        const t = await tracks();
        if (tipo === 'csv') await descargarBlob(new Blob([csvPuntos(t)], { type: 'text/csv;charset=utf-8' }), `${nombre}_puntos.csv`);
        if (tipo === 'geojson') await descargarBlob(new Blob([geojson(t)], { type: 'application/geo+json' }), `${nombre}.geojson`);
        if (tipo === 'kml') await descargarBlob(new Blob([kml(t)], { type: 'application/vnd.google-earth.kml+xml' }), `${nombre}.kml`);
      }
    } catch (e) { showToast('err', `No se pudo exportar: ${(e as Error).message}`); }
    setExportando('');
  }

  return (
    <div className="space-y-3">
      <div className="card p-3 grid grid-cols-2 md:grid-cols-5 gap-2">
        <div><label className="label">Desde</label><input type="date" className="input" value={desde} onChange={e => setDesde(e.target.value)} /></div>
        <div><label className="label">Hasta</label><input type="date" className="input" value={hasta} onChange={e => setHasta(e.target.value)} /></div>
        <div><label className="label">Vía</label><select className="input" value={fVia} onChange={e => setFVia(e.target.value)}><option value="">Todas</option>{nombresVia.map(v => <option key={v}>{v}</option>)}</select></div>
        <div><label className="label">Inspector</label><select className="input" value={fInsp} onChange={e => setFInsp(e.target.value)}><option value="">Todos</option>{[...new Set([...insp.map(i => i.nombre), ...recs.map(r => r.inspector)])].sort().map(v => <option key={v}>{v}</option>)}</select></div>
        <div><label className="label">Carrotanque</label><select className="input" value={fCarro} onChange={e => setFCarro(e.target.value)}><option value="">Todos</option>{carros.map(c => <option key={c.id} value={c.id}>{c.placa}</option>)}</select></div>
      </div>
      <div className="grid grid-cols-2 md:grid-cols-4 gap-2">
        <Kpi t="Recorridos" v={String(filtrados.length)} />
        <Kpi t="Agua aprox." v={`${fmt(tot.m3)} m³`} />
        <Kpi t="Vías humectadas" v={`${fmt(tot.km, 2)} km`} />
        <Kpi t="Tiempo regando" v={duracion(tot.seg)} />
      </div>
      <div className="card p-3 space-y-2">
        <div className="flex flex-wrap gap-2 items-end">
          <div className="flex-1 min-w-[200px]"><label className="label">Responsable (sale en el formato)</label><input className="input" value={responsable} onChange={e => setResponsable(e.target.value)} placeholder="Nombre del responsable ambiental" /></div>
          <button className="btn-primary" disabled={!!exportando} onClick={() => { void exportar('excel'); }}>{exportando === 'excel' ? 'Generando…' : `Excel ${CODIGO_FORMATO}`}</button>
          <button className="btn-secondary" disabled={!!exportando} onClick={() => { void exportar('csv'); }}>CSV puntos</button>
          <button className="btn-secondary" disabled={!!exportando} onClick={() => { void exportar('geojson'); }}>GeoJSON</button>
          <button className="btn-secondary" disabled={!!exportando} onClick={() => { void exportar('kml'); }}>KML</button>
        </div>
        <p className="text-xs text-suave">El Excel trae la hoja del formato y una hoja «Datos SIG» con Norte y Este en números (CTM12, EPSG:9377 · en ArcGIS X = Este, Y = Norte). GeoJSON y KML van en latitud/longitud (WGS84) y ArcGIS los abre directo.</p>
      </div>
      <div className="grid lg:grid-cols-[1fr_1fr] gap-3">
        <div className="space-y-2">
          {cargando && <p className="text-sm text-suave">Cargando…</p>}
          {!cargando && !filtrados.length && <div className="card p-4 text-sm text-suave">No hay recorridos en esas fechas.</div>}
          {[...filtrados].reverse().map(r => <button key={r.id} onClick={() => setSel(r.id)} className={`card p-3 w-full text-left ${sel === r.id ? 'ring-2 ring-marca' : ''}`}>
            <div className="flex justify-between gap-2"><b>{fechaDMY(r.fecha)} · {horaHM(r.inicio)}–{r.fin ? horaHM(r.fin) : '…'}</b>
              {r.estado !== 'finalizado' ? <Badge tono="sol">En curso</Badge> : <b>{fmt(r.agua_total_m3)} m³</b>}</div>
            <div className="text-xs text-suave">{r.inspector} · {r.placa} · {r.clima || 'sin clima'}</div>
            <div className="flex flex-wrap gap-1 mt-1">{r.tramos.map((t, i) => <span key={i} className="text-[11px] rounded-full px-2 py-0.5 border border-linea inline-flex items-center gap-1"><span className="w-2 h-2 rounded-full" style={{ background: t.color }} />{t.nombre}</span>)}</div>
          </button>)}
        </div>
        <div className="space-y-2 lg:sticky lg:top-3 self-start">
          <MapaHum vias={vias} lineas={lineasSel} marcadores={marcSel} alto={360} encuadre={lineasSel.length ? 'lineas' : 'vias'} />
          {elegido ? <>
            <div className="card p-3 text-sm space-y-1">
              <div className="flex justify-between"><b>{fechaDMY(elegido.fecha)} · {elegido.placa}</b><span>{elegido.inspector}</span></div>
              <div className="text-xs text-suave">Inicio {hora12(elegido.inicio)}{elegido.inicio_lat != null ? ` · ${textoCTM(aCTM12(elegido.inicio_lat, elegido.inicio_lon!))}` : ''}</div>
              {elegido.agua_agotada && <div className="text-xs text-suave">Se acabó el agua {hora12(elegido.agua_agotada)}{elegido.agua_lat != null ? ` · ${textoCTM(aCTM12(elegido.agua_lat, elegido.agua_lon!))}` : ''}</div>}
              {elegido.fin && <div className="text-xs text-suave">Fin {hora12(elegido.fin)}{elegido.fin_lat != null ? ` · ${textoCTM(aCTM12(elegido.fin_lat, elegido.fin_lon!))}` : ''}</div>}
              {elegido.observacion && <div className="text-xs">Observación: {elegido.observacion}</div>}
              {elegido.estado !== 'finalizado' && (elegido.usuario_id === user.id || puedeConfigurar(user)) &&
                <button className="btn-secondary w-full mt-2" onClick={() => { void cerrar(elegido); }}>Cerrar este recorrido (quedó abierto)</button>}
            </div>
            <ListaTramos tramos={elegido.tramos} total={elegido.agua_total_m3} />
          </> : porVia.length > 0 && <div className="card p-3">
            <h3 className="font-semibold text-sm text-suave mb-1">Por vía en el periodo</h3>
            {porVia.map(([n, x]) => <div key={n} className="flex justify-between text-sm py-1 border-b border-linea last:border-0">
              <span className="flex items-center gap-1.5"><span className="w-2.5 h-2.5 rounded-full" style={{ background: x.color }} />{n} <span className="text-xs text-suave">· {x.veces} {x.veces === 1 ? 'vez' : 'veces'}</span></span>
              <span className="text-right"><b>{fmt(x.m3)} m³</b> <span className="text-xs text-suave">· {fmt(x.metros / 1000, 2)} km</span></span></div>)}
          </div>}
        </div>
      </div>
    </div>
  );
}
function Kpi({ t, v }: { t: string; v: string }) { return <div className="card p-3"><div className="text-xs text-suave">{t}</div><div className="text-xl font-extrabold">{v}</div></div>; }

// ══ CONFIGURACIÓN ══════════════════════════════════════════════════════
const nuevoCodigo = () => 'PDS-' + Array.from({ length: 6 }, () => 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'[Math.floor(Math.random() * 32)]).join('');

function Configuracion({ insp, carros, vias, onCambio, showToast }: { insp: Inspector[]; carros: Carrotanque[]; vias: Via[]; onCambio: () => Promise<void>; showToast: Toast }) {
  const[nombre, setNombre] = useState('');
  const[placa, setPlaca] = useState(''); const[cap, setCap] = useState('');
  const[ayuda, setAyuda] = useState<Carrotanque | null>(null);
  const[resaltar, setResaltar] = useState<string | null>(null);
  const[nuevas, setNuevas] = useState<Omit<Via, 'id'>[] | null>(null);
  const[ocupado, setOcupado] = useState(false);
  const archivo = useRef<HTMLInputElement>(null);
  const[intentos, setIntentos] = useState<{ codigo: string; primero: string; ultimo: string; veces: number; conocido: boolean; recibidos: number; guardados: number; muestra: string | null }[]>([]);
  const[asignar, setAsignar] = useState<Record<string, string>>({});
  const verIntentos = useCallback(async () => {
    const { data, error } = await supabase.from('hum_intentos').select('*').order('ultimo', { ascending: false }).limit(30);
    if (!error) setIntentos(data || []);
  }, []);
  useEffect(() => {
    const t0 = setTimeout(() => { void verIntentos(); }, 0);
    const t = setInterval(() => { if (document.visibilityState === 'visible') void verIntentos(); }, 15000);
    return () => { clearTimeout(t0); clearInterval(t); };
  }, [verIntentos]);
  async function asignarTelefono(codigo: string) {
    const c = carros.find(x => x.id === asignar[codigo]);
    if (!c) { showToast('err', 'Elige el carrotanque'); return; }
    if (!window.confirm(`¿Asignar el teléfono «${codigo}» a ${c.placa}? El código anterior (${c.codigo}) deja de funcionar.`)) return;
    if (await op(supabase.from('hum_carrotanques').update({ codigo }).eq('id', c.id), `Teléfono asignado a ${c.placa}`)) void verIntentos();
  }
  const url = typeof window !== 'undefined' ? `${window.location.origin}/api/traccar` : '/api/traccar';

  async function op(p: PromiseLike<{ error: { message: string } | null }>, ok: string) {
    setOcupado(true); const { error } = await p; setOcupado(false);
    if (error) { showToast('err', error.message.includes('duplicate') ? 'Ya existe' : error.message); return false; }
    showToast('ok', ok); await onCambio(); return true;
  }
  async function cargarDXF(f: File) {
    try { const v = viasDesdeDXF(await f.text()); if (!v.length) { showToast('err', 'El archivo no tiene capas de vías (VIA_…)'); return; } setNuevas(v); }
    catch (e) { showToast('err', `No se pudo leer el plano: ${(e as Error).message}`); }
  }
  async function reemplazarVias() {
    if (!nuevas) return;
    setOcupado(true);
    const d = await supabase.from('hum_vias').update({ activo: false }).eq('activo', true);
    if (d.error) { setOcupado(false); showToast('err', d.error.message); return; }
    const { error } = await supabase.from('hum_vias').insert(nuevas.map(v => ({ ...v, activo: true })));
    setOcupado(false);
    if (error) { await supabase.from('hum_vias').update({ activo: true }).in('id', vias.map(v => v.id)); showToast('err', error.message); return; }
    setNuevas(null); showToast('ok', `Plano actualizado: ${nuevas.length} vías. Los recorridos anteriores no cambian.`); await onCambio();
  }

  return (
    <div className="grid lg:grid-cols-2 gap-4">
      <section className="card p-4 space-y-3">
        <h2 className="font-bold">Inspectores</h2>
        <div className="flex gap-2"><input className="input flex-1" value={nombre} onChange={e => setNombre(e.target.value)} placeholder="Nombre y apellido" />
          <button className="btn-primary" disabled={ocupado || !nombre.trim()} onClick={async () => { if (await op(supabase.from('hum_inspectores').insert({ nombre: nombre.trim(), orden: insp.length }), 'Inspector agregado')) setNombre(''); }}>Agregar</button></div>
        {insp.map(i => <div key={i.id} className="flex justify-between items-center py-1.5 border-b border-linea last:border-0 text-sm">
          <span className={i.activo === false ? 'text-tenue line-through' : ''}>{i.nombre}</span>
          <button className="text-xs font-semibold text-marca" onClick={() => { void op(supabase.from('hum_inspectores').update({ activo: i.activo === false }).eq('id', i.id), i.activo === false ? 'Activado' : 'Desactivado'); }}>{i.activo === false ? 'Activar' : 'Desactivar'}</button></div>)}
      </section>

      <section className="card p-4 space-y-3">
        <h2 className="font-bold">Carrotanques</h2>
        <div className="flex gap-2 flex-wrap">
          <input className="input flex-1 min-w-[110px]" value={placa} onChange={e => setPlaca(e.target.value.toUpperCase())} placeholder="Placa" />
          <input className="input w-28" inputMode="decimal" value={cap} onChange={e => setCap(e.target.value)} placeholder="m³" />
          <button className="btn-primary" disabled={ocupado || !placa.trim() || !(+cap.replace(',', '.') > 0)} onClick={async () => {
            if (await op(supabase.from('hum_carrotanques').insert({ placa: placa.trim(), capacidad_m3: +cap.replace(',', '.'), codigo: nuevoCodigo() }), 'Carrotanque agregado')) { setPlaca(''); setCap(''); }
          }}>Agregar</button>
        </div>
        {carros.map(c => <div key={c.id} className="py-2 border-b border-linea last:border-0 text-sm">
          <div className="flex justify-between items-center gap-2">
            <span className={c.activo === false ? 'text-tenue line-through' : ''}><b>{c.placa}</b> · {fmt(c.capacidad_m3)} m³ · código <code className="bg-fondo px-1 rounded">{c.codigo}</code></span>
            <span className="flex gap-3 shrink-0">
              <button className="text-xs font-semibold text-marca" onClick={() => setAyuda(c)}>Configurar Traccar</button>
              <button className="text-xs font-semibold text-suave" onClick={() => { const v = window.prompt(`Capacidad de ${c.placa} en m³`, String(c.capacidad_m3)); const n = v ? +v.replace(',', '.') : 0; if (n > 0) void op(supabase.from('hum_carrotanques').update({ capacidad_m3: n }).eq('id', c.id), 'Capacidad actualizada'); }}>Capacidad</button>
              <button className="text-xs font-semibold text-suave" onClick={() => { void op(supabase.from('hum_carrotanques').update({ activo: c.activo === false }).eq('id', c.id), c.activo === false ? 'Activado' : 'Desactivado'); }}>{c.activo === false ? 'Activar' : 'Desactivar'}</button>
            </span>
          </div>
          <div className="text-xs text-suave">Última ubicación: {hace(c.ult_ts)}{c.ult_fuente ? ` (${c.ult_fuente === 'traccar' ? 'Traccar' : 'app'})` : ''}</div>
        </div>)}
      </section>

      <section className="card p-4 space-y-3 lg:col-span-2">
        <div className="flex justify-between items-center flex-wrap gap-2">
          <h2 className="font-bold">Teléfonos con Traccar detectados</h2>
          <button className="text-xs font-semibold text-marca" onClick={() => { void verIntentos(); }}>Actualizar</button>
        </div>
        <p className="text-xs text-suave">Cada teléfono que envía a PDS 360 aparece aquí con el identificador que tiene puesto en Traccar. Si sale «sin asignar», elige su carrotanque y toca Asignar: no hace falta escribir el código en el teléfono.</p>
        {!intentos.length && <p className="text-sm text-suave">Todavía no ha llegado nada de ningún teléfono. Revisa en Traccar la URL del servidor (<b className="break-all">{url}</b>), que el servicio esté encendido y que tenga permiso de ubicación «Siempre».</p>}
        {intentos.map(i => { const c = carros.find(x => x.codigo.trim().toUpperCase() === i.codigo); return (
          <div key={i.codigo} className="py-2 border-b border-linea last:border-0 text-sm space-y-1">
            <div className="flex justify-between gap-2 flex-wrap">
              <span><code className="bg-fondo px-1 rounded">{i.codigo}</code> · {c ? <b>{c.placa}</b> : <b className="text-alerta">sin asignar</b>}</span>
              <span className="text-xs text-suave">último envío {hace(i.ultimo)} · {i.veces} {i.veces === 1 ? 'envío' : 'envíos'}</span>
            </div>
            {c && i.guardados === 0 && <p className="text-xs text-sol-osc">Llegan envíos pero sin ubicaciones válidas ({i.recibidos} recibidas). Revisa que el GPS del teléfono esté encendido y con la hora automática.</p>}
            {c && i.guardados > 0 && <p className="text-xs text-verde">Funcionando: {i.guardados} ubicaciones guardadas.</p>}
            {!c && <div className="flex gap-2 flex-wrap">
              <select className="input !py-1.5 text-sm flex-1 min-w-[140px]" value={asignar[i.codigo] || ''} onChange={e => setAsignar(a => ({ ...a, [i.codigo]: e.target.value }))}>
                <option value="">¿Qué carrotanque es?</option>
                {carros.filter(x => x.activo !== false).map(x => <option key={x.id} value={x.id}>{x.placa}</option>)}
              </select>
              <button className="btn-primary !min-h-[34px] text-xs" disabled={ocupado} onClick={() => { void asignarTelefono(i.codigo); }}>Asignar</button>
            </div>}
            {i.muestra && <details className="text-[11px] text-suave"><summary className="cursor-pointer">Ver lo que envía</summary><code className="break-all">{i.muestra}</code></details>}
          </div>); })}
      </section>

      <section className="card p-4 space-y-3 lg:col-span-2">
        <div className="flex justify-between items-center flex-wrap gap-2">
          <h2 className="font-bold">Plano de vías <span className="text-sm font-normal text-suave">· {vias.length} vías</span></h2>
          <div className="flex gap-2">
            <input ref={archivo} type="file" accept=".dxf" className="hidden" onChange={e => { const f = e.target.files?.[0]; if (f) void cargarDXF(f); e.target.value = ''; }} />
            <button className="btn-secondary" onClick={() => archivo.current?.click()}><Icono nombre="nube" className="w-4 h-4" /> Cargar plano nuevo (DXF)</button>
          </div>
        </div>
        <p className="text-xs text-suave">El plano se lee de las capas VIA_NACIONAL, VIA_AZUL, VIA_AMARILLA y VIA_ROJA (coordenadas CTM12). Cambiar nombres o el plano no altera los recorridos ya guardados.</p>
        <div className="grid md:grid-cols-[1fr_340px] gap-3">
          <MapaHum vias={vias} resaltarVia={resaltar} alto={420} />
          <div className="max-h-[420px] overflow-y-auto pr-1">
            {vias.map(v => <FilaVia key={v.id} via={v} onFoco={() => setResaltar(v.id)} onGuardar={async (cambios) => { await op(supabase.from('hum_vias').update(cambios).eq('id', v.id), 'Vía actualizada'); }} />)}
          </div>
        </div>
      </section>

      {ayuda && <Modal titulo={`Traccar en ${ayuda.placa}`} onCerrar={() => setAyuda(null)}>
        <ol className="text-sm space-y-2 list-decimal pl-5">
          <li>En el teléfono que va en el carrotanque instala <b>Traccar Client</b> (gratis, App Store o Google Play).</li>
          <li>Abre la app y en ajustes escribe:
            <div className="mt-1 rounded-xl bg-fondo p-3 space-y-1 text-[13px]">
              <div>Identificador del dispositivo: <b className="select-all">{ayuda.codigo}</b></div>
              <div>URL del servidor: <b className="select-all break-all">{url}</b></div>
              <div>Precisión de ubicación: <b>Alta</b></div>
              <div>Frecuencia: <b>10</b> segundos · Distancia: <b>10</b> metros</div>
              <div>Almacenamiento sin conexión (buffer): <b>activado</b></div>
            </div></li>
          <li>Da permiso de ubicación <b>«Siempre»</b> (en iPhone: Ajustes › Traccar Client › Ubicación › Siempre) y quita el ahorro de batería para Traccar.</li>
          <li>Activa el servicio. En unos segundos el carrotanque aparece en <b>En vivo</b>.</li>
        </ol>
        <p className="text-xs text-suave mt-3">El código identifica al carrotanque: si el teléfono pasa a otro carrotanque, cambia el identificador.</p>
      </Modal>}

      {nuevas && <Modal titulo="Plano nuevo" onCerrar={() => setNuevas(null)}>
        <p className="text-sm">Se encontraron <b>{nuevas.length} vías</b>:</p>
        <ul className="text-sm my-2 max-h-60 overflow-y-auto">{nuevas.map((v, i) => <li key={i} className="flex items-center gap-2 py-0.5"><span className="w-2.5 h-2.5 rounded-full" style={{ background: v.color }} />{v.nombre} <span className="text-xs text-suave">· {fmt(v.longitud_m / 1000, 2)} km</span></li>)}</ul>
        <p className="text-xs text-suave mb-3">Reemplaza el plano actual. Los nombres que les hayas puesto a las vías actuales no pasan al plano nuevo.</p>
        <button className="btn-primary w-full" disabled={ocupado} onClick={() => { void reemplazarVias(); }}>{ocupado ? 'Guardando…' : 'Usar este plano'}</button>
      </Modal>}
    </div>
  );
}

function FilaVia({ via, onFoco, onGuardar }: { via: Via; onFoco: () => void; onGuardar: (c: Partial<Via>) => Promise<void> }) {
  const[n, setN] = useState(via.nombre); const[c, setC] = useState(via.color);
  const cambio = n.trim() !== via.nombre || c !== via.color;
  return (
    <div className="flex items-center gap-2 py-1.5 border-b border-linea last:border-0" onMouseEnter={onFoco} onFocus={onFoco}>
      <input type="color" value={c} onChange={e => setC(e.target.value)} className="w-8 h-8 rounded border border-linea shrink-0" aria-label="Color" />
      <div className="flex-1 min-w-0"><input className="input !py-1.5 text-sm" value={n} onChange={e => setN(e.target.value)} /><div className="text-[11px] text-suave">{fmt(via.longitud_m / 1000, 2)} km</div></div>
      {cambio && <button className="btn-primary !min-h-[34px] text-xs" disabled={!n.trim()} onClick={() => { void onGuardar({ nombre: n.trim(), color: c }); }}>Guardar</button>}
    </div>
  );
}

