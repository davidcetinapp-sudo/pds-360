// Humectación sin señal: el recorrido en curso, los cambios por enviar, las ubicaciones tomadas por la
// propia app y una copia de los catálogos viven en el teléfono. Todo se envía al volver la conexión.
// El recorrido lo crea el teléfono con su propio id, así que reenviarlo nunca lo duplica (se sobrescribe).
import { supabase } from '@/lib/supabase';
import type { Pausa, Tramo, Via } from './vias';

export interface Inspector { id: string; nombre: string; activo?: boolean; orden?: number }
export interface Carrotanque {
  id: string; placa: string; capacidad_m3: number; codigo: string; activo?: boolean;
  ult_ts?: string | null; ult_lat?: number | null; ult_lon?: number | null; ult_vel?: number | null; ult_bateria?: number | null; ult_fuente?: string | null;
}
export type Clima = 'Soleado' | 'Nublado' | 'Lluvia';
export type EstadoRec = 'en_curso' | 'pausado' | 'sin_agua' | 'finalizado';
export interface Recorrido {
  id: string; fecha: string; inspector: string; carrotanque_id: string | null; placa: string; capacidad_m3: number;
  clima: Clima | null; estado: EstadoRec; inicio: string; agua_agotada: string | null; fin: string | null; pausas: Pausa[];
  inicio_lat: number | null; inicio_lon: number | null; agua_lat: number | null; agua_lon: number | null; fin_lat: number | null; fin_lon: number | null;
  agua_total_m3: number | null; observacion: string | null; tramos: Tramo[] | null;
  /** Trazo resumido [segundos_unix, lat, lon] (queda cuando las ubicaciones sueltas ya se borraron). */
  trazo?: [number, number, number][] | null; tramos_fijados?: string | null;
  usuario_id?: string | null; created_at?: string; updated_at?: string;
}
export interface PuntoApp { ts: string; lat: number; lon: number; vel?: number; rumbo?: number; prec?: number; carro: string }

const K = {
  actual: 'pds360:hum:actual', cola: 'pds360:hum:cola', puntos: 'pds360:hum:puntos',
  insp: 'pds360:hum:inspectores', carros: 'pds360:hum:carrotanques', vias: 'pds360:hum:vias',
  ultimo: 'pds360:hum:ultimo', hoy: 'pds360:hum:hoy',
};
function leer<T>(k: string, def: T): T { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) as T : def; } catch { return def; } }
function escribir(k: string, v: unknown) {
  try { localStorage.setItem(k, JSON.stringify(v)); }
  catch { throw new Error('El teléfono no tiene espacio para guardar el recorrido. Libera espacio e intenta de nuevo.'); }
}

/** El recorrido abierto en este teléfono (uno a la vez). */
export const leerActual = () => leer<Recorrido | null>(K.actual, null);
export function guardarActual(r: Recorrido | null) { if (r) escribir(K.actual, r); else try { localStorage.removeItem(K.actual); } catch {} }

/** Último inspector y carrotanque usados en este teléfono. */
export const leerUltimo = () => leer<{ inspector?: string; carro?: string; clima?: Clima }>(K.ultimo, {});
export function guardarUltimo(u: { inspector?: string; carro?: string; clima?: Clima }) { try { escribir(K.ultimo, { ...leerUltimo(), ...u }); } catch {} }

/** Recorridos de hoy hechos en este teléfono (para verlos sin señal). */
export function leerHoy(fecha: string) { return leer<Recorrido[]>(K.hoy, []).filter(r => r.fecha === fecha); }
function recordarHoy(r: Recorrido) { try { escribir(K.hoy, [r, ...leer<Recorrido[]>(K.hoy, []).filter(x => x.id !== r.id && x.fecha >= r.fecha)].slice(0, 40)); } catch {} }

// ── Cola de recorridos por enviar ────────────────────────────────────────
export const leerCola = () => leer<Recorrido[]>(K.cola, []);
export function encolar(r: Recorrido) { escribir(K.cola, [...leerCola().filter(x => x.id !== r.id), r]); recordarHoy(r); }
export const leerPuntos = () => leer<PuntoApp[]>(K.puntos, []);
let ultimoPuntoTs = 0;
/** Guarda una ubicación de la app (una cada 4 s basta). Devuelve si la guardó. */
export function agregarPunto(p: PuntoApp): boolean {
  const l = leerPuntos(); const ult = l[l.length - 1]; const t = Date.parse(p.ts);
  if ((ult && t - Date.parse(ult.ts) < 4000) || t - ultimoPuntoTs < 4000) return false;
  ultimoPuntoTs = t;
  l.push(p); try { escribir(K.puntos, l.slice(-5000)); } catch {}
  return true;
}
export function pendientesHum(uid?: string | null) {
  return leerCola().filter(r => !uid || !r.usuario_id || r.usuario_id === uid).length + (leerPuntos().length ? 1 : 0);
}

export function esErrorDeRed(e: unknown) {
  const m = String((e as { message?: string })?.message || e || '');
  return /Failed to fetch|NetworkError|Load failed|network|ERR_INTERNET_DISCONNECTED|fetch failed/i.test(m) || (typeof navigator !== 'undefined' && !navigator.onLine);
}

export function fila(r: Recorrido) {
  const { created_at, updated_at, tramos_fijados, ...resto } = r; void created_at; void updated_at; void tramos_fijados;
  return resto;
}

type Res = { enviados: number; pendientes: number; error?: string };
let enviando: Promise<Res> | null = null;
let otraVez: Promise<Res> | null = null;
/** Si ya hay un envío en curso, se programa otro al terminar (para no dejar atrás el último cambio). */
export function enviarColaHum(): Promise<Res> {
  if (enviando) { otraVez ||= enviando.then(() => { otraVez = null; return enviarColaHum(); }); return otraVez; }
  enviando = (async () => {
    const { data: { session } } = await supabase.auth.getSession();
    const uid = session?.user?.id;
    if (!uid) return { enviados: 0, pendientes: pendientesHum() };
    let enviados = 0; let error: string | undefined;
    // 1) ubicaciones tomadas por la app, por carrotanque, de a 300
    const pts = leerPuntos();
    if (pts.length) {
      const porCarro = new Map<string, PuntoApp[]>();
      for (const p of pts) { if (!porCarro.has(p.carro)) porCarro.set(p.carro, []); porCarro.get(p.carro)!.push(p); }
      const enviadosTs = new Set<string>(); let sinRed = false;
      for (const [carro, l] of porCarro) {
        for (let i = 0; i < l.length; i += 300) {
          const lote = l.slice(i, i + 300);
          const { error: e } = await supabase.rpc('hum_recibir_app', { p_carrotanque: carro, p_puntos: lote.map(({ carro: _c, ...x }) => { void _c; return x; }) });
          if (e) {
            if (esErrorDeRed(e)) { sinRed = true; break; }
            // carrotanque borrado o sin permiso: esos puntos nunca entrarán; se descartan para no trancar el resto
            if (e.code === '23503' || /permiso/i.test(e.message)) l.forEach(p => enviadosTs.add(p.carro + p.ts));
            else error = e.message;
            break;
          }
          lote.forEach(p => enviadosTs.add(p.carro + p.ts));
        }
        if (sinRed) break;
      }
      try { escribir(K.puntos, leerPuntos().filter(p => !enviadosTs.has(p.carro + p.ts))); } catch {}
      if (sinRed) return { enviados: 0, pendientes: pendientesHum(uid) };
    }
    // 2) recorridos (el estado más reciente de cada uno). Un error en las ubicaciones no los detiene.
    for (const r of leerCola()) {
      if (r.usuario_id && r.usuario_id !== uid) continue;
      const { error: e } = await supabase.from('hum_recorridos').upsert(fila(r), { onConflict: 'id' });
      if (!e) { escribir(K.cola, leerCola().filter(x => !(x.id === r.id && x.updated_at === r.updated_at))); enviados++; continue; }
      if (esErrorDeRed(e)) break;
      error = e.message;   // se sigue con los demás: uno con problema no tranca la cola
    }
    return { enviados, pendientes: pendientesHum(uid), error };
  })().catch(e => ({ enviados: 0, pendientes: pendientesHum(), error: esErrorDeRed(e) ? undefined : String((e as Error)?.message || e) }))
    .finally(() => { enviando = null; });
  return enviando;
}

// ── Catálogos guardados en el teléfono ─────────────────────────────────
export const leerInspectores = () => leer<Inspector[]>(K.insp, []);
export const leerCarros = () => leer<Carrotanque[]>(K.carros, []);
export const leerVias = () => leer<Via[]>(K.vias, []);
export function guardarCatalogos(c: { insp?: Inspector[]; carros?: Carrotanque[]; vias?: Via[] }) {
  try {
    if (c.insp) escribir(K.insp, c.insp);
    if (c.carros) escribir(K.carros, c.carros.map(({ ult_ts, ult_lat, ult_lon, ult_vel, ult_bateria, ult_fuente, ...x }) => { void ult_ts; void ult_lat; void ult_lon; void ult_vel; void ult_bateria; void ult_fuente; return x; }));
    if (c.vias) escribir(K.vias, c.vias);
  } catch {}
}
export function limpiarCopiasHum() { try { for (const k of [K.insp, K.carros, K.vias, K.hoy]) localStorage.removeItem(k); } catch {} }
