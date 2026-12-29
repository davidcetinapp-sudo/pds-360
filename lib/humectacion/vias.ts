// Humectación de vías: plano de vías y cálculo de tramos de un recorrido.
// Todo se calcula en CTM12 (metros), así las distancias son directas.
import { aCTM12, type PuntoCTM } from './ctm12';

export interface Via {
  id: string;
  nombre: string;
  capa: string;              // VIA_AZUL, VIA_AMARILLA…
  color: string;             // #rrggbb
  /** Líneas de la vía en CTM12: [[E,N],[E,N],…] por línea. */
  lineas: [number, number][][];
  longitud_m: number;
  activo?: boolean;
  orden?: number;
}

export const COLORES_CAPA: Record<string, { color: string; nombre: string }> = {
  VIA_NACIONAL: { color: '#3a3a3a', nombre: 'Vía nacional' },
  VIA_AZUL: { color: '#1f6fd1', nombre: 'Vía azul' },
  VIA_AMARILLA: { color: '#e0a800', nombre: 'Vía amarilla' },
  VIA_ROJA: { color: '#d62828', nombre: 'Vía roja' },
};
export const COLOR_FUERA = '#8a5cf6';

const dist = (a: [number, number], b: [number, number]) => Math.hypot(a[0] - b[0], a[1] - b[1]);
const largo = (l: [number, number][]) => { let s = 0; for (let i = 1; i < l.length; i++) s += dist(l[i - 1], l[i]); return s; };

/** Douglas-Peucker: quita vértices que se desvían menos de `tol` metros. */
export function simplificar(l: [number, number][], tol = 0.5): [number, number][] {
  if (l.length < 3) return l;
  const keep = new Uint8Array(l.length); keep[0] = keep[l.length - 1] = 1;
  const pila: [number, number][] = [[0, l.length - 1]];
  while (pila.length) {
    const [i, j] = pila.pop()!;
    let max = 0, idx = -1;
    for (let k = i + 1; k < j; k++) { const d = distSeg(l[k], l[i], l[j]); if (d > max) { max = d; idx = k; } }
    if (max > tol && idx > 0) { keep[idx] = 1; pila.push([i, idx], [idx, j]); }
  }
  return l.filter((_, k) => keep[k]);
}

function distSeg(p: [number, number], a: [number, number], b: [number, number]) {
  const dx = b[0] - a[0], dy = b[1] - a[1]; const L = dx * dx + dy * dy;
  let t = L ? ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / L : 0; t = Math.max(0, Math.min(1, t));
  return Math.hypot(p[0] - a[0] - t * dx, p[1] - a[1] - t * dy);
}

/**
 * Longitud aproximada de una vía dibujada con eje, bordes y líneas repetidas: se recorre cada línea
 * cada 5 m y solo se cuenta lo que está a más de 12 m de lo ya contado (la vía «una sola vez»).
 */
export function longitudUnica(lineas: [number, number][][]): number {
  const celdas = new Map<string, [number, number][]>(); const T = 12; let total = 0;
  const cerca = (p: [number, number]) => {
    const cx = Math.floor(p[0] / T), cy = Math.floor(p[1] / T);
    for (let x = cx - 1; x <= cx + 1; x++) for (let y = cy - 1; y <= cy + 1; y++)
      for (const q of celdas.get(`${x},${y}`) || []) if (Math.hypot(q[0] - p[0], q[1] - p[1]) < T) return true;
    return false;
  };
  const cerrada = (l: [number, number][]) => dist(l[0], l[l.length - 1]) < 1;
  // primero los ejes (líneas abiertas), después los contornos cerrados
  for (const l of [...lineas].sort((a, b) => (+cerrada(a) - +cerrada(b)) || largo(b) - largo(a))) {
    const propios: [number, number][] = [];
    for (let k = 1; k < l.length; k++) {
      const d = dist(l[k - 1], l[k]);
      for (let s = 0; s < d; s += 5) {
        const p: [number, number] = [l[k - 1][0] + (l[k][0] - l[k - 1][0]) * s / d, l[k - 1][1] + (l[k][1] - l[k - 1][1]) * s / d];
        if (cerca(p)) continue;
        total += Math.min(5, d - s); propios.push(p);
      }
    }
    for (const p of propios) { const c = `${Math.floor(p[0] / T)},${Math.floor(p[1] / T)}`; if (!celdas.has(c)) celdas.set(c, []); celdas.get(c)!.push(p); }
  }
  return total;
}

/** Lee las polilíneas de las capas VIA_* de un DXF (texto). */
export function leerDXF(texto: string): { capa: string; puntos: [number, number][] }[] {
  const L = texto.split(/\r?\n/);
  const out: { capa: string; puntos: [number, number][] }[] = [];
  let enEnt = false, cur: { capa: string; puntos: [number, number][] } | null = null;
  let estado: '' | 'P' | 'V' | 'LW' = ''; let vx: [number, number] | null = null; let lwx: number | null = null;
  const cerrarV = () => { if (vx && cur && Number.isFinite(vx[0]) && Number.isFinite(vx[1])) cur.puntos.push(vx); vx = null; };
  for (let i = 0; i + 1 < L.length; i += 2) {
    const c = L[i].trim(), v = L[i + 1].trim();
    if (c === '2' && v === 'ENTITIES') { enEnt = true; continue; }
    if (!enEnt) continue;
    if (c === '0') {
      cerrarV();
      if (v === 'POLYLINE') { cur = { capa: '', puntos: [] }; out.push(cur); estado = 'P'; }
      else if (v === 'LWPOLYLINE') { cur = { capa: '', puntos: [] }; out.push(cur); estado = 'LW'; }
      else if (v === 'VERTEX' && cur) { vx = [NaN, NaN]; estado = 'V'; }
      else if (v === 'SEQEND') { cur = null; estado = ''; }
      else { if (estado === 'LW') cur = null; estado = ''; }
      if (v === 'ENDSEC') break;
      continue;
    }
    if (c === '8' && (estado === 'P' || estado === 'LW') && cur) cur.capa = v.toUpperCase();
    else if (estado === 'V' && vx) { if (c === '10') vx[0] = +v; else if (c === '20') vx[1] = +v; }
    else if (estado === 'LW' && cur) { if (c === '10') lwx = +v; else if (c === '20' && lwx !== null) { cur.puntos.push([lwx, +v]); lwx = null; } }
  }
  return out.filter(p => p.capa.startsWith('VIA') && p.puntos.length > 1);
}

/**
 * Une las polilíneas de una misma capa que se tocan (extremo con cualquier punto a < 2 m) en una sola vía.
 * Devuelve las vías nombradas por color y numeradas de oeste a este: «Vía azul 1», «Vía azul 2»…
 */
export function viasDesdeDXF(texto: string): Omit<Via, 'id'>[] {
  const pl = leerDXF(texto).map(p => ({ capa: p.capa, puntos: simplificar(p.puntos, 0.5) }));
  const padre = pl.map((_, i) => i);
  const raiz = (i: number): number => (padre[i] === i ? i : (padre[i] = raiz(padre[i])));
  const toca = (a: [number, number][], b: [number, number][]) => {
    for (const ext of [a[0], a[a.length - 1]]) for (let k = 1; k < b.length; k++) if (distSeg(ext, b[k - 1], b[k]) < 2) return true;
    return false;
  };
  for (let i = 0; i < pl.length; i++) for (let j = i + 1; j < pl.length; j++) {
    if (pl[i].capa !== pl[j].capa) continue;
    if (toca(pl[i].puntos, pl[j].puntos) || toca(pl[j].puntos, pl[i].puntos)) padre[raiz(i)] = raiz(j);
  }
  const grupos = new Map<number, typeof pl>();
  pl.forEach((p, i) => { const r = raiz(i); if (!grupos.has(r)) grupos.set(r, []); grupos.get(r)!.push(p); });
  const vias = [...grupos.values()].map(g => {
    const lineas = g.map(p => p.puntos);
    const minE = Math.min(...lineas.flat().map(q => q[0]));
    return { capa: g[0].capa, lineas, minE, longitud_m: longitudUnica(lineas) };
  }).filter(v => v.longitud_m >= 20);
  const out: Omit<Via, 'id'>[] = [];
  const capas = [...new Set(vias.map(v => v.capa))].sort((a, b) => Object.keys(COLORES_CAPA).indexOf(a) - Object.keys(COLORES_CAPA).indexOf(b));
  let orden = 0;
  for (const capa of capas) {
    const lista = vias.filter(v => v.capa === capa).sort((a, b) => a.minE - b.minE);
    const base = COLORES_CAPA[capa] || { color: '#666666', nombre: capa.replace(/^VIA_?/, 'Vía ').toLowerCase() };
    lista.forEach((v, k) => out.push({
      nombre: lista.length > 1 ? `${base.nombre} ${k + 1}` : base.nombre, capa, color: base.color,
      lineas: v.lineas.map(l => l.map(q => [Math.round(q[0] * 1000) / 1000, Math.round(q[1] * 1000) / 1000] as [number, number])),
      longitud_m: Math.round(v.longitud_m), orden: orden++,
    }));
  }
  return out;
}

// ── Índice para encontrar rápido la vía más cercana a un punto ────────────
interface Seg { via: number; a: [number, number]; b: [number, number]; acum: number }
export class IndiceVias {
  private celdas = new Map<string, Seg[]>();
  private tam = 50;
  vias: Via[];
  constructor(vias: Via[]) {
    this.vias = vias;
    vias.forEach((v, vi) => {
      let acum = 0;
      for (const l of v.lineas) for (let k = 1; k < l.length; k++) {
        const s: Seg = { via: vi, a: l[k - 1], b: l[k], acum }; acum += dist(l[k - 1], l[k]);
        const x0 = Math.floor(Math.min(s.a[0], s.b[0]) / this.tam), x1 = Math.floor(Math.max(s.a[0], s.b[0]) / this.tam);
        const y0 = Math.floor(Math.min(s.a[1], s.b[1]) / this.tam), y1 = Math.floor(Math.max(s.a[1], s.b[1]) / this.tam);
        for (let x = x0; x <= x1; x++) for (let y = y0; y <= y1; y++) {
          const c = `${x},${y}`; if (!this.celdas.has(c)) this.celdas.set(c, []); this.celdas.get(c)!.push(s);
        }
      }
    });
  }
  /** Vía más cercana (índice), su distancia y la posición a lo largo de la vía (m). */
  cercana(e: number, n: number, max = 25): { via: number; d: number; s: number } | null {
    const cx = Math.floor(e / this.tam), cy = Math.floor(n / this.tam);
    let mejor: { via: number; d: number; s: number } | null = null;
    for (let x = cx - 1; x <= cx + 1; x++) for (let y = cy - 1; y <= cy + 1; y++) {
      for (const s of this.celdas.get(`${x},${y}`) || []) {
        const dx = s.b[0] - s.a[0], dy = s.b[1] - s.a[1]; const L = dx * dx + dy * dy;
        let t = L ? ((e - s.a[0]) * dx + (n - s.a[1]) * dy) / L : 0; t = Math.max(0, Math.min(1, t));
        const d = Math.hypot(e - s.a[0] - t * dx, n - s.a[1] - t * dy);
        if (d <= max && (!mejor || d < mejor.d)) mejor = { via: s.via, d, s: s.acum + t * Math.sqrt(L) };
      }
    }
    return mejor;
  }
}

// ── Recorridos ─────────────────────────────────────────────────────────────
export interface Posicion { ts: string; lat: number; lon: number; velocidad?: number | null; precision?: number | null; fuente?: string | null }
export interface Pausa { desde: string; hasta?: string | null }
export interface Tramo {
  via_id: string | null;
  nombre: string;                 // nombre de la vía en el momento del recorrido
  color: string;
  entrada: string; salida: string; // ISO
  segundos: number;
  inicio: PuntoCTM & { lat: number; lon: number } | null;
  fin: PuntoCTM & { lat: number; lon: number } | null;
  metros_recorridos: number;      // lo que anduvo regando sobre la vía (todas las pasadas)
  metros_humectados: number;      // longitud de vía cubierta (sin repetir)
  pasadas: number;
  agua_m3: number;
}

export function textoPasadas(n: number): string {
  if (n <= 1) return 'Solo ida';
  if (n === 2) return 'Ida y vuelta';
  if (n === 3) return 'Ida, vuelta e ida';
  if (n === 4) return 'Ida y vuelta 2 veces';
  return `${n} pasadas`;
}

/** Segundos de una ventana [desde,hasta] que caen dentro de alguna pausa. */
function enPausa(t: number, pausas: Pausa[], fin: number) {
  return pausas.some(p => { const a = Date.parse(p.desde), b = p.hasta ? Date.parse(p.hasta) : fin; return t >= a && t < b; });
}

export interface DatosRecorrido {
  inicio: string; agua_agotada?: string | null; fin?: string | null;
  pausas?: Pausa[] | null; agua_total_m3: number;
}

/**
 * Parte el recorrido en tramos por vía. El agua se reparte por el tiempo regando en cada tramo
 * (13 m³, 60 min regando, 30 min en una vía → 6,5 m³). Se riega entre «Iniciar» y «Se acabó el agua»
 * (o «Finalizar» si no se marcó), sin contar las pausas. Lo que pasa fuera de las vías del plano
 * queda como «Fuera de las vías del plano».
 */
export function calcularTramos(r: DatosRecorrido, posiciones: Posicion[], indice: IndiceVias, ahora = Date.now()): Tramo[] {
  const t0 = Date.parse(r.inicio);
  const t1 = r.agua_agotada ? Date.parse(r.agua_agotada) : r.fin ? Date.parse(r.fin) : ahora;
  const pausas = r.pausas || [];
  const enVentana = posiciones
    .map(p => ({ t: Date.parse(p.ts), lat: p.lat, lon: p.lon, c: aCTM12(p.lat, p.lon), prec: p.precision ?? null, f: p.fuente ?? null }))
    .filter(p => p.t >= t0 && p.t <= t1 && !enPausa(p.t, pausas, t1) && (p.prec === null || p.prec <= 100))
    .sort((a, b) => a.t - b.t);
  // Traccar manda lo principal; lo de la app solo rellena los huecos (> 20 s sin Traccar), para no mezclar dos GPS.
  const tTraccar = enVentana.filter(p => p.f === 'traccar').map(p => p.t);
  const pts = !tTraccar.length ? enVentana : enVentana.filter(p => {
    if (p.f !== 'app') return true;
    let lo = 0, hi = tTraccar.length - 1;
    while (lo < hi) { const m = (lo + hi) >> 1; if (tTraccar[m] < p.t) lo = m + 1; else hi = m; }
    const cerca = Math.min(Math.abs(tTraccar[lo] - p.t), lo > 0 ? Math.abs(tTraccar[lo - 1] - p.t) : Infinity);
    return cerca > 20000;
  });
  if (!pts.length) return [];
  // 1) a qué vía pertenece cada punto (con un poco de memoria: si sigue cerca de la anterior, se queda en ella)
  const asign: (number | null)[] = [];
  let previa: number | null = null;
  for (const p of pts) {
    const c = indice.cercana(p.c.e, p.c.n, 25);
    let via = c ? c.via : null;
    if (previa !== null && via !== previa) {
      const misma = indice.cercana(p.c.e, p.c.n, 35);
      if (misma && misma.via === previa) via = previa;
    }
    asign.push(via); previa = via;
  }
  // 2) suavizado: pasos cortos (1 punto) entre dos tramos iguales se unen
  for (let i = 1; i + 1 < asign.length; i++) if (asign[i - 1] === asign[i + 1] && asign[i] !== asign[i - 1]) asign[i] = asign[i - 1];
  // 3) duración de cada punto: mitad del intervalo antes y después (el primero desde el inicio, el último hasta el fin)
  const dur = pts.map((p, i) => {
    const a = i === 0 ? t0 : (pts[i - 1].t + p.t) / 2;
    const b = i === pts.length - 1 ? t1 : (p.t + pts[i + 1].t) / 2;
    let s = 0; for (let t = a; t < b; t += 1000) if (!enPausa(t, pausas, t1)) s += Math.min(1000, b - t);
    return s / 1000;
  });
  // 4) tramos consecutivos (cada uno con sus corridas de puntos sobre la misma vía)
  type Crudo = { v: number | null; corridas: number[][]; segundos: number; i0: number; i1: number };
  const crudos: Crudo[] = [];
  for (let i = 0; i < pts.length; i++) {
    const v = asign[i]; const ult = crudos[crudos.length - 1];
    if (ult && ult.v === v) { ult.corridas[ult.corridas.length - 1].push(i); ult.segundos += dur[i]; ult.i1 = i; }
    else crudos.push({ v, corridas: [[i]], segundos: dur[i], i0: i, i1: i });
  }
  // tramos muy cortos (< 20 s) se suman al anterior para no llenar el registro de ruido; iguales seguidos se unen
  const limpio: Crudo[] = [];
  for (const t of crudos) {
    const prev = limpio[limpio.length - 1];
    if (prev && t.segundos < 20) { prev.segundos += t.segundos; prev.i1 = t.i1; continue; }
    if (prev && prev.v === t.v) { prev.segundos += t.segundos; prev.i1 = t.i1; prev.corridas.push(...t.corridas); continue; }
    limpio.push(t);
  }
  const total = limpio.reduce((s, t) => s + t.segundos, 0) || 1;
  const punto = (i: number) => ({ ...pts[i].c, lat: pts[i].lat, lon: pts[i].lon });
  return limpio.map(t => {
    const via = t.v === null ? null : indice.vias[t.v];
    const { recorridos, humectados } = medirCobertura(t.corridas.map(c => c.map(i => [pts[i].c.e, pts[i].c.n] as [number, number])));
    const humect = Math.min(humectados, recorridos);
    const pasadas = t.v === null || humect < 1 ? 1 : Math.max(1, Math.round(recorridos / humect));
    return {
      via_id: via?.id ?? null, nombre: via?.nombre ?? 'Fuera de las vías del plano', color: via?.color ?? COLOR_FUERA,
      entrada: new Date(t.i0 === 0 ? t0 : pts[t.i0].t).toISOString(),
      salida: new Date(t.i1 === pts.length - 1 ? t1 : pts[t.i1].t).toISOString(),
      segundos: Math.round(t.segundos), inicio: punto(t.i0), fin: punto(t.i1),
      metros_recorridos: Math.round(recorridos), metros_humectados: Math.round(humect), pasadas,
      agua_m3: Math.round(r.agua_total_m3 * t.segundos / total * 100) / 100,
    };
  });
}

/**
 * Metros recorridos y metros de terreno cubiertos (sin repetir) de unas corridas de puntos (CTM12).
 * 1) Se quitan los saltos menores de 8 m (temblor del GPS o puntos muy seguidos).
 * 2) El camino se muestrea cada 2 m; un tramo cuenta como nuevo si no pasa a menos de 10 m de lo ya
 *    recorrido antes, sin contar los últimos 25 m del propio camino (así el avance normal no se confunde
 *    con volver sobre lo regado, venga un punto cada 1 s o cada 10 s).
 */
export function medirCobertura(corridas: [number, number][][]): { recorridos: number; humectados: number } {
  const R = 10, LAG = 25, PASO = 2, T = 10;
  const celdas = new Map<string, [number, number][]>();
  const cerca = (p: [number, number]) => {
    const cx = Math.floor(p[0] / T), cy = Math.floor(p[1] / T);
    for (let x = cx - 1; x <= cx + 1; x++) for (let y = cy - 1; y <= cy + 1; y++)
      for (const q of celdas.get(`${x},${y}`) || []) if (Math.hypot(q[0] - p[0], q[1] - p[1]) < R) return true;
    return false;
  };
  const fijar = (p: [number, number]) => { const k = `${Math.floor(p[0] / T)},${Math.floor(p[1] / T)}`; if (!celdas.has(k)) celdas.set(k, []); celdas.get(k)!.push(p); };
  let recorridos = 0, nuevos = 0;
  for (const c of corridas) {
    const fl: [number, number][] = [];
    for (const p of c) if (!fl.length || dist(fl[fl.length - 1], p) >= 8) fl.push(p);
    if (c.length > 1 && fl.length && dist(fl[fl.length - 1], c[c.length - 1]) >= 3) fl.push(c[c.length - 1]);
    const espera: { p: [number, number]; s: number }[] = []; let s = 0;
    for (let k = 1; k < fl.length; k++) {
      const d = dist(fl[k - 1], fl[k]); if (d > 500) continue;   // salto imposible: no se cuenta
      recorridos += d;
      for (let u = PASO / 2; u < d; u += PASO) {
        const p: [number, number] = [fl[k - 1][0] + (fl[k][0] - fl[k - 1][0]) * u / d, fl[k - 1][1] + (fl[k][1] - fl[k - 1][1]) * u / d];
        const sp = s + u;
        while (espera.length && espera[0].s <= sp - LAG) fijar(espera.shift()!.p);
        if (!cerca(p)) nuevos++;
        espera.push({ p, s: sp });
      }
      s += d;
    }
    for (const e of espera) fijar(e.p);
  }
  return { recorridos, humectados: nuevos * PASO };
}

/** Si no hubo ninguna ubicación: un solo tramo con las coordenadas de los botones. */
export function tramoSinGPS(r: DatosRecorrido & { inicio_lat?: number | null; inicio_lon?: number | null; fin_lat?: number | null; fin_lon?: number | null }): Tramo {
  const pt = (lat?: number | null, lon?: number | null) => (lat != null && lon != null ? { ...aCTM12(lat, lon), lat, lon } : null);
  const fin = r.agua_agotada || r.fin || r.inicio;
  return {
    via_id: null, nombre: 'Sin recorrido GPS', color: COLOR_FUERA, entrada: r.inicio, salida: fin,
    segundos: Math.round((Date.parse(fin) - Date.parse(r.inicio)) / 1000),
    inicio: pt(r.inicio_lat, r.inicio_lon), fin: pt(r.fin_lat, r.fin_lon),
    metros_recorridos: 0, metros_humectados: 0, pasadas: 1, agua_m3: r.agua_total_m3,
  };
}

/** Distancia recorrida (m) de una lista de posiciones. */
export function distanciaRecorrida(pos: Posicion[]): number {
  let s = 0;
  for (let i = 1; i < pos.length; i++) {
    const a = aCTM12(pos[i - 1].lat, pos[i - 1].lon), b = aCTM12(pos[i].lat, pos[i].lon);
    const d = Math.hypot(a.e - b.e, a.n - b.n); if (d < 2000) s += d;
  }
  return s;
}
