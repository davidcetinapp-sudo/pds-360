// lib/consultasCompletas.ts
//
// La base (PostgREST de Supabase) entrega como máximo 1.000 filas por consulta y lo hace SIN avisar:
// un informe de un mes con 1.228 registros de asistencia salía con 1.000. Además, una lista larga de
// identificadores en `.in()` arma una dirección tan larga que el servidor la rechaza.
//
// Este envoltorio de fetch corrige las dos cosas en un solo punto, para todas las consultas de la app:
//  - Si una lectura devuelve exactamente el tope, la repite por páginas (ordenadas por id para no
//    repetir ni saltar filas) hasta traerlas todas.
//  - Si un filtro `in.(…)` trae más de LOTE valores, lo parte en varias consultas y une el resultado,
//    respetando el orden pedido.
// No toca escrituras, funciones (rpc), consultas de una sola fila ni conteos.

const TOPE = 1000;          // = max_rows del proyecto en Supabase
const LOTE = 120;           // valores por consulta en un filtro in.(…)
const MAX_PAGINAS = 300;    // freno de seguridad (300.000 filas)

type Fila = Record<string, unknown>;

function textoUrl(entrada: RequestInfo | URL): string {
  return typeof entrada === 'string' ? entrada : entrada instanceof URL ? entrada.href : entrada.url;
}

/** Ordena como lo haría la base con `order=col.asc,col2.desc…` (solo columnas propias). */
function ordenar(filas: Fila[], order: string | null) {
  if (!order) return;
  const claves = order.split(',').map((p) => {
    const [col, dir = 'asc', nulls] = p.split('.');
    return { col, desc: dir === 'desc', nullsFirst: nulls ? nulls === 'nullsfirst' : dir === 'desc' };
  }).filter((c) => c.col && !c.col.includes('('));
  if (!claves.length) return;
  filas.sort((a, b) => {
    for (const { col, desc, nullsFirst } of claves) {
      const x = a[col], y = b[col];
      if (x === y) continue;
      if (x == null) return nullsFirst ? -1 : 1;
      if (y == null) return nullsFirst ? 1 : -1;
      const c = typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y));
      if (c) return desc ? -c : c;
    }
    return 0;
  });
}

export function conConsultasCompletas(base: typeof fetch): typeof fetch {
  return async (entrada, init) => {
    const url = textoUrl(entrada);
    const metodo = (init?.method || (entrada instanceof Request ? entrada.method : 'GET')).toUpperCase();
    if (metodo !== 'GET' || !url.includes('/rest/v1/') || url.includes('/rest/v1/rpc/')) return base(entrada, init);
    const h = new Headers(init?.headers || (entrada instanceof Request ? entrada.headers : undefined));
    if ((h.get('Accept') || '').includes('vnd.pgrst.object') || h.get('Range') || (h.get('Prefer') || '').includes('count=')) {
      return base(entrada, init);
    }
    const u = new URL(url);
    if (u.searchParams.has('limit') || u.searchParams.has('offset')) return base(entrada, init);

    // ¿Hay un filtro in.(…) demasiado largo? Solo se parten listas simples (sin comillas).
    let claveIn: string | null = null, valores: string[] = [];
    for (const [k, v] of u.searchParams) {
      const m = /^in\.\((.*)\)$/.exec(v);
      if (m && !m[1].includes('"')) {
        const lista = m[1] ? m[1].split(',') : [];
        if (lista.length > LOTE && lista.length > valores.length) { claveIn = k; valores = lista; }
      }
    }
    const consultas: URL[] = [];
    if (claveIn) {
      for (let i = 0; i < valores.length; i += LOTE) {
        const p = new URL(u);
        p.searchParams.set(claveIn, `in.(${valores.slice(i, i + LOTE).join(',')})`);
        consultas.push(p);
      }
    } else consultas.push(u);

    const pedir = (x: URL) => base(x.href, { ...init, method: 'GET', headers: h });

    // Si solo hay una consulta y no llega al tope, se devuelve la respuesta original tal cual.
    const todas: Fila[] = [];
    for (const c of consultas) {
      const r = await pedir(c);
      if (!r.ok) return r;
      const filas = await r.clone().json() as unknown;
      if (!Array.isArray(filas)) return r;
      if (filas.length < TOPE) {
        if (consultas.length === 1) return r;
        todas.push(...filas as Fila[]);
        continue;
      }
      // Llegó al tope: repetir por páginas con orden estable (id como desempate).
      const pag = new URL(c);
      const order = pag.searchParams.get('order');
      if (!order) pag.searchParams.set('order', 'id.asc');
      else if (!/(^|,)id\./.test(order)) pag.searchParams.set('order', `${order},id.asc`);
      for (let n = 0; n < MAX_PAGINAS; n++) {
        pag.searchParams.set('offset', String(n * TOPE));
        pag.searchParams.set('limit', String(TOPE));
        const rp = await pedir(pag);
        if (!rp.ok) return rp;
        const fp = await rp.json() as Fila[];
        todas.push(...fp);
        if (fp.length < TOPE) break;
      }
    }
    if (consultas.length > 1) ordenar(todas, u.searchParams.get('order'));
    return new Response(JSON.stringify(todas), {
      status: 200,
      headers: { 'Content-Type': 'application/json; charset=utf-8', 'Content-Range': `0-${Math.max(todas.length - 1, 0)}/*` },
    });
  };
}
