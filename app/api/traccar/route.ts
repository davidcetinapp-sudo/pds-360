// Receptor de ubicaciones de Traccar Client (protocolo OsmAnd).
// En Traccar Client se configura «URL del servidor» = https://<app>/api/traccar y como
// «Identificador del dispositivo» el código del carrotanque que da PDS 360 (Humectación › Configuración).
// Acepta las dos formas que usa Traccar Client:
//   · parámetros sueltos (id, lat, lon, timestamp, speed en nudos, bearing, accuracy, batt) en la URL o el cuerpo;
//   · JSON {device_id, location:{timestamp, coords:{latitude, longitude, speed m/s, heading, accuracy}, battery:{level}}}
//     (location puede venir como lista).
// Responde 200 cuando guarda (o el punto ya estaba) para que el teléfono lo borre de su memoria.
import { createClient } from '@supabase/supabase-js';

export const dynamic = 'force-dynamic';

interface Punto { ts: string; lat: number; lon: number; vel?: number; rumbo?: number; prec?: number; bat?: number }

const num = (v: unknown): number | undefined => {
  if (v === null || v === undefined || v === '') return undefined;
  const n = typeof v === 'number' ? v : Number(String(v).replace(',', '.'));
  return Number.isFinite(n) ? n : undefined;
};

function fechaISO(v: unknown): string {
  if (v === null || v === undefined || v === '') return new Date().toISOString();
  const n = num(v);
  if (n !== undefined && /^\d+(\.\d+)?$/.test(String(v))) return new Date(n < 1e11 ? n * 1000 : n).toISOString();
  const s = String(v).trim();
  const d = new Date(/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}/.test(s) && !/[zZ]|[+-]\d{2}:?\d{2}$/.test(s) ? s.replace(' ', 'T') + 'Z' : s);
  return Number.isNaN(d.getTime()) ? new Date().toISOString() : d.toISOString();
}

function desdeParametros(p: URLSearchParams): { id: string; puntos: Punto[] } {
  const id = p.get('id') || p.get('deviceid') || '';
  let lat = num(p.get('lat')), lon = num(p.get('lon'));
  const loc = p.get('location');
  if ((lat === undefined || lon === undefined) && loc) { const [a, b] = loc.split(','); lat = num(a); lon = num(b); }
  if (lat === undefined || lon === undefined) return { id, puntos: [] };
  const nudos = num(p.get('speed'));
  return { id, puntos: [{
    ts: fechaISO(p.get('timestamp')), lat, lon,
    vel: nudos !== undefined ? Math.round(nudos * 1.852 * 10) / 10 : undefined,
    rumbo: num(p.get('bearing') ?? p.get('heading')), prec: num(p.get('accuracy')), bat: num(p.get('batt')),
  }] };
}

function desdeJSON(j: Record<string, unknown>): { id: string; puntos: Punto[] } {
  const id = String(j.device_id ?? j.deviceId ?? j.id ?? '');
  const lista = Array.isArray(j.location) ? j.location : j.location ? [j.location] : [];
  const puntos: Punto[] = [];
  for (const l of lista as Record<string, unknown>[]) {
    const c = (l?.coords || {}) as Record<string, unknown>;
    const lat = num(c.latitude), lon = num(c.longitude);
    if (lat === undefined || lon === undefined) continue;
    const ms = num(c.speed); const b = num((l.battery as Record<string, unknown> | undefined)?.level);
    puntos.push({
      ts: fechaISO(l.timestamp), lat, lon,
      vel: ms !== undefined && ms >= 0 ? Math.round(ms * 3.6 * 10) / 10 : undefined,
      rumbo: num(c.heading), prec: num(c.accuracy),
      bat: b !== undefined && b >= 0 ? (b <= 1 ? Math.round(b * 100) : b) : undefined,
    });
  }
  return { id, puntos };
}

async function recibir(req: Request) {
  const url = new URL(req.url);
  let datos = desdeParametros(url.searchParams);
  let texto = '';
  if (req.method === 'POST') {
    texto = await req.text().catch(() => '');
    if (texto.trim().startsWith('{') || texto.trim().startsWith('[')) {
      try {
        const j = JSON.parse(texto);
        const d = desdeJSON(Array.isArray(j) ? { location: j } : j);
        datos = { id: d.id || datos.id, puntos: d.puntos.length ? d.puntos : datos.puntos };
      } catch { /* cuerpo dañado: se queda con la URL */ }
    } else if (texto.includes('=')) {
      const d = desdeParametros(new URLSearchParams(texto));
      datos = { id: d.id || datos.id, puntos: d.puntos.length ? d.puntos : datos.puntos };
    }
  }
  if (!datos.id) return new Response('Falta el identificador del dispositivo', { status: 400 });

  const supabase = createClient(process.env.NEXT_PUBLIC_SUPABASE_URL!, process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY!, {
    auth: { persistSession: false, autoRefreshToken: false },
  });
  // Muestra de lo que llegó (sin el identificador), para diagnosticar desde Configuración
  const muestra = `${req.method} ${url.search.slice(0, 160)} ${texto.slice(0, 200)}`.trim();
  const { data, error } = await supabase.rpc('hum_recibir_traccar', { p_codigo: datos.id.slice(0, 64), p_puntos: datos.puntos.slice(0, 500), p_muestra: muestra });
  if (error) return new Response('Error al guardar', { status: 500 });
  if (data === -1) return new Response('Dispositivo no registrado en PDS 360', { status: 404 });
  return new Response('OK', { status: 200, headers: { 'Cache-Control': 'no-store' } });
}

export const GET = recibir;
export const POST = recibir;
