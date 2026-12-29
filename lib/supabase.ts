// lib/supabase.ts
import { createClient } from '@supabase/supabase-js';
import { conConsultasCompletas } from './consultasCompletas';

const supabaseUrl  = process.env.NEXT_PUBLIC_SUPABASE_URL!;
const supabaseAnon = process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY!;

/**
 * Con señal débil (4G sin datos) una petición puede quedarse esperando minutos. Se corta a tiempo y se
 * reporta como falla de red, para que la app use lo guardado en el teléfono y deje los registros en cola.
 * Las subidas de archivos (storage) no tienen límite.
 */
const ESPERA_LECTURA_MS=15000, ESPERA_ESCRITURA_MS=30000;
const fetchConLimite: typeof fetch = (entrada, init) => {
  const url = typeof entrada === 'string' ? entrada : entrada instanceof URL ? entrada.href : entrada.url;
  if (url.includes('/storage/v1/')) return fetch(entrada, init);
  const metodo = (init?.method || (entrada instanceof Request ? entrada.method : 'GET')).toUpperCase();
  const ms = metodo === 'GET' || metodo === 'HEAD' || url.includes('/auth/v1/token') ? ESPERA_LECTURA_MS : ESPERA_ESCRITURA_MS;
  const ctrl = new AbortController();
  const externa = init?.signal;
  if (externa) { if (externa.aborted) ctrl.abort(); else externa.addEventListener('abort', () => ctrl.abort(), { once: true }); }
  let agotado = false;
  const t = setTimeout(() => { agotado = true; ctrl.abort(); }, ms);
  return fetch(entrada, { ...init, signal: ctrl.signal })
    .catch((e) => { throw agotado ? new TypeError('Failed to fetch (sin respuesta del servidor: señal débil)') : e; })
    .finally(() => clearTimeout(t));
};

export const supabase = createClient(supabaseUrl, supabaseAnon, {
  global: { fetch: conConsultasCompletas(fetchConLimite) },   // sin tope de 1.000 filas; cada página con su límite de espera
  auth: {
    persistSession:    true,
    autoRefreshToken:  true,   // FIX ERROR 2: sesión nunca expira mientras usa la app
    detectSessionInUrl: false,
  },
});

export type UserRole = 'admin' | 'lider' | 'tecnico' | 'gerencia' | 'cliente' | 'visualizador' | 'registrador';

export interface Profile {
  id:              string;
  nombre:          string;
  correo:          string;
  rol:             UserRole;
  especialidad_id?: string;
  activo:          boolean;
  /** Administrador principal: único que crea usuarios y cambia roles. Solo se marca desde el servidor. */
  superadmin?:     boolean;
}
