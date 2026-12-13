// Powerchina PDS 360 — Service Worker v5
//
// Qué hace: permite instalar la app y acelera la carga guardando SOLO los archivos de la app
// (código y estilos de cada versión, íconos) y los formatos del sistema de calidad (plantilla Excel
// y logo), para poder diligenciar y descargar una inspección sin señal.
// Si se cambia una plantilla en /formatos/, sube el número de CACHE_NAME para que los teléfonos la renueven.
//
// Qué NO hace, a propósito: nunca guarda respuestas de la base de datos (Supabase) ni de /api.
// La versión anterior las guardaba ("cache-first" para todo GET, incluso de otros dominios):
// por eso la app mostraba datos viejos tras guardar y los datos de un usuario quedaban en el
// teléfono después de cerrar sesión. Al activarse, esta versión borra esas cachés antiguas.

const CACHE_NAME = 'pds360-v6';
const STATIC_URLS = ['/icons/icon-192.png', '/icons/icon-512.png', '/manifest.json', '/formatos/F-AM-517-12.xlsx', '/formatos/F-AM-502-12.xlsx', '/formatos/logo-powerchina.jpeg'];

self.addEventListener('install', (e) => {
  e.waitUntil(
    caches.open(CACHE_NAME)
      .then((c) => c.addAll(STATIC_URLS).catch(() => {}))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

function esEstatico(url) {
  return url.pathname.startsWith('/_next/static/') || url.pathname.startsWith('/icons/') || url.pathname.startsWith('/formatos/') || url.pathname === '/manifest.json';
}

self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;                 // escrituras: siempre directo a la red
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;  // Supabase y cualquier otro dominio: nunca se cachea
  if (url.pathname.startsWith('/api/')) return;     // API propia: nunca se cachea

  // Páginas: siempre de la red (versión más reciente); sin red, la última copia de la app.
  if (req.mode === 'navigate') {
    e.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.ok) { const copia = res.clone(); caches.open(CACHE_NAME).then((c) => c.put('/', copia)); }
          return res;
        })
        .catch(() => caches.match('/').then((r) => r || new Response('Sin conexión', { status: 503, headers: { 'Content-Type': 'text/plain; charset=utf-8' } })))
    );
    return;
  }

  // Archivos de la app con nombre único por versión: primero la caché.
  if (esEstatico(url)) {
    e.respondWith(
      caches.match(req).then((cached) => cached || fetch(req).then((res) => {
        if (res && res.ok) { const copia = res.clone(); caches.open(CACHE_NAME).then((c) => c.put(req, copia)); }
        return res;
      }))
    );
  }
  // Todo lo demás: comportamiento normal del navegador.
});
