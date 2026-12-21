// Guarda la app en el teléfono para que abra sin señal.
// Siempre busca primero la versión nueva; lo guardado se usa solo si no hay conexión.
const CACHE = 'portal-v1';
const ARCHIVOS = ['./', 'logo_diemar4.png', 'manifest.webmanifest', 'iconos/icono-192.png',
  'estaciones/', 'estaciones/estilo.css', 'estaciones/config.js',
  'estaciones/vendor/leaflet.js', 'estaciones/vendor/leaflet.css',
  'estaciones/vendor/leaflet.markercluster.js', 'estaciones/vendor/MarkerCluster.css'];

self.addEventListener('install', e => e.waitUntil(
  caches.open(CACHE).then(c => c.addAll(ARCHIVOS)).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(
  caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('portal-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(fetch(e.request).then(r => {
    if (r.ok) { const copia = r.clone(); e.waitUntil(caches.open(CACHE).then(async c => { if (await c.match(e.request, { ignoreSearch: true })) await c.put(e.request, copia); })); }
    return r;
  }).catch(async () => (await caches.match(e.request, { ignoreSearch: true })) || Response.error()));
});
