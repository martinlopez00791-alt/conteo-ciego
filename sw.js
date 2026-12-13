// Funciona sin internet: sirve desde la caché y actualiza en segundo plano
// (la siguiente vez que abras la app ya tendrá la versión nueva).
const CACHE = 'conteo-ciego-v1';
const ARCHIVOS = ['./', 'index.html', 'app.js', 'xlsx.js', 'productos.js', 'config.js', 'manifest.webmanifest',
  'icon-180.png', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(ARCHIVOS)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys()
    .then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(caches.open(CACHE).then(async (cache) => {
    const enCache = await cache.match(e.request, { ignoreSearch: true });
    const red = fetch(e.request).then((r) => {
      if (r.ok) cache.put(e.request, r.clone());
      return r;
    }).catch(() => enCache);
    return enCache || red;
  }));
});
