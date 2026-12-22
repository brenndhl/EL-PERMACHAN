// Guarda la "carcasa" de la app para que abra al instante; los datos siempre vienen de internet.
// La carcasa se sirve desde la caché y se actualiza por detrás (la versión nueva se ve en la siguiente apertura).
const CACHE = 'ep-v8';
const ARCHIVOS = ['./', 'index.html', 'administracion.html', 'caja.html', 'manifest.webmanifest', 'manifest-admin.webmanifest', 'manifest-caja.webmanifest', 'icono-192.png', 'icono-512.png', 'logo-256.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(ARCHIVOS))); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))));
  self.clients.claim();
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (u.origin !== location.origin || e.request.method !== 'GET') return;
  const red = fetch(e.request).then(r => { if (r.ok) { const c = r.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); } return r; });
  e.respondWith(caches.match(e.request, { ignoreSearch: e.request.mode === 'navigate' })
    .then(guardada => guardada || red).catch(() => red));
  e.waitUntil(red.catch(() => {}));
});
