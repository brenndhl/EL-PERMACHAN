// Guarda la "carcasa" de la app para que abra rápido; los datos siempre vienen de internet.
const CACHE = 'ep-v5';
const ARCHIVOS = ['./', 'index.html', 'manifest.webmanifest', 'manifest-admin.webmanifest', 'manifest-caja.webmanifest', 'icono-192.png', 'icono-512.png', 'logo-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(ARCHIVOS))); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))));
  self.clients.claim();
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (u.origin !== location.origin || e.request.method !== 'GET') return;
  e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); return r; })
    .catch(() => caches.match(e.request)));
});
