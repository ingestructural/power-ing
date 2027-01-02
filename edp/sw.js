/* Service worker — EDP. Página: primero la red (así llegan las versiones nuevas) y, sin conexión, la copia guardada.
   Íconos y lector de PDF: copia guardada. Datos (Supabase, UF): siempre por la red. */
const CACHE = 'edp-20270102-0230';
const CORE = ['./', './index.html', './manifest.webmanifest', './icon-180.png', './icon-192.png', './icon-512.png', './logo-ing.png'];
self.addEventListener('install', e => { self.skipWaiting(); e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE))); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('edp-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request; if (r.method !== 'GET') return;
  const u = new URL(r.url); if (u.origin !== location.origin) return;
  if (/\/uf\.json$/.test(u.pathname)) return;
  const BASE = new URL('./', self.registration.scope).pathname;
  if (u.pathname === BASE || u.pathname === BASE + 'index.html') {
    e.respondWith(fetch(r, {cache: 'no-store'}).then(res => { const cp = res.clone(); caches.open(CACHE).then(c => c.put('./index.html', cp)); return res; }).catch(() => caches.match('./index.html')));
    return;
  }
  e.respondWith(caches.match(r).then(hit => hit || fetch(r).then(res => { if (res.ok) { const cp = res.clone(); caches.open(CACHE).then(c => c.put(r, cp)); } return res; })));
});
