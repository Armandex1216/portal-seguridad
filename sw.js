/* Service worker del portal: solo guarda la pantalla de inicio.
   No toca /presentaciones/, /evaluaciones/, /informes/ ni /cumplimiento/ (cada módulo maneja lo suyo). */
const CACHE = 'portal-v5';
const FILES = ['./', 'index.html', 'portal-nav.js', 'manifest.webmanifest', 'favicon.ico',
  'assets/img/logo-hochschild.png', 'assets/img/portada.jpg', 'assets/img/icono-examen.svg',
  'assets/icons/icon-32.png', 'assets/icons/icon-192.png', 'assets/icons/icon-512.png'];

self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== CACHE).map(n => caches.delete(n)))).then(() => self.clients.claim())); });

self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  if (/^\/(presentaciones|evaluaciones|informes|cumplimiento)(\/|$)/.test(u.pathname)) return; // módulos: pasan directo
  // Red primero, caché si no hay internet
  e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); return r; })
    .catch(() => caches.match(e.request).then(r => r || caches.match('./'))));
});
