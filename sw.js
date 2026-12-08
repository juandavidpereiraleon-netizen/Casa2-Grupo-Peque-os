/* Guarda la app en el celular para que abra rápido.
   Cambia VERSION cada vez que subas cambios a Netlify. */
const VERSION = 'grupos-casa2-v4';
const BASE = ['./', 'index.html', 'manifest.webmanifest', 'img/logo-casa2.png',
              'img/icon-192.png', 'img/icon-512.png', 'img/apple-touch-icon.png', 'img/favicon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(BASE)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request;
  const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;   // datos de Google: siempre en vivo
  // La página: primero la red (para tener lo último) y si no hay internet, la guardada
  if (req.mode === 'navigate') {
    e.respondWith(fetch(req).then(r => {
      const copia = r.clone(); caches.open(VERSION).then(c => c.put('index.html', copia)); return r;
    }).catch(() => caches.match('index.html')));
    return;
  }
  // Imágenes, íconos y demás: lo guardado primero
  e.respondWith(caches.match(req).then(r => r || fetch(req).then(res => {
    const copia = res.clone(); caches.open(VERSION).then(c => c.put(req, copia)); return res;
  })));
});
