// Núcleo Admin · funciona sin internet y se actualiza sola.
const CACHE = 'nucleo-admin-v10';
const BASE = ['./', './index.html', './manifest.webmanifest', './icons/brote-192.png', './icons/brote-512.png'];
self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(BASE)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return; // la hoja de Google y las fuentes van directo
  // Primero la red, sin la caché del navegador (para recibir cada cambio apenas se publica); si no hay señal, la copia guardada.
  e.respondWith(
    fetch(req, { cache: 'no-store' }).then((res) => {
      const copy = res.clone();
      caches.open(CACHE).then((c) => c.put(req, copy));
      return res;
    }).catch(() => caches.match(req).then((r) => r || caches.match('./index.html')))
  );
});
