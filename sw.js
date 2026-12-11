const VERSION = 'acrux-v2';   // Subir el número en cada cambio de interfaz
const SHELL = ['./', './index.html', './movil.html', './manifest.json', './icon.svg'];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET') return;  // Los POST van directo a la red

  // Datos (Apps Script): Network-First con respaldo en caché
  if (url.hostname.endsWith('script.google.com') || url.hostname.endsWith('googleusercontent.com')) {
    e.respondWith(networkFirst(e.request));
    return;
  }
  // Interfaz (mismo origen): Cache-First
  if (url.origin === self.location.origin) {
    e.respondWith(cacheFirst(e.request));
  }
});

async function networkFirst(req) {
  const cache = await caches.open(VERSION);
  try {
    const res = await fetch(req);
    if (res.ok) cache.put(req, res.clone());
    return res;
  } catch {
    const hit = await cache.match(req);
    return hit || new Response(JSON.stringify({ ok: false, error: 'Sin conexión' }),
      { headers: { 'Content-Type': 'application/json' } });
  }
}

async function cacheFirst(req) {
  const cache = await caches.open(VERSION);
  const hit = await cache.match(req);
  if (hit) return hit;
  const res = await fetch(req);
  if (res.ok) cache.put(req, res.clone());
  return res;
}
