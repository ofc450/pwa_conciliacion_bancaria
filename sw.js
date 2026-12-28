const CACHE_STATIC = 'conciliacion-static-v1';
const CACHE_SHARED = 'conciliacion-shared-v1';
const SHARED_KEY = new URL('./__shared_receipt__', self.registration.scope).href;

const STATIC_ASSETS = [
  './',
  './index.html',
  './styles.css',
  './app.js',
  './manifest.json',
  './icon-192.png',
  './icon-512.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_STATIC)
      .then((cache) => cache.addAll(STATIC_ASSETS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((k) => k !== CACHE_STATIC && k !== CACHE_SHARED)
          .map((k) => caches.delete(k))
      )
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  const url = new URL(req.url);

  // Web Share Target: recibe captura compartida desde Android y la guarda en Cache
  if (req.method === 'POST' && url.searchParams.get('shared') === '1' && url.origin === self.location.origin) {
    event.respondWith((async () => {
      try {
        const formData = await req.formData();
        const file = formData.get('comprobante');
        if (file) {
          const cache = await caches.open(CACHE_SHARED);
          await cache.put(
            SHARED_KEY,
            new Response(file, {
              headers: {
                'Content-Type': file.type || 'image/jpeg',
                'X-Filename': encodeURIComponent(file.name || 'comprobante.jpg')
              }
            })
          );
        }
      } catch (_) {}
      const target = new URL('./index.html?shared=1', self.registration.scope).href;
      return Response.redirect(target, 303);
    })());
    return;
  }

  // Nunca cachear llamadas a Apps Script ni peticiones no-GET
  if (req.method !== 'GET' || url.hostname.includes('script.google.com') || url.hostname.includes('googleusercontent.com')) {
    return;
  }

  // Recursos estáticos del mismo origen: network-first con respaldo en cache
  if (url.origin === self.location.origin) {
    event.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.status === 200) {
            const copy = res.clone();
            caches.open(CACHE_STATIC).then((c) => c.put(req, copy));
          }
          return res;
        })
        .catch(() => caches.match(req).then((r) => r || caches.match('./index.html')))
    );
  }
});
