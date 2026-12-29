'use strict';

const CACHE_STATIC = 'conciliacion-static-v3';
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
      .then((cache) =>
        Promise.allSettled(
          STATIC_ASSETS.map((asset) => cache.add(new Request(asset, { cache: 'reload' })))
        )
      )
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) =>
        Promise.all(
          keys
            .filter((k) => k !== CACHE_STATIC && k !== CACHE_SHARED)
            .map((k) => caches.delete(k))
        )
      )
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.cache === 'only-if-cached' && req.mode !== 'same-origin') return;
  const url = new URL(req.url);

  // Web Share Target: recibe captura compartida desde Android y la guarda en Cache
  if (req.method === 'POST' && url.searchParams.get('shared') === '1' && url.origin === self.location.origin) {
    event.respondWith((async () => {
      try {
        const formData = await req.formData();
        const files = formData.getAll('comprobante');
        const file = files.find((f) => f && typeof f.size === 'number' && f.size > 0) || formData.get('comprobante');
        if (file && typeof file.arrayBuffer === 'function') {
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

  // Nunca cachear llamadas a Apps Script, protocolos no HTTP(S) ni peticiones no-GET
  if (
    req.method !== 'GET' ||
    (url.protocol !== 'https:' && url.protocol !== 'http:') ||
    url.hostname.includes('script.google.com') ||
    url.hostname.includes('googleusercontent.com')
  ) {
    return;
  }

  // Recursos estáticos del mismo origen: network-first con respaldo en cache
  if (url.origin === self.location.origin) {
    const isSharedNav = req.mode === 'navigate' && url.searchParams.get('shared') === '1';
    event.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.status === 200 && res.type === 'basic' && !isSharedNav) {
            const copy = res.clone();
            caches.open(CACHE_STATIC).then((c) => c.put(req, copy));
          }
          return res;
        })
        .catch(() =>
          caches.match(req).then((r) => {
            if (r) return r;
            if (req.mode === 'navigate') return caches.match('./index.html');
            return Response.error();
          })
        )
    );
  }
});
