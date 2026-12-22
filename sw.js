/* BarStock PWA Service Worker — Offline-first shell + cached SheetJS */
const CACHE_VERSION = 'barstock-pwa-v14';
const CORE_SHELL = [
  './',
  './index.html',
  './styles.css',
  './app.js',
  './manifest.json',
];
const ICON_ASSETS = [
  './icons/icon.svg',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/apple-touch-icon.png',
];
const SHEETJS_URL = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';

self.addEventListener('install', (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE_VERSION);
    await cache.addAll(CORE_SHELL);
    await Promise.allSettled(ICON_ASSETS.map((url) => cache.add(url)));
    // Best-effort cache SheetJS so .xlsx upload/export work 100% offline after first load
    try {
      const resp = await fetch(SHEETJS_URL, { mode: 'cors', credentials: 'omit' });
      if (resp && resp.ok) await cache.put(SHEETJS_URL, resp);
    } catch {
      // Offline during install — SheetJS will be cached next time the app loads online
    }
    self.skipWaiting();
  })());
});

self.addEventListener('activate', (event) => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(
      keys
        .filter((k) => k.startsWith('barstock-pwa-') && k !== CACHE_VERSION)
        .map((k) => caches.delete(k))
    );
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  if (url.protocol !== 'http:' && url.protocol !== 'https:') return;

  // SheetJS CDN: cache-first so Excel works offline immediately
  if (url.href === SHEETJS_URL) {
    event.respondWith((async () => {
      const cache = await caches.open(CACHE_VERSION);
      const cached = await cache.match(req);
      if (cached) return cached;
      try {
        const resp = await fetch(req);
        if (resp && resp.ok) event.waitUntil(cache.put(req, resp.clone()));
        return resp;
      } catch {
        return new Response('', { status: 503, statusText: 'Offline' });
      }
    })());
    return;
  }

  // Same-origin app shell: network-first so updates arrive automatically, cache fallback when offline
  if (url.origin === self.location.origin) {
    event.respondWith((async () => {
      const cache = await caches.open(CACHE_VERSION);
      try {
        const resp = await fetch(req);
        if (resp && resp.ok) event.waitUntil(cache.put(req, resp.clone()));
        return resp;
      } catch {
        const cached = await cache.match(req);
        if (cached) return cached;
        if (req.mode === 'navigate') {
          const fallback = await cache.match('./index.html', { ignoreSearch: true });
          if (fallback) return fallback;
        }
        return new Response('Offline', { status: 503, statusText: 'Offline' });
      }
    })());
  }
});
