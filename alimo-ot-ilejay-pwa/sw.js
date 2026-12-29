const CACHE_VERSION = 'v17';
const CACHE_NAME = `alimo-ot-ilejay-${CACHE_VERSION}`;

// App shell + key imagery — precached so the site is browsable offline.
const PRECACHE_URLS = [
  './',
  'index.html',
  'css/site.css',
  'js/main.js',
  'js/beam.js',
  'js/symbol.js',
  'js/tool.js',
  'js/tower.js',
  'js/supabaseClient.js',
  'js/vendor/three.module.min.js',
  'assets/tower.jpg',
  'manifest.json',
  'assets/brand/statika-logo.svg',
  'assets/brand/statika-logo-white.svg',
  'assets/icons/icon.svg',
  'assets/icons/icon-192.png',
  'assets/icons/icon-512.png',
  'assets/icons/icon-maskable-512.png',
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(PRECACHE_URLS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys.filter((key) => key !== CACHE_NAME).map((key) => caches.delete(key))
      ))
      .then(() => self.clients.claim())
  );
});

// Pages: network first, so a new release shows up straight away; cache only when offline.
// Everything else: cache-first, falling back to network — and caching what the network returns
// so pages visited once (e.g. portfolio photos) work offline afterward too.
self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;

  // Admin is a fast-iterating internal tool with placeholder data — never
  // serve it from the cache, always go to the network.
  if (new URL(event.request.url).pathname.startsWith('/admin')) return;

  if (event.request.mode === 'navigate') {
    event.respondWith(fetch(event.request).catch(() => caches.match('index.html')));
    return;
  }

  event.respondWith(
    caches.match(event.request).then((cached) => {
      if (cached) return cached;

      return fetch(event.request)
        .then((response) => {
          if (!response || response.status !== 200 || response.type === 'opaque') {
            return response;
          }
          const responseClone = response.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, responseClone));
          return response;
        });
    })
  );
});
