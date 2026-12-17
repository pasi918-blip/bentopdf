/*
 * Service Worker für die installierbare Web-App (GitHub Pages).
 * Strategie: zuerst Netzwerk, bei fehlender Verbindung aus dem Cache.
 * So gibt es immer die neueste Version, und bereits geöffnete Seiten
 * (z. B. der PDF Editor unter /app/) funktionieren auch offline.
 */
const CACHE = 'pdf-editor-v2';
const PRECACHE = [
  './',
  './app/',
  './manifest.webmanifest',
  './images/icon-192.png',
  './images/icon-512.png',
  './images/pw-logo.svg',
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches
      .open(CACHE)
      .then((c) => c.addAll(PRECACHE).catch(() => undefined))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches
      .keys()
      .then((keys) =>
        Promise.all(
          keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))
        )
      )
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  event.respondWith(
    fetch(req)
      .then((res) => {
        if (res.ok && res.type === 'basic') {
          const copy = res.clone();
          caches
            .open(CACHE)
            .then((c) => c.put(req, copy))
            .catch(() => undefined);
        }
        return res;
      })
      .catch(() =>
        caches
          .match(req, { ignoreSearch: req.mode === 'navigate' })
          .then(
            (hit) =>
              hit ||
              (req.mode === 'navigate' ? caches.match('./app/') : undefined) ||
              Response.error()
          )
      )
  );
});
