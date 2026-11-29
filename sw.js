/* BPCL EVCS Monitor Service Worker
 * - Never caches Google Apps Script API data (all users always get fresh live sheet data).
 * - Network-first for app shell pages so pushes to GitHub reach every user immediately.
 */
const SHELL_CACHE = 'evcs-shell-v1';
const SHELL_FILES = [
  './',
  './index.html',
  './dashboard.html',
  './manifest.webmanifest',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-maskable-512.png',
  './icons/apple-touch-icon.png'
];

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(SHELL_CACHE)
      .then(cache => cache.addAll(SHELL_FILES).catch(() => {}))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== SHELL_CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  // Never intercept or cache live Apps Script data or external CDNs
  if (url.origin !== self.location.origin) return;

  // Network-first (bypass HTTP browser cache with cache:'no-cache') so every user runs identical latest dashboard
  event.respondWith(
    fetch(new Request(req, { cache: 'no-cache' }))
      .then(res => {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(SHELL_CACHE).then(cache => cache.put(req, copy)).catch(() => {});
        }
        return res;
      })
      .catch(() => caches.match(req))
  );
});
