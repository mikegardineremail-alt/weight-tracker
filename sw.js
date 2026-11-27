/* Weight Tracker service worker.
 * Caches the app shell only. Never caches API responses, especially
 * anything with a key= parameter or a Google Apps Script host.
 */
const CACHE = 'weight-tracker-shell-v2';
const SHELL = [
  './',
  './index.html',
  './manifest.json',
  './icon-192.png',
  './icon-512.png',
  './icon-1024.png',
  './apple-touch-icon.png',
  './favicon.png'
];

self.addEventListener('install', function (event) {
  event.waitUntil(caches.open(CACHE).then(function (cache) { return cache.addAll(SHELL); }));
  self.skipWaiting();
});

self.addEventListener('activate', function (event) {
  event.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(keys.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
    })
  );
  self.clients.claim();
});

function isApiRequest(url) {
  if (url.searchParams.has('key') || url.searchParams.has('callback')) return true;
  var h = url.hostname;
  if (/script\.google\.com$/.test(h) || /googleusercontent\.com$/.test(h) || h === 'script.google.com') return true;
  if (url.pathname === '/api' || url.pathname.indexOf('/api') === 0) return true;
  return false;
}

self.addEventListener('fetch', function (event) {
  var req = event.request;
  if (req.method !== 'GET') return;
  var url = new URL(req.url);
  if (isApiRequest(url)) {
    event.respondWith(fetch(req, { cache: 'no-store', credentials: 'omit' }));
    return;
  }
  if (url.origin !== self.location.origin) return;
  event.respondWith(
    caches.match(req).then(function (hit) {
      if (hit) return hit;
      return fetch(req).then(function (res) {
        if (res && res.ok && req.method === 'GET' && !url.searchParams.has('key')) {
          var copy = res.clone();
          caches.open(CACHE).then(function (cache) { cache.put(req, copy); });
        }
        return res;
      });
    })
  );
});
