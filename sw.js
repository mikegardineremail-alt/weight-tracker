/* Fitness Tracker service worker.
 * Caches the app shell for offline use only. Never caches API responses,
 * especially anything with a key= parameter or a Google Apps Script host.
 *
 * Updates: the page (index.html / "./") is fetched network-first so a new
 * version shows up on the next open; the new worker skips waiting, claims all
 * open pages and asks them to reload once so an already-open (stale) page
 * is replaced straight away.
 */
const CACHE = 'weight-tracker-shell-v40';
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
  event.waitUntil(
    caches.open(CACHE).then(function (cache) {
      // cache:'reload' bypasses the browser HTTP cache so we never store a stale page.
      return Promise.all(SHELL.map(function (u) {
        return fetch(new Request(u, { cache: 'reload' })).then(function (res) {
          if (res && res.ok) return cache.put(u, res);
        }).catch(function () {});
      }));
    })
  );
  self.skipWaiting();
});

self.addEventListener('activate', function (event) {
  event.waitUntil((async function () {
    const keys = await caches.keys();
    const hadOld = keys.some(function (k) { return k !== CACHE; });
    await Promise.all(keys.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
    await self.clients.claim();
    if (hadOld) {
      // Replace pages still showing an older version (pages from before this
      // worker have no update code of their own).
      const wins = await self.clients.matchAll({ type: 'window' });
      wins.forEach(function (w) { try { w.navigate(w.url); } catch (e) {} });
    }
  })());
});

function isApiRequest(url) {
  if (url.searchParams.has('key') || url.searchParams.has('callback')) return true;
  var h = url.hostname;
  if (/script\.google\.com$/.test(h) || /googleusercontent\.com$/.test(h) || h === 'script.google.com') return true;
  if (url.pathname === '/api' || url.pathname.indexOf('/api') === 0) return true;
  return false;
}

function isPage(req, url) {
  if (req.mode === 'navigate') return true;
  var p = url.pathname;
  return p.charAt(p.length - 1) === '/' || /\/index\.html$/.test(p);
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
  if (isPage(req, url)) {
    // network-first for the page itself
    event.respondWith(
      fetch(req, { cache: 'no-cache' }).then(function (res) {
        if (res && res.ok) {
          var copy = res.clone();
          caches.open(CACHE).then(function (cache) { cache.put('./index.html', copy); });
        }
        return res;
      }).catch(function () {
        return caches.match(req).then(function (hit) { return hit || caches.match('./index.html'); });
      })
    );
    return;
  }
  event.respondWith(
    caches.match(req).then(function (hit) {
      if (hit) return hit;
      return fetch(req).then(function (res) {
        if (res && res.ok && !url.searchParams.has('key')) {
          var copy = res.clone();
          caches.open(CACHE).then(function (cache) { cache.put(req, copy); });
        }
        return res;
      });
    })
  );
});
