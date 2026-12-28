/*
 * AkuratXML Service Worker
 * - Precache app shell, SheetJS, manifest, metadata, logo and PWA icons.
 * - HTML / metadata: network-first with cache fallback (fresh versions when online).
 * - Other same-origin assets: cache-first from the versioned cache.
 * - Cache name follows app-meta.json version + build supplied by app.js at registration
 *   (`service-worker.js?v=<version>-<build>`), so it survives SW restarts and updates
 *   never stay stale.
 */
'use strict';

var CACHE_PREFIX = 'akuratxml-';
var VERSION_TOKEN = '';
try {
  VERSION_TOKEN = new URL(self.location.href).searchParams.get('v') || '';
} catch (error) {
  VERSION_TOKEN = '';
}
var CACHE_NAME = CACHE_PREFIX + (VERSION_TOKEN || 'boot');
var PRECACHE = [
  './',
  './index.html',
  './manifest.webmanifest',
  './app-meta.json',
  './css/styles.css',
  './js/core.js',
  './js/default-accounts.js',
  './js/storage.js',
  './js/history.js',
  './js/history-worker.js',
  './js/worker.js',
  './js/app.js',
  './vendor/xlsx.full.min.js',
  './assets/logo.svg',
  './assets/icon-maskable.svg',
  './favicon.svg',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-maskable-192.png',
  './icons/icon-maskable-512.png',
  './icons/apple-touch-icon.png'
];

async function readAppMeta() {
  try {
    var response = await fetch('./app-meta.json', { cache: 'no-store' });
    if (!response.ok) return null;
    return await response.json();
  } catch (error) {
    return null;
  }
}

self.addEventListener('install', function (event) {
  event.waitUntil((async function () {
    if (!VERSION_TOKEN) {
      var meta = await readAppMeta();
      if (meta) {
        CACHE_NAME = CACHE_PREFIX + String(meta.version || '1.0.0') + '-' + String(meta.build || '0');
      }
    }
    var cache = await caches.open(CACHE_NAME);
    await cache.addAll(PRECACHE.map(function (url) { return new Request(url, { cache: 'reload' }); }));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', function (event) {
  event.waitUntil((async function () {
    var keys = await caches.keys();
    await Promise.all(keys.map(function (key) {
      if (key.indexOf(CACHE_PREFIX) === 0 && key !== CACHE_NAME) return caches.delete(key);
      return Promise.resolve();
    }));
    if (self.registration.navigationPreload) {
      try { await self.registration.navigationPreload.disable(); } catch (error) { /* ignore */ }
    }
    await self.clients.claim();
  })());
});

async function putInCache(request, response) {
  if (!response || !response.ok || response.type === 'opaque') return;
  try {
    var cache = await caches.open(CACHE_NAME);
    await cache.put(request, response.clone());
  } catch (error) {
    // Ignore cache write errors (quota / partial responses).
  }
}

async function networkFirst(request, fallbackUrl) {
  try {
    var response = await fetch(request);
    if (response && response.ok) await putInCache(request, response);
    return response;
  } catch (error) {
    var cache = await caches.open(CACHE_NAME);
    var cached = await cache.match(request, { ignoreSearch: true });
    if (cached) return cached;
    if (fallbackUrl) {
      var fallback = await cache.match(fallbackUrl, { ignoreSearch: true });
      if (fallback) return fallback;
    }
    if (request.mode === 'navigate') {
      var shell = await cache.match('./index.html', { ignoreSearch: true }) || await cache.match('./', { ignoreSearch: true });
      if (shell) return shell;
    }
    throw error;
  }
}

async function cacheFirst(request) {
  var cache = await caches.open(CACHE_NAME);
  var cached = await cache.match(request, { ignoreSearch: true });
  if (cached) return cached;
  var response = await fetch(request);
  if (response && response.ok) await putInCache(request, response);
  return response;
}

self.addEventListener('fetch', function (event) {
  var request = event.request;
  if (request.method !== 'GET') return;
  var url;
  try { url = new URL(request.url); } catch (error) { return; }
  if (url.origin !== self.location.origin) return;
  if (url.pathname.indexOf('/.git') !== -1 || url.pathname.indexOf('/.omgithub') !== -1) return;

  if (request.mode === 'navigate' || (request.headers.get('accept') || '').indexOf('text/html') !== -1) {
    event.respondWith(networkFirst(request, './index.html'));
    return;
  }
  if (/\/app-meta\.json$/.test(url.pathname)) {
    event.respondWith(networkFirst(request));
    return;
  }
  if (/\/service-worker\.js$/.test(url.pathname)) return;
  event.respondWith(cacheFirst(request));
});

self.addEventListener('message', function (event) {
  var data = event.data || {};
  if (data.type === 'SKIP_WAITING') self.skipWaiting();
  if (data.type === 'GET_CACHE_NAME' && event.source) {
    event.source.postMessage({ type: 'CACHE_NAME', cacheName: CACHE_NAME });
  }
});
