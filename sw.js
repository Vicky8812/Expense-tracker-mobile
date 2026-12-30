/* Expense Tracker — Offline Service Worker (v8)
 * Works safely on root domains and GitHub Pages subpaths (e.g. /expense-tracker/).
 */
'use strict';

const CACHE_VERSION = 'expense-tracker-v8.1';
const APP_CACHE = `${CACHE_VERSION}-app`;
const CDN_CACHE = `${CACHE_VERSION}-cdn`;

const CORE_FILES = [
  './',
  './index.html',
  './manifest.json',
  './icon-192.png',
  './icon-512.png',
  './icon-maskable-512.png'
];

const CDN_FILES = [
  'https://cdn.jsdelivr.net/npm/chart.js@4.4.7/dist/chart.umd.min.js',
  'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js'
];

const resolveScopeUrl = (relPath) => new URL(relPath, self.registration.scope).href;

async function cacheCoreAssets() {
  const cache = await caches.open(APP_CACHE);
  await Promise.all(
    CORE_FILES.map(async (rel) => {
      const url = resolveScopeUrl(rel);
      try {
        const res = await fetch(new Request(url, { cache: 'reload' }));
        if (res && res.ok) await cache.put(url, res);
      } catch (err) {
        // Ignore single transient error during background warm
        console.warn('[SW] Core cache skipped:', rel, err);
      }
    })
  );
  // Ensure at least index.html exists in cache
  const indexUrl = resolveScopeUrl('./index.html');
  if (!(await cache.match(indexUrl))) {
    await cache.add(new Request(indexUrl, { cache: 'reload' }));
  }
}

async function cacheCdnAssets() {
  const cache = await caches.open(CDN_CACHE);
  await Promise.allSettled(
    CDN_FILES.map(async (url) => {
      try {
        const res = await fetch(url, { mode: 'cors', cache: 'default' });
        if (res && (res.ok || res.type === 'opaque')) {
          await cache.put(url, res.clone());
        }
      } catch (err) {
        try {
          const opaque = await fetch(url, { mode: 'no-cors' });
          if (opaque && (opaque.ok || opaque.type === 'opaque')) {
            await cache.put(url, opaque.clone());
          }
        } catch (err2) {
          console.warn('[SW] CDN cache skipped:', url, err2);
        }
      }
    })
  );
}

self.addEventListener('install', (event) => {
  event.waitUntil(
    (async () => {
      await cacheCoreAssets();
      await cacheCdnAssets();
    })()
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    (async () => {
      const keys = await caches.keys();
      await Promise.all(
        keys
          .filter((k) => k.startsWith('expense-tracker-') && k !== APP_CACHE && k !== CDN_CACHE)
          .map((k) => caches.delete(k))
      );
      await self.clients.claim();
    })()
  );
});

async function getCacheStatus() {
  const appCache = await caches.open(APP_CACHE);
  const cdnCache = await caches.open(CDN_CACHE);
  const indexCached = Boolean(await appCache.match(resolveScopeUrl('./index.html')));
  const manifestCached = Boolean(await appCache.match(resolveScopeUrl('./manifest.json')));
  const chartCached = Boolean(await cdnCache.match(CDN_FILES[0]));
  const xlsxCached = Boolean(await cdnCache.match(CDN_FILES[1]));
  return {
    version: CACHE_VERSION,
    core: indexCached && manifestCached,
    chart: chartCached,
    xlsx: xlsxCached
  };
}

self.addEventListener('message', (event) => {
  const data = event.data || {};
  if (data.type === 'SKIP_WAITING') {
    self.skipWaiting();
    return;
  }
  if (data.type === 'GET_CACHE_STATUS' && event.ports && event.ports[0]) {
    event.waitUntil(
      getCacheStatus().then((status) => event.ports[0].postMessage(status))
    );
    return;
  }
  if (data.type === 'WARM_CACHE') {
    event.waitUntil(
      (async () => {
        await cacheCoreAssets();
        await cacheCdnAssets();
        if (event.ports && event.ports[0]) {
          event.ports[0].postMessage(await getCacheStatus());
        }
      })()
    );
  }
});

async function fetchWithTimeout(request, timeoutMs) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(request, { signal: controller.signal });
  } finally {
    clearTimeout(timer);
  }
}

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  if (url.protocol !== 'http:' && url.protocol !== 'https:') return;

  // 1. Pinned CDN libraries (Chart.js, SheetJS) -> Cache-First
  if (CDN_FILES.includes(req.url) || url.hostname === 'cdn.jsdelivr.net') {
    event.respondWith(
      (async () => {
        const cache = await caches.open(CDN_CACHE);
        const cached = await cache.match(req.url);
        if (cached) return cached;
        try {
          const res = await fetch(req);
          if (res && (res.ok || res.type === 'opaque')) {
            cache.put(req.url, res.clone());
          }
          return res;
        } catch (err) {
          return new Response('', { status: 503, statusText: 'Offline' });
        }
      })()
    );
    return;
  }

  // Only handle same-origin requests beyond CDN libs
  if (url.origin !== self.location.origin) return;

  // 2. Navigation requests (app launch, shortcuts, Android Share Target)
  if (req.mode === 'navigate') {
    const isShareLaunch =
      url.searchParams.has('text') ||
      url.searchParams.has('title') ||
      url.searchParams.has('url');
    const indexUrl = resolveScopeUrl('./index.html');

    if (isShareLaunch) {
      // Cache-first for Share Target so SMS opens instantaneously even offline,
      // and never store query strings containing private SMS text in Cache Storage.
      event.respondWith(
        (async () => {
          const cache = await caches.open(APP_CACHE);
          const cached = (await cache.match(indexUrl)) || (await cache.match(resolveScopeUrl('./')));
          if (cached) return cached;
          return fetch(indexUrl);
        })()
      );
      return;
    }

    // Normal navigation: fast network-first (2.8s timeout) -> cached index.html
    event.respondWith(
      (async () => {
        const cache = await caches.open(APP_CACHE);
        try {
          const fresh = await fetchWithTimeout(new Request(indexUrl, { cache: 'no-cache' }), 2800);
          if (fresh && fresh.ok) {
            cache.put(indexUrl, fresh.clone());
            return fresh;
          }
        } catch (err) {
          // Offline or slow connection — fall through to cache
        }
        return (
          (await cache.match(indexUrl)) ||
          (await cache.match(resolveScopeUrl('./'))) ||
          new Response('Offline — please reconnect once to finish setup.', {
            status: 503,
            headers: { 'Content-Type': 'text/plain; charset=utf-8' }
          })
        );
      })()
    );
    return;
  }

  // 3. Same-origin static assets (manifest.json, icons, etc.) -> Stale-While-Revalidate
  event.respondWith(
    (async () => {
      const cache = await caches.open(APP_CACHE);
      const cached = await cache.match(req.url);
      const networkPromise = fetch(req)
        .then((res) => {
          if (res && res.ok) {
            cache.put(req.url, res.clone());
          }
          return res;
        })
        .catch(() => null);

      if (cached) {
        event.waitUntil(networkPromise);
        return cached;
      }
      const netRes = await networkPromise;
      return netRes || new Response('', { status: 504, statusText: 'Offline' });
    })()
  );
});
