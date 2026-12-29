/* Jerera Fuel Station — dedicated Service Worker (cache-first app shell) */
const CACHE = 'jerera-fuel-v3.6';
const SHELL = ['./', './index.html'];
const INDEX_URL = new URL('./index.html', self.registration ? self.registration.scope : self.location.href).href;
const ROOT_URL = new URL('./', self.registration ? self.registration.scope : self.location.href).href;

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE)
      .then(cache => cache.addAll(SHELL))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(
        keys
          .filter(key => key.indexOf('jerera-fuel-') === 0 && key !== CACHE)
          .map(key => caches.delete(key))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', event => {
  const request = event.request;
  if (request.method !== 'GET') return;

  let url;
  try {
    url = new URL(request.url);
  } catch (e) {
    return;
  }

  // Never cache cross-origin traffic (Google Apps Script sync, etc.).
  if (url.origin !== self.location.origin) return;

  // Same-origin GET + navigations: cache-first with background revalidation.
  const isNavigation = request.mode === 'navigate';

  const revalidate = () => {
    const networkRequest = isNavigation ? new Request(INDEX_URL, { cache: 'no-store' }) : new Request(request, { cache: 'no-store' });
    return fetch(networkRequest)
      .then(response => {
        if (response && response.status === 200 && response.type === 'basic') {
          const copy = response.clone();
          return caches.open(CACHE).then(cache => {
            const puts = [cache.put(request, copy.clone())];
            if (isNavigation) puts.push(cache.put(INDEX_URL, copy));
            return Promise.all(puts).then(() => response);
          });
        }
        return response;
      })
      .catch(() => {});
  };

  // Start background revalidation immediately and keep the worker alive for it.
  const network = revalidate();
  event.waitUntil(network.catch(() => {}));

  event.respondWith(
    caches.match(request, { ignoreSearch: true })
      .then(cached => {
        if (cached) return cached;
        if (isNavigation) {
          return caches.match(INDEX_URL)
            .then(fallback => fallback || caches.match(ROOT_URL))
            .then(fallback => fallback || network.then(response => response || fetch(request)));
        }
        return network.then(response => response || fetch(request));
      })
      .catch(() => caches.match(INDEX_URL).then(r => r || caches.match(ROOT_URL)))
  );
});
