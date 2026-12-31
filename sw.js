const CACHE_NAME = 'family-dashboard-v7';
const APP_SHELL = [
  './',
  './index.html',
  './manifest.json',
  './icon.svg',
  './icon-192.png',
  './icon-512.png',
  './apple-touch-icon.png'
];

const BYPASS_HOSTS = [
  'script.google.com',
  'script.googleusercontent.com',
  'api.open-meteo.com',
  'nutrislice.com'
];

function shouldBypass(request) {
  if (request.method !== 'GET') return true;
  try {
    const url = new URL(request.url);
    if (BYPASS_HOSTS.some(host => url.hostname === host || url.hostname.endsWith('.' + host))) {
      return true;
    }
  } catch (e) {
    // Fall back to substring check if URL parsing fails
  }
  return BYPASS_HOSTS.some(host => request.url.indexOf(host) !== -1);
}

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME).then(cache =>
      Promise.all(
        APP_SHELL.map(asset =>
          fetch(asset, { cache: 'reload' })
            .then(resp => {
              if (resp && resp.ok) return cache.put(asset, resp);
            })
            .catch(() => {})
        )
      )
    )
  );
  self.skipWaiting();
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys().then(keys =>
      Promise.all(
        keys
          .filter(key => key !== CACHE_NAME)
          .map(key => caches.delete(key))
      )
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', event => {
  const { request } = event;

  // Never cache POST requests or live API calls (Apps Script / Open-Meteo)
  if (shouldBypass(request)) {
    return;
  }

  // Network-first with no-cache for HTML so GitHub Pages deploys appear immediately on iOS/iPadOS
  if (request.mode === 'navigate' || request.destination === 'document') {
    event.respondWith(
      fetch(request.url, { cache: 'no-cache' })
        .then(response => {
          if (response && response.ok) {
            const clone = response.clone();
            caches.open(CACHE_NAME).then(cache => cache.put('./index.html', clone));
          }
          return response;
        })
        .catch(() => caches.match('./index.html'))
    );
    return;
  }

  // Cache-first for static app shell assets
  event.respondWith(
    caches.match(request).then(cached => cached || fetch(request))
  );
});