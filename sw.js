/**
 * Service worker for offline-capable PWA.
 * Caches app shell and third-party scripts so the PDF editor works offline after first load.
 */
const CACHE_NAME = 'pdf-editor-v1';
const BASE = '/free-pdf';

const APP_SHELL = [
  BASE + '/',
  BASE + '/index.html',
  BASE + '/css/styles.css',
  BASE + '/manifest.webmanifest',
  BASE + '/js/app.js',
  BASE + '/js/wallet-connect.bundle.js',
  BASE + '/js/pdf-handler.js',
  BASE + '/js/canvas-manager.js',
  BASE + '/js/export.js',
  BASE + '/js/signature-pad.js',
  BASE + '/js/email-templates.js',
  BASE + '/js/secure-storage.js',
  BASE + '/js/bulk-fill.js',
  BASE + '/js/signing-metadata.js',
  BASE + '/js/load-form-fields.js',
  BASE + '/js/toast.js',
  BASE + '/js/support-status.js',
  BASE + '/js/vendor/zkp2p-donate.js',
];

const CDN_URLS = [
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/fabric.js/5.3.1/fabric.min.js',
  'https://unpkg.com/pdf-lib@1.17.1/dist/pdf-lib.min.js',
  'https://unpkg.com/@pdf-lib/fontkit@1.1.1/dist/fontkit.umd.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js',
  'https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/ethers/6.9.0/ethers.umd.min.js',
  'https://cdn.jsdelivr.net/gh/keyneom/p2pago@main/docs/zkp2p-donate.js',
];

function isCdnUrl(url) {
  try {
    const u = new URL(url);
    return (
      u.hostname === 'cdnjs.cloudflare.com' ||
      u.hostname === 'unpkg.com' ||
      u.hostname === 'cdn.jsdelivr.net'
    );
  } catch {
    return false;
  }
}

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      const toCache = [...APP_SHELL];
      return Promise.allSettled(
        toCache.map((url) =>
          cache.add(url).catch(() => { /* ignore single failure */ })
        )
      ).then(() =>
        Promise.allSettled(
          CDN_URLS.map((url) =>
            fetch(url, { mode: 'cors' })
              .then((r) => (r.ok ? r : Promise.reject(new Error('not ok'))))
              .then((r) => cache.put(url, r.clone()).then(() => r))
              .catch(() => { /* ignore; will cache on first use */ })
          )
        )
      );
    })
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))
      )
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;

  const url = event.request.url;
  const sameOrigin =
    new URL(url).origin === self.location.origin;

  event.respondWith(
    (sameOrigin ? networkFirstSameOrigin : networkFirstCacheFallback)(event)
  );
});

function networkFirstSameOrigin(event) {
  return fetch(event.request)
    .then((res) => {
      const clone = res.clone();
      caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
      return res;
    })
    .catch(() => caches.match(event.request));
}

function networkFirstCacheFallback(event) {
  if (!isCdnUrl(event.request.url)) {
    return fetch(event.request);
  }
  return fetch(event.request)
    .then((res) => {
      if (!res.ok) throw new Error('not ok');
      const clone = res.clone();
      caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
      return res;
    })
    .catch(() => caches.match(event.request));
}
