/* THERMODRAIN Quotation Builder: offline support for the installed app.
   - The page itself: network first, so a new version on the site is used as soon as there is a
     connection; the saved copy is used when offline.
   - Logos, icons and the libraries it loads (Excel, PDF reading, fonts): saved after first use and
     served from the saved copy, refreshed in the background.
   - Google sign-in and Google Drive are never cached. */
const VERSION = 'td-app-v1';
const SHELL = ['./', './index.html', './manifest.webmanifest', './logos/thermodrain-logo.png', './logos/thermoset-logo.png',
  './icons/icon-192.png', './icons/icon-512.png', './icons/icon-maskable-512.png', './icons/apple-touch-icon.png', './icons/favicon-32.png'];
const LIBS = ['https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js'];
const CACHEABLE_HOSTS = ['cdn.jsdelivr.net', 'cdnjs.cloudflare.com', 'fonts.googleapis.com', 'fonts.gstatic.com'];

self.addEventListener('install', event => {
  event.waitUntil((async () => {
    const cache = await caches.open(VERSION);
    await cache.addAll(SHELL);
    // the Excel library is needed to download a quotation offline; don't fail the install without it
    await Promise.all(LIBS.map(u => cache.add(new Request(u, { mode: 'cors' })).catch(() => {})));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', event => {
  event.waitUntil((async () => {
    for (const k of await caches.keys()) if (k !== VERSION) await caches.delete(k);
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  const sameOrigin = url.origin === self.location.origin;
  if (req.mode === 'navigate' || (sameOrigin && /(^|\/)(index\.html)?$/.test(url.pathname))) {
    event.respondWith(networkFirst(req));
  } else if (sameOrigin || CACHEABLE_HOSTS.includes(url.hostname)) {
    event.respondWith(cacheFirst(req, event));
  }
  // everything else (Google sign-in, Google Drive) goes straight to the network
});

async function networkFirst(req) {
  const cache = await caches.open(VERSION);
  try {
    const res = await fetch(req);
    if (res.ok) cache.put('./index.html', res.clone());
    return res;
  } catch (e) {
    return (await cache.match('./index.html')) || (await cache.match('./')) || Response.error();
  }
}

async function cacheFirst(req, event) {
  const cache = await caches.open(VERSION);
  const hit = await cache.match(req, { ignoreVary: true });
  const refresh = fetch(req).then(res => { if (res.ok || res.type === 'opaque') cache.put(req, res.clone()); return res; }).catch(() => null);
  if (hit) { event.waitUntil(refresh); return hit; }
  return (await refresh) || Response.error();
}
