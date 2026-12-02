// Offline cache: app + glossary data are served from the device; updates are fetched in the background.
const VERSION = 'bg-v1';
const SHELL = ['./', 'index.html', 'manifest.webmanifest', 'icon.svg', 'icon-180.png', 'icon-512.png'];
const DATA = ['data/glossary.enc', 'data/glossary.json'];
self.addEventListener('install', ev => {
  ev.waitUntil((async () => {
    const c = await caches.open(VERSION);
    await c.addAll(SHELL);
    for (const u of DATA) { try { const r = await fetch(u, {cache: 'no-store'}); if (r.ok) await c.put(u, r); } catch (e) {} }
    self.skipWaiting();
  })());
});
self.addEventListener('activate', ev => {
  ev.waitUntil((async () => {
    for (const k of await caches.keys()) if (k !== VERSION) await caches.delete(k);
    await self.clients.claim();
  })());
});
self.addEventListener('fetch', ev => {
  const req = ev.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  ev.respondWith((async () => {
    const c = await caches.open(VERSION);
    const key = new URL(req.url).pathname.endsWith('/') ? './' : req.url;
    if (req.cache === 'no-store') {            // explicit update check: go to network, refresh cache
      try { const r = await fetch(req); if (r.ok) await c.put(key, r.clone()); return r; }
      catch (e) { return (await c.match(key, {ignoreSearch: true})) || Response.error(); }
    }
    const hit = await c.match(key, {ignoreSearch: true});
    const net = fetch(req).then(r => { if (r.ok) c.put(key, r.clone()); return r; }).catch(() => null);
    if (hit) { ev.waitUntil(net); return hit; }  // cache first, refresh in background
    return (await net) || new Response('Offline', {status: 503});
  })());
});
