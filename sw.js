/* Offline cache for the app's own files. No data is sent anywhere. */
const CACHE = 'takeover-v1.4.1';
const FILES = ['./', 'index.html', 'app.js', 'vendor/jszip.min.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
// Use the saved copy when there is one. If the phone has cleared the saved copy, fetch from the
// network and save it again, so the app never gets stuck on an error page.
async function fromNetwork(req, cacheKey) {
  const res = await fetch(req);
  if (res && res.ok && res.type === 'basic') {
    const copy = res.clone();
    caches.open(CACHE).then(c => c.put(cacheKey || req, copy)).catch(() => {});
  }
  return res;
}
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const url = new URL(e.request.url);
  if (url.origin !== location.origin) return;
  if (e.request.mode === 'navigate') {
    e.respondWith((async () => {
      const hit = await caches.match(e.request, { ignoreSearch: true }) || await caches.match('index.html');
      if (hit) return hit;
      try { return await fromNetwork(e.request, 'index.html'); }
      catch (err) { return new Response('<!DOCTYPE html><meta name="viewport" content="width=device-width"><body style="font:18px sans-serif;padding:20px"><h2>No signal</h2><p>The phone cleared the app\'s saved files. Open the app once with signal to get them back.</p></body>', { headers: { 'Content-Type': 'text/html' } }); }
    })());
    return;
  }
  e.respondWith((async () => {
    const hit = await caches.match(e.request, { ignoreSearch: true });
    if (hit) return hit;
    return fromNetwork(e.request);
  })());
});
