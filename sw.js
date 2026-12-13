/* FHK GL Checklist — offline helper.
   Pages: network first, saved copy when offline. Files: saved copy first, refreshed in the background.
   Requests to the office script (script.google.com) and other sites are never cached. */
const CACHE = 'fhk-v1';
const SHELL = ['./', 'index.html', 'admin.html', 'schedule.js', 'manifest.webmanifest', 'admin.webmanifest',
  'assets/fhk-logo.svg', 'assets/fhk-icon.svg', 'assets/app/icon-192.png', 'assets/app/admin-192.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;
  if (req.mode === 'navigate') {
    e.respondWith(fetch(req).then(res => {
      const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); return res;
    }).catch(() => caches.match(req, { ignoreSearch: true }).then(r => r || caches.match(url.pathname.endsWith('admin.html') ? 'admin.html' : 'index.html'))));
    return;
  }
  e.respondWith(caches.match(req).then(hit => {
    const net = fetch(req).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
      return res;
    }).catch(() => hit);
    return hit || net;
  }));
});
