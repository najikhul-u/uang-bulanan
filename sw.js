// index.html network-first (versi baru langsung tampil saat online), file lain cache-first; semua tetap jalan offline.
// Request ke luar origin (sinkron ke script.google.com / googleusercontent.com) dan selain GET tidak pernah disentuh.
const C = 'uang-bulanan-v11';
const FILES = ['./', 'index.html', 'manifest.webmanifest', 'icon.svg', 'apple-touch-icon.png', 'icon-192.png', 'icon-512.png'];
self.addEventListener('install', e => e.waitUntil(
  caches.open(C).then(c => c.addAll(FILES.map(f => new Request(f, {cache: 'reload'})))).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil((async () => {
  const old = (await caches.keys()).filter(k => k !== C);
  await Promise.all(old.map(k => caches.delete(k)));
  await self.clients.claim();
  // Halaman yang terbuka masih dari SW lama (cache-first): muat ulang sekali agar versi baru langsung tampil.
  if (old.length) for (const c of await self.clients.matchAll({type: 'window'})) c.navigate(c.url).catch(() => {});
})()));
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  if (req.mode === 'navigate' || req.url.endsWith('/index.html')) {
    e.respondWith(fetch(req.url, {cache: 'no-cache'})
      .then(r => { if (r.ok) { const copy = r.clone(); caches.open(C).then(c => c.put(req, copy)); } return r; })
      .catch(() => caches.match(req, {ignoreSearch: true}).then(r => r || caches.match('./'))));
    return;
  }
  e.respondWith(caches.match(req, {ignoreSearch: true}).then(r => r || fetch(req)));
});
