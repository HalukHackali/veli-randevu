// Çevrimdışı çalışma: uygulama dosyalarını önbelleğe alır. Sürüm değişince CACHE adını artırın.
const CACHE = 'veli-randevu-v4';
const FILES = ['./', 'index.html', 'app.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png',
  'lib/xlsx.full.min.js', 'lib/pdfmake.min.js', 'lib/vfs_fonts.js'];
self.addEventListener('install', (e) => e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES)).then(() => self.skipWaiting())));
self.addEventListener('activate', (e) => e.waitUntil(caches.keys().then((ks) =>
  Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET') return;
  // Ağ öncelikli (güncelleme gelsin), ağ yoksa önbellek.
  // HTTP önbelleğini atla ki yeni sürüm hemen gelsin.
  e.respondWith(fetch(e.request.url, { cache: 'no-cache' }).then((r) => { const cp = r.clone(); caches.open(CACHE).then((c) => c.put(e.request, cp)); return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true })));
});
