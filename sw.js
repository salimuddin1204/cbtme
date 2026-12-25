// Tanpa cache, supaya pembaruan aplikasi langsung terpakai
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  if (e.request.mode !== 'navigate') return;
  e.respondWith(fetch(e.request).catch(() => new Response('<meta charset="utf-8"><p>Tidak ada koneksi internet. Sambungkan lalu muat ulang.</p>',
    { headers: { 'Content-Type': 'text/html; charset=utf-8' } })));
});
