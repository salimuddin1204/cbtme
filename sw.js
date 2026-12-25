// diperlukan agar aplikasi bisa dipasang; data selalu diambil dari internet (tanpa cache)
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', () => {});
