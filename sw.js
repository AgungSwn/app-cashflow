// Service worker sederhana: hanya agar aplikasi bisa di-install. Data selalu diambil langsung dari Google.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', () => {});
