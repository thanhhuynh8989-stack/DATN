// sw.js - service worker tối thiểu để trình duyệt cho phép cài đặt web app.
// Chưa cache gì cả, mọi request vẫn đi thẳng ra mạng như bình thường.

self.addEventListener('install', () => self.skipWaiting());

self.addEventListener('activate', (event) => {
  event.waitUntil(self.clients.claim());
});

self.addEventListener('fetch', () => {
  // Không can thiệp. Có thể thêm cache offline sau nếu cần.
});
