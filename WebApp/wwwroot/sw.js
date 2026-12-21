// Service Worker gọn nhẹ hỗ trợ cài đặt PWA trên iOS Safari & Android Chrome
self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", event => event.waitUntil(self.clients.claim()));
self.addEventListener("fetch", event => {
    event.respondWith(fetch(event.request));
});

