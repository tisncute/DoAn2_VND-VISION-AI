// Service Worker v2 hỗ trợ cài đặt PWA trên iOS Safari & Android Chrome
// Chỉ xử lý request GET; bỏ qua POST /Recognize/Frame để tránh lỗi FormData trên iOS WebKit / Zalo WebView
self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", event => event.waitUntil(self.clients.claim()));
self.addEventListener("fetch", event => {
    if (event.request.method !== "GET") return;
    event.respondWith(fetch(event.request));
});
