const CACHE_NAME = "nica-pwa-static-v3";
const STATIC_ASSETS = [
  "/static/style.css",
  "/static/nica-logo.webp",
  "/static/icons/nica-192.png",
  "/static/icons/nica-512.png",
  "/static/icons/apple-touch-icon.png"
];
self.addEventListener("install", event => {
  event.waitUntil(caches.open(CACHE_NAME).then(cache => cache.addAll(STATIC_ASSETS)));
  self.skipWaiting();
});
self.addEventListener("activate", event => {
  event.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(key => key.startsWith("nica-pwa-") && key !== CACHE_NAME).map(key => caches.delete(key)))));
  self.clients.claim();
});
// Do not cache HTML, authentication, attendance, student records or uploaded files.
self.addEventListener("fetch", event => {
  const url = new URL(event.request.url);
  if (event.request.method !== "GET" || url.origin !== self.location.origin || !url.pathname.startsWith("/static/")) return;
  event.respondWith(caches.match(event.request).then(cached => cached || fetch(event.request)));
});
