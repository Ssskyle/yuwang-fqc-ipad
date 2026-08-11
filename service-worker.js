const CACHE_NAME = "yuwang-fqc-pwa-2026.08.11.2";
const APP_SHELL = [
  "./", "./index.html", "./styles.css", "./db.js", "./xlsx-export.js", "./app.js",
  "./manifest.webmanifest", "./assets/icon-192.png", "./assets/icon-512.png",
  "./vendor/jszip.min.js", "./vendor/lucide.min.js"
];

self.addEventListener("install", event => {
  event.waitUntil(caches.open(CACHE_NAME).then(cache => cache.addAll(APP_SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener("activate", event => {
  event.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(key => key !== CACHE_NAME).map(key => caches.delete(key)))).then(() => self.clients.claim()));
});

self.addEventListener("fetch", event => {
  if (event.request.method !== "GET" || new URL(event.request.url).origin !== self.location.origin) return;
  event.respondWith(caches.match(event.request).then(cached => cached || fetch(event.request).then(response => {
    if (response.ok) caches.open(CACHE_NAME).then(cache => cache.put(event.request, response.clone()));
    return response;
  }).catch(() => caches.match("./index.html"))));
});
