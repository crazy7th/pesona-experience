const CACHE_NAME = "pesona-experience-v1";

const APP_FILES = [
  "./",
  "./welcome.html",
  "./portal.html",
  "./manifest.json",
  "./icons/icon-192.png",
  "./icons/icon-512.png"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      return cache.addAll(APP_FILES);
    })
  );

  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) => {
      return Promise.all(
        keys
          .filter((key) => key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      );
    })
  );

  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const request = event.request;

  // Jangan intercept request API atau request selain GET.
  if (request.method !== "GET") return;

  const url = new URL(request.url);

  // Jangan cache request ke domain lain, termasuk API eksternal.
  if (url.origin !== self.location.origin) return;

  // Navigasi halaman: coba jaringan dulu, fallback ke cache.
  if (request.mode === "navigate") {
    event.respondWith(
      fetch(request).catch(async () => {
        return (
          await caches.match(request) ||
          await caches.match("./welcome.html")
        );
      })
    );
    return;
  }

  // File statis: cache dulu, lalu jaringan.
  event.respondWith(
    caches.match(request).then((cached) => {
      return cached || fetch(request);
    })
  );
});