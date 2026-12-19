// Raise the number whenever you change a file, so phones pick up the update.
const CACHE_NAME = "emekel-writer-02";

const FILES = [
  "./", "./index.html", "./styles.css", "./app.js", "./storage.js",
  "./docx-engine.js", "./docx-preservation.js", "./integrity.js", "./integrity-ui.js",
  "./manifest.json",
  "./vendor/mammoth.browser.min.js", "./vendor/docx.umd.js", "./vendor/jszip.min.js",
  "./icons/icon-192.png", "./icons/icon-512.png", "./icons/icon-maskable-512.png"
];

self.addEventListener("install", event => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => cache.addAll(FILES))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(
        keys.filter(key => key !== CACHE_NAME).map(key => caches.delete(key))
      ))
      .then(() => self.clients.claim())
  );
});

// Open instantly from cache, refresh the cache in the background.
self.addEventListener("fetch", event => {
  const request = event.request;

  if (request.method !== "GET" || new URL(request.url).origin !== location.origin) return;

  event.respondWith(
    caches.match(request, { ignoreSearch: true }).then(cached => {
      const refresh = fetch(request)
        .then(response => {
          if (response.ok) {
            const copy = response.clone();
            caches.open(CACHE_NAME).then(cache => cache.put(request, copy));
          }
          return response;
        })
        .catch(() => cached || caches.match("./index.html"));

      return cached || refresh;
    })
  );
});
