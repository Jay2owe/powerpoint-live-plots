// Keeps a copy of the viewer and Office's script library so the frame still
// opens when the computer is offline. Network first, cached copy as fallback.
const CACHE = "live-plots-v1";

self.addEventListener("install", event => {
  self.skipWaiting();
  event.waitUntil(caches.open(CACHE).then(cache => cache.addAll(["./", "./index.html", "./icon-32.png", "./icon-80.png"])));
});

self.addEventListener("activate", event => event.waitUntil(self.clients.claim()));

self.addEventListener("fetch", event => {
  const request = event.request;
  if (request.method !== "GET" || !/^https?:/.test(request.url)) return;
  event.respondWith(
    fetch(request).then(response => {
      if (response.ok || response.type === "opaque") {
        const copy = response.clone();
        caches.open(CACHE).then(cache => cache.put(request, copy));
      }
      return response;
    }).catch(() => caches.match(request, { ignoreSearch: true }).then(hit => hit || Response.error()))
  );
});
