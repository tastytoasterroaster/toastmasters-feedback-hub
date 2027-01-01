const CACHE_NAME = "tm-feedback-hub-v8";
const NAV_TIMEOUT_MS = 3000;
const SHELL_ASSETS = [
  "./",
  "./index.html",
  "./styles.css",
  "./config.js",
  "./app.js",
  "./manifest.webmanifest",
  "./icon.svg",
  "./icon-192.png",
  "./icon-512.png"
];

self.addEventListener("install", event => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => cache.addAll(SHELL_ASSETS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", event => {
  const req = event.request;
  if (req.method !== "GET") return;

  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  // Navigation requests (including /?meeting=...&key=...): network-first with 3s timeout,
  // falling back immediately to cached ./index.html on dead/flaky venue Wi-Fi.
  if (req.mode === "navigate") {
    event.respondWith((async () => {
      const networkPromise = fetch(req).then(res => {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then(c => c.put("./index.html", copy));
        }
        return res;
      });
      try {
        return await Promise.race([
          networkPromise,
          new Promise((_, reject) => setTimeout(() => reject(new Error("nav-timeout")), NAV_TIMEOUT_MS))
        ]);
      } catch (_err) {
        const cached = await caches.match("./index.html");
        if (cached) {
          networkPromise.catch(() => {});
          return cached;
        }
        return networkPromise;
      }
    })());
    return;
  }

  // Same-origin static assets: stale-while-revalidate.
  event.respondWith(
    caches.match(req, { ignoreSearch: true }).then(cached => {
      const networkPromise = fetch(req).then(res => {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then(c => c.put(req, copy));
        }
        return res;
      }).catch(() => cached);
      return cached || networkPromise;
    })
  );
});
