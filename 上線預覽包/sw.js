// Service Worker for 活動組資料庫 (auto-stamped by build_db.py)
    const CACHE_NAME = "cl-activity-db-6e45d1f2";
    const PRECACHE_URLS = [
      "./",
      "./index.html",
      "./manifest.json",
      "./assets/app.b31cddda.css",
      "./assets/app.f0bafa23.js",
      "./assets/hero.jpg",
      "./assets/thumb.jpg",
      "./data/archives/manifest.json"
    ];

    self.addEventListener("install", (event) => {
      event.waitUntil(
        caches.open(CACHE_NAME).then((cache) => cache.addAll(PRECACHE_URLS)).then(() => self.skipWaiting())
      );
    });

    self.addEventListener("activate", (event) => {
      event.waitUntil(
        caches.keys().then((keys) =>
          Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
        ).then(() => self.clients.claim())
      );
    });

    self.addEventListener("fetch", (event) => {
      if (event.request.method !== "GET") return;
      const reqUrl = new URL(event.request.url);
      if (reqUrl.origin !== self.location.origin) return;
      const isImmutable = /\/assets\/(?:app\.[a-f0-9]{8}\.(?:css|js)|(?:hero|thumb)\.jpg)$|\/data\/archives\/\d{4}\.json$/.test(reqUrl.pathname);
      if (isImmutable) {
        event.respondWith(
          caches.match(event.request).then((cached) => {
            if (cached) return cached;
            return fetch(event.request).then((res) => {
              if (res && res.status === 200 && res.type === "basic") {
                const clone = res.clone();
                caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
              }
              return res;
            });
          })
        );
        return;
      }
      event.respondWith(
        fetch(event.request)
          .then((res) => {
            if (res && res.status === 200 && res.type === "basic") {
              const clone = res.clone();
              caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
            }
            return res;
          })
          .catch(() => caches.match(event.request).then((cached) => cached || caches.match("./index.html")))
      );
    });
    