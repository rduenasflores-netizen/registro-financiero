const CACHE_NAME = "rf-cache-v3";

const FILES_TO_CACHE = [
  "/",
  "/index.html",
  "/styles.css",
  "/app.js",
  "/manifest.json",
  "/favicon.ico"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(FILES_TO_CACHE))
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys.map((key) => {
          if (key !== CACHE_NAME) {
            return caches.delete(key);
          }
        })
      )
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const url = new URL(event.request.url);

  event.respondWith(
    fetch(event.request).catch(async () => {
      // Si es navegación a una página HTML, devolver index.html del caché
      if (event.request.mode === "navigate") {
        const cachedPage = await caches.match("/index.html");
        if (cachedPage) return cachedPage;
      }

      // Para recursos normales, buscar exacto en caché
      const cached = await caches.match(event.request);
      if (cached) return cached;

      // Último intento: buscar por pathname sin querystring
      const cachedByPath = await caches.match(url.pathname);
      if (cachedByPath) return cachedByPath;

      // Fallback final para no romper con "Response undefined"
      return new Response("Offline", {
        status: 503,
        statusText: "Offline"
      });
    })
  );
});