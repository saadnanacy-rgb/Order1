const CACHE_NAME = "excel-ocr-sorter-v5";
const TESS_VER = "5.1.1";

const APP_ASSETS = ["./", "./index.html", "./styles.css", "./app.js", "./manifest.json", "./icons/icon-192.png", "./icons/icon-512.png"];

const EXTERNAL_ASSETS = [
  "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",
  `https://cdn.jsdelivr.net/npm/tesseract.js@${TESS_VER}/dist/tesseract.min.js`,
  `https://cdn.jsdelivr.net/npm/tesseract.js@${TESS_VER}/dist/worker.min.js`,
  `https://cdn.jsdelivr.net/npm/tesseract.js-core@${TESS_VER}/tesseract-core-simd-lstm.wasm.js`,
  `https://cdn.jsdelivr.net/npm/tesseract.js-core@${TESS_VER}/tesseract-core-lstm.wasm.js`,
  "https://tessdata.projectnaptha.com/4.0.0/ara.traineddata.gz",
  "https://tessdata.projectnaptha.com/4.0.0/eng.traineddata.gz"
];

self.addEventListener("install", (event) => {
  event.waitUntil(caches.open(CACHE_NAME).then((cache) => cache.addAll(APP_ASSETS)).then(() => self.skipWaiting()));
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;
  const sameOrigin = new URL(req.url).origin === self.location.origin;

  if (sameOrigin) {
    // ملفات التطبيق: الشبكة أولاً (لوصول التحديثات) ثم الكاش عند انقطاع النت
    event.respondWith(
      fetch(req).then((res) => {
        if (res && res.status === 200) {
          const copy = res.clone();
          event.waitUntil(caches.open(CACHE_NAME).then((c) => c.put(req, copy)));
        }
        return res;
      }).catch(() => caches.match(req, { ignoreSearch: true }).then((r) => r || caches.match("./index.html")))
    );
    return;
  }

  // المكتبات الخارجية: الكاش أولاً
  event.respondWith(
    caches.match(req).then((cached) => cached || fetch(req).then((res) => {
      if (res && (res.status === 200 || res.type === "opaque")) {
        const copy = res.clone();
        event.waitUntil(caches.open(CACHE_NAME).then((c) => c.put(req, copy)));
      }
      return res;
    }))
  );
});

self.addEventListener("message", (event) => {
  if (event.data && event.data.type === "PRECACHE_OFFLINE") {
    event.waitUntil((async () => {
      const cache = await caches.open(CACHE_NAME);
      let successCount = 0;
      for (const url of EXTERNAL_ASSETS) {
        try {
          const existing = await cache.match(url);
          if (existing) { successCount++; continue; }
          const res = await fetch(url, { mode: "cors" });
          if (res.ok) { await cache.put(url, res); successCount++; }
        } catch (err) {}
      }
      const clients = await self.clients.matchAll();
      for (const client of clients) client.postMessage({ type: "PRECACHE_DONE", successCount, total: EXTERNAL_ASSETS.length });
    })());
  }
});
