const CACHE_NAME = "lincuna-pdf-v17";
const APP_SHELL = ["./", "./index.html", "./styles.css", "./pwa.css", "./editor.css", "./pdf-excel.css", "./app.js", "./signature.js", "./text-style.js", "./pdf-fonts.js", "./split-pdf.js", "./pdf-excel.js", "./table-extraction.js", "./document-tables.js", "./pdf-layout-excel.js", "./area-eraser.js", "./manifest.webmanifest", "./assets/lincuna-logo.png", "./assets/pwa-icon.svg"];

self.addEventListener("install", event => {
  event.waitUntil(caches.open(CACHE_NAME).then(cache => cache.addAll(APP_SHELL)));
  self.skipWaiting();
});
self.addEventListener("activate", event => {
  event.waitUntil(caches.keys().then(keys => Promise.all(keys
    .filter(key => key.startsWith("lincuna-pdf-") && key !== CACHE_NAME)
    .map(key => caches.delete(key)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", event => {
  if (event.request.method !== "GET") return;
  if (new URL(event.request.url).origin !== self.location.origin) return;
  event.respondWith(caches.open(CACHE_NAME).then(async cache => {
    const cached = await cache.match(event.request);
    return cached || fetch(event.request).catch(() => event.request.mode === "navigate"
      ? cache.match("./index.html")
      : Response.error());
  }));
});
