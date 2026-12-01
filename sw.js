/* Igikoni service worker
   - The app page: try the internet first (so updates arrive), use the saved copy when offline or slow.
   - Icons and fonts: use the saved copy.
   - Gemini and Google Sheet calls are never saved. */
const VERSION = "igikoni-1.3";
const SHELL = ["./", "./index.html", "./manifest.webmanifest", "./icon-192.png", "./icon-512.png", "./icon-maskable-512.png", "./apple-touch-icon.png"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(
    caches.keys().then(keys => Promise.all(keys.filter(k => k.startsWith("igikoni-") && k !== VERSION).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

function fromNetworkFirst(req) {
  return caches.open(VERSION).then(cache => {
    const net = fetch(req).then(res => {
      if (res && res.ok) cache.put("./index.html", res.clone());
      return res;
    });
    const slow = new Promise(resolve => setTimeout(resolve, 4000));   // slow mobile data: show the saved copy
    return Promise.race([net.catch(() => null), slow]).then(res =>
      res || cache.match("./index.html").then(hit => hit || net)
    );
  });
}
function fromCacheFirst(req) {
  return caches.open(VERSION).then(cache => cache.match(req).then(hit => hit || fetch(req).then(res => {
    if (res && (res.ok || res.type === "opaque")) cache.put(req, res.clone());
    return res;
  })));
}

self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.hostname.endsWith("googleapis.com") && url.hostname !== "fonts.googleapis.com") return;   // Gemini
  if (url.hostname.startsWith("script.google")) return;                                           // Google Sheet
  if (req.mode === "navigate" && url.origin === location.origin) { e.respondWith(fromNetworkFirst(req)); return; }
  if (url.origin === location.origin || url.hostname === "fonts.googleapis.com" || url.hostname === "fonts.gstatic.com") {
    e.respondWith(fromCacheFirst(req));
  }
});
