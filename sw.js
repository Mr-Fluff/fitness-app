// The app's own files are kept on the phone so it opens even with no signal; your data always comes from the Sheet.
const CACHE = "fitness-1797592084213";
const FILES = ["./", "index.html", "logic.js", "manifest.webmanifest", "icon-192.png", "icon-512.png", "fonts/fonts.css", "fonts/mona-sans.woff2"];
self.addEventListener("install", (e) => { e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES))); self.skipWaiting(); });
self.addEventListener("activate", (e) => { e.waitUntil(caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))); self.clients.claim(); });
self.addEventListener("fetch", (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== "GET" || url.origin !== location.origin) return;
  // Fresh when online, the kept copy when not.
  e.respondWith(fetch(e.request).then((res) => { const copy = res.clone(); caches.open(CACHE).then((c) => c.put(e.request, copy)); return res; }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
