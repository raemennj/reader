/* Network-first, scoped to the reader. Offline fallback is limited to successfully fetched public reader resources. */
const CACHE = "aa-study-reader-v14";
const PREFIX = "aa-study-reader-";
const ROOT = self.registration.scope;
const SHELL = ["./","index.html","app.css","v2.css?v=precise-highlights","reading-room.css?v=section-nav","highlight-cards.css?v=glossary2","library-tools.css?v=edge","phrase-search.js?v=1","god-reflections-data.js?v=1","grace-opportunity-destiny.js?v=1","grace-opportunity-destiny.css?v=1","app.js?v=god-companion","source-adapters.js?v=chapter-openings","reading-books.js?v=section-nav","source-correction-data.js","source-corrections.js","curated-glossary.json","higher-power-passages.js?v=2","v2.js?v=precise-highlights","study-lens.js?v=colors","study-map.json?v=colors","reading-room.js?v=tools","highlight-cards.js?v=god-companion","meeting-readings.js?v=section-nav","manifest.webmanifest","icons/icon-192.png","icons/icon-512.png","icons/apple-touch-icon.png","favicon.ico"];
self.addEventListener("install", event => {
  event.waitUntil(caches.open(CACHE).then(cache => Promise.allSettled(SHELL.map(path => cache.add(new Request(new URL(path, ROOT), {cache:"reload"}))))));
});
self.addEventListener("activate", event => {
  event.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(key => key.startsWith(PREFIX) && key !== CACHE).map(key => caches.delete(key)))));
});
self.addEventListener("fetch", event => {
  const req = event.request;
  if (req.method !== "GET" || !req.url.startsWith(ROOT) || req.headers.has("range")) return;
  const url = new URL(req.url);
  if (req.mode !== "navigate" && !/\.(?:html|css|js|json|webmanifest|png|svg|ico)$/i.test(url.pathname)) return;
  event.respondWith((async () => {
    try {
      const response = await fetch(req);
      if (response.ok && response.type === "basic") {
        try { const cache = await caches.open(CACHE); await cache.put(req, response.clone()); } catch (_) {}
      }
      return response;
    } catch (error) {
      const cache = await caches.open(CACHE);
      const stored = await cache.match(req);
      if (stored) return stored;
      if (req.mode === "navigate" && [new URL("./",ROOT).pathname,new URL("index.html",ROOT).pathname].includes(url.pathname)) {
        const shell = await cache.match(new URL("./",ROOT).href);
        if (shell) return shell;
      }
      return Response.error();
    }
  })());
});
