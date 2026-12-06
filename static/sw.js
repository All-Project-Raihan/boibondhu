/* বইবন্ধু service worker — static assets cached, pages network-first with an offline fallback.
   Pages are never served from cache while online, so private data is not shown to the wrong person. */
var VERSION = "boibondhu-v1.8.2";
var SHELL = ["/offline", "/static/style.css?v=2.1", "/static/app.js?v=2.1", "/static/icons/icon-192.png"];

self.addEventListener("install", function (e) {
  e.waitUntil(caches.open(VERSION).then(function (c) { return c.addAll(SHELL); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener("activate", function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== VERSION; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener("fetch", function (e) {
  var req = e.request, url = new URL(req.url);
  if (req.method !== "GET" || url.origin !== location.origin) return;
  if (url.pathname.indexOf("/static/") === 0) {           // static: cache-first, refresh in background
    e.respondWith(caches.match(req).then(function (hit) {
      var net = fetch(req).then(function (res) {
        if (res.ok) { var copy = res.clone(); caches.open(VERSION).then(function (c) { c.put(req, copy); }); }
        return res;
      }).catch(function () { return hit; });
      return hit || net;
    }));
    return;
  }
  if (req.mode === "navigate") {                          // pages: network only, offline page on failure
    e.respondWith(fetch(req).catch(function () { return caches.match("/offline"); }));
  }
});
