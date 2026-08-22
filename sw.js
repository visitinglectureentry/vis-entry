// Minimal service worker. Its only job is to exist (Chrome/Android
// requires a registered service worker with a fetch handler before it
// will treat a site as installable) — it does not cache anything, so the
// app always loads fresh from the network like a normal page.
self.addEventListener('install', function (e) { self.skipWaiting(); });
self.addEventListener('activate', function (e) { self.clients.claim(); });
self.addEventListener('fetch', function (e) {
  e.respondWith(fetch(e.request));
});
