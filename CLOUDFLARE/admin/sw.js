// Minimal service worker: makes the app installable. It does not cache anything,
// so the app always loads fresh from the network.
self.addEventListener("install", function () { self.skipWaiting(); });
self.addEventListener("activate", function (e) { e.waitUntil(self.clients.claim()); });
self.addEventListener("fetch", function () {});