/* Service worker: la pagina si apre anche senza rete; i dati (API) non vengono mai salvati qui. */
var NOME = 'tecnici-fisg-v1';
var FILE = ['./', 'index.html', 'style.css', 'app.js', 'config.js', 'manifest.webmanifest', 'icone/icona-192.png'];

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(NOME).then(function (c) { return c.addAll(FILE); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (k) {
    return Promise.all(k.filter(function (n) { return n !== NOME; }).map(function (n) { return caches.delete(n); }));
  }).then(function () { return self.clients.claim(); }));
});
/* prima la rete (così gli aggiornamenti arrivano subito), se manca la rete usa la copia salvata */
self.addEventListener('fetch', function (e) {
  var r = e.request;
  if (r.method !== 'GET' || new URL(r.url).origin !== self.location.origin) return;
  e.respondWith(fetch(r).then(function (res) {
    if (res && res.ok) { var copia = res.clone(); caches.open(NOME).then(function (c) { c.put(r, copia); }); }
    return res;
  }).catch(function () { return caches.match(r).then(function (m) { return m || caches.match('index.html'); }); }));
});
