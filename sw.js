// Service worker: tiene in memoria i file dell'app così si apre subito.
// Le timbrature passano sempre dalla rete (servono il server e l'ora ufficiale).
const VERSIONE = 'presenze-gat-v1.2';
const FILE_APP = [
  './', './index.html', './app.js', './style.css', './config.js', './manifest.webmanifest',
  './lib/html5-qrcode.min.js', './icone/icona-192.png', './icone/icona-512.png', './icone/apple-touch-icon.png'
];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(VERSIONE).then((c) => c.addAll(FILE_APP)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((chiavi) => Promise.all(chiavi.filter((k) => k !== VERSIONE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// Prima la rete (così gli aggiornamenti arrivano subito), poi la copia in memoria se manca la connessione.
self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;
  e.respondWith(
    fetch(e.request)
      .then((r) => {
        const copia = r.clone();
        caches.open(VERSIONE).then((c) => c.put(e.request, copia));
        return r;
      })
      .catch(() => caches.match(e.request, { ignoreSearch: true }))
  );
});
