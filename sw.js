// Offline-werking: eerst het netwerk, bij geen verbinding de bewaarde versie.
const NAAM = 'kaartspel-v2';
const BESTANDEN = ['./', 'index.html', 'app.js', 'manifest.json', 'icon.svg',
  'decks/dek1.csv', 'decks/dek2.csv', 'decks/dek3.csv', 'decks/dek4.csv', 'decks/dek5.csv', 'decks/dek6.csv'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(NAAM).then(c => c.addAll(BESTANDEN)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== NAAM).map(n => caches.delete(n))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  e.respondWith(fetch(e.request).then(r => {
    const kopie = r.clone();
    caches.open(NAAM).then(c => c.put(e.request, kopie));
    return r;
  }).catch(() => caches.match(e.request)));
});
