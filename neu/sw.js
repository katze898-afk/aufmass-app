// Offline-Cache: App-Dateien liegen nach dem ersten Aufruf komplett auf dem Gerät.
const CACHE = 'aufmass-neu-v7';
const FILES = ['./', './index.html', './app.js', './style.css', './manifest.webmanifest', './icon.svg', './icon-192.png', './icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('aufmass-neu-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // Graph/Login nie cachen
  // Offline-Dateien nachladen, falls der Speicher geleert wurde (z. B. durch die bisherige App auf derselben Adresse)
  if (e.request.mode === 'navigate') e.waitUntil(caches.open(CACHE).then(async c => { if ((await c.keys()).length < FILES.length) await c.addAll(FILES); }).catch(() => {}));
  // Netz zuerst (Updates), bei Funkloch aus dem Cache
  e.respondWith(
    fetch(e.request, { cache: 'no-cache' }).then(r => { const cp = r.clone(); caches.open(CACHE).then(c => c.put(e.request, cp)); return r; })
      .catch(() => caches.open(CACHE).then(c => c.match(e.request, { ignoreSearch: true }).then(r => r || c.match('./index.html'))))
  );
});
