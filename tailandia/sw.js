// Tailandia 2026 — offline cache. Shell: cache-first. payload.json: network-first, falls back to cache.
const CACHE = 'th26-v6';
const SHELL = ['./', 'index.html', 'manifest.webmanifest', 'apple-touch-icon.png', 'icon-192.png', 'icon-512.png', 'payload.json',
  'audio/palacio.mp3','audio/watpho.mp3','audio/watarun.mp3','audio/rio.mp3','audio/asiatique.mp3','audio/iconsiam.mp3','audio/sealife.mp3','audio/siam.mp3','audio/chinatown.mp3','audio/tsunami.mp3','audio/similan.mp3','audio/takuapa.mp3','audio/kata.mp3','audio/phiphi.mp3','audio/oldtown.mp3','audio/bigbuddha.mp3','audio/chatuchak.mp3','audio/andamanda.mp3'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET') return;
  if (url.origin === location.origin && url.pathname.endsWith('payload.json')) {
    e.respondWith(
      Promise.race([
        fetch(e.request, { cache: 'no-store' }).then(r => { if (!r.ok) throw 0; const copy = r.clone(); caches.open(CACHE).then(c => c.put('payload.json', copy)); return r; }),
        new Promise((_, rej) => setTimeout(() => rej(new Error('slow')), 5000))
      ]).catch(() => caches.match('payload.json').then(h => h || fetch(e.request)))
    );
    return;
  }
  if (url.origin === location.origin || url.hostname.endsWith('gstatic.com') || url.hostname.endsWith('googleapis.com')) {
    e.respondWith(
      caches.match(e.request, { ignoreSearch: true }).then(hit => {
        const net = fetch(e.request).then(r => { if (r && (r.ok || r.type === 'opaque')) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); } return r; }).catch(() => hit);
        return hit || net;
      })
    );
  }
});
