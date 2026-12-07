const CACHE='th26he-v1';
const SHELL=['./','index.html','manifest.webmanifest','../icon-192.png','../icon-512.png','audio/phiphi.mp3','audio/kata.mp3','audio/andamanda.mp3','audio/oldtown.mp3','audio/bigbuddha.mp3','audio/siam.mp3','audio/iconsiam.mp3','audio/asiatique.mp3','audio/chatuchak.mp3','audio/thai.mp3'];
self.addEventListener('install',e=>e.waitUntil(caches.open(CACHE).then(c=>c.addAll(SHELL)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k.startsWith('th26he')&&k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{if(e.request.method!=='GET')return;e.respondWith(caches.match(e.request,{ignoreSearch:true}).then(h=>{const n=fetch(e.request).then(r=>{if(r&&r.ok){const c=r.clone();caches.open(CACHE).then(x=>x.put(e.request,c))}return r}).catch(()=>h);return h||n}))});
