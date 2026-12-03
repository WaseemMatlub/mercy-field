/* Mercy Appeal field app — background helper.
   1. Keeps the app on the phone so it opens with no signal.
   2. When the phone gets signal again, sends anything waiting (Android does this even if the app is closed). */
importScripts('queue.js');
const CACHE = 'ma-field-v2';
const SHELL = ['./', 'index.html', 'queue.js', 'config.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'logo.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

// App files: network first (so updates arrive), cached copy when there is no signal.
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;   // API calls go straight to the network
  e.respondWith(
    fetch(e.request).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); }
      return res;
    }).catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('index.html')))
  );
});

async function sendWaiting() {
  const result = await MAQueue.processQueue();
  const clients = await self.clients.matchAll();
  clients.forEach(c => c.postMessage({ type: 'queue-updated', result }));
  if (result && result.waiting > 0 && !result.stopped) throw new Error('still waiting');   // ask Android to try again later
}

self.addEventListener('sync', e => { if (e.tag === 'ma-upload') e.waitUntil(sendWaiting()); });
self.addEventListener('periodicsync', e => { if (e.tag === 'ma-upload') e.waitUntil(sendWaiting().catch(() => {})); });
self.addEventListener('message', e => { if (e.data === 'send-now') e.waitUntil(sendWaiting().catch(() => {})); });
