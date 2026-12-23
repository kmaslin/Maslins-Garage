// Maslin's Garage offline support.
// Keeps a copy of the app on the phone so it opens with no signal. Data still comes from the
// Google Sheet; requests to it are never cached here (the app keeps its own copy and queue).
const CACHE = 'garage-v2';   // v2: parts.json is no longer cached (each check added a copy)
const SHELL = ['./', 'index.html', 'logo.png', 'icon.png', 'icon-512.png', 'manifest.json'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET') return;
  if (/script\.google(usercontent)?\.com$/.test(url.hostname)) return; // live data: never cached here
  if (url.origin === location.origin && /parts\.json$/.test(url.pathname)) return; // weekly parts file: always fresh, never cached

  // The app page: try the network first so updates arrive, fall back to the saved copy offline.
  if (req.mode === 'navigate' || (url.origin === location.origin && /\/(index\.html)?$/.test(url.pathname))) {
    e.respondWith(fetch(req).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put('index.html', copy)); }
      return res;
    }).catch(() => caches.match('index.html')));
    return;
  }

  // Images, manifest and fonts: use the saved copy, refresh it in the background.
  if ((url.origin === location.origin && /\.(png|jpg|webp|svg|ico|json)$/.test(url.pathname)) || /fonts\.(googleapis|gstatic)\.com$/.test(url.hostname)) {
    e.respondWith(caches.match(req).then(hit => {
      const net = fetch(req).then(res => {
        if (res.ok || res.type === 'opaque') { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
        return res;
      }).catch(() => hit);
      return hit || net;
    }));
  }
});
