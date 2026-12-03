// שומר את קבצי האפליקציה בטלפון, כדי שתיפתח גם בלי קליטה.
const C = 'budget-v21';
const FILES = ['./', 'index.html', 'style.css', 'app.js', 'term.js', 'term.css', 'config.js', 'msal-browser.min.js', 'manifest.webmanifest', 'icon-192.png', 'apple-touch-icon.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(C).then(c => c.addAll(FILES))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== C).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // Graph והתחברות תמיד ישירות
  // קודם מהרשת (כדי לקבל עדכונים), ובלי קליטה מהעותק השמור
  e.respondWith(fetch(e.request).then(r => { const cp = r.clone(); caches.open(C).then(c => c.put(e.request, cp)); return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true })));
});
