// Keeps a copy of the app on the device so it opens without internet.
// The website is always asked first, so a new upload shows up on the next visit.
const CACHE = 'practicals';
const FILES = ['./', 'app/style.css', 'app/preview.css', 'app/template.js', 'app/fonts.js', 'app/docx.js', 'app/preview.js', 'app/pdf.js', 'app/parse.js', 'app/prompt.js', 'app/app.js', 'icons/icon-192.png'];

self.addEventListener('install', (e) => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES)));
});
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET' || !e.request.url.startsWith(self.registration.scope)) return;
  e.respondWith(fetch(e.request).then((r) => {
    if (r.ok) { const copy = r.clone(); e.waitUntil(caches.open(CACHE).then((c) => c.put(e.request, copy))); }
    return r;
  }).catch(async () => (await caches.match(e.request, { ignoreSearch: true })) || Response.error()));
});
