// Bump VERSION on every release so installed apps pick up the new files together.
const VERSION = 'budget-v22';
const SHELL = ['./', 'index.html', 'style.css', 'app.js', 'theme.js', 'model.js', 'xlsx.js', 'export.js', 'sheet.js', 'sync.js', 'manifest.webmanifest', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-touch.png'];
self.addEventListener('install', e => e.waitUntil(
  caches.open(VERSION).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil((async () => {
  const old = (await caches.keys()).filter(k => k.startsWith('budget-') && k !== VERSION);
  await Promise.all(old.map(k => caches.delete(k)));
  await self.clients.claim();
  // Open pages still show the previous version, so reload them. Skipped on first install.
  if (old.length) for (const c of await self.clients.matchAll({ type: 'window' })) c.navigate(c.url).catch(() => {});
})()));
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(caches.open(VERSION).then(async c =>
    (await c.match(e.request, { ignoreSearch: true })) || (e.request.mode === 'navigate' && await c.match('index.html')) || fetch(e.request)));
});
