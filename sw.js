// "איפה הכסף" – service worker.
// 1. Keeps a full copy of the app on the phone, so it opens without internet.
// 2. Receives chats shared from WhatsApp. The shared file is handled here, inside the phone,
//    and handed to the app; it is never sent anywhere.
// 3. A new version is downloaded in the background but only takes over when the user taps "update".
const VERSION = 'kesef-3.15';
const FILES = ['./', './index.html', './app.js', './styles.css', './fonts.css', './themes.css', './theme-boot.js', './lib/xlsx.full.min.js', './changelog.json', './manifest.webmanifest', './icon-192.png', './icon-512.png',
  './icon-grid-192.png', './icon-grid-512.png', './icon-card-192.png', './icon-card-512.png', './icon-garden-192.png', './icon-garden-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES.map(f => new Request(f, {cache: 'reload'})))));
});

self.addEventListener('message', e => { if (e.data === 'skip-waiting') self.skipWaiting(); });

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k !== VERSION && k !== 'shared' && k !== 'kesef-prefs') await caches.delete(k);
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (url.origin !== location.origin) return;
  if (e.request.method === 'POST' && url.pathname.endsWith('/share-target')) {
    e.respondWith((async () => {
      const fd = await e.request.formData();
      const files = fd.getAll('chat').filter(f => f && typeof f !== 'string' && f.size);
      const c = await caches.open('shared');
      await c.put('./shared-info', new Response(JSON.stringify({at: Date.now(), files: files.map(f => ({name: f.name, type: f.type, size: f.size}))}), {headers: {'content-type': 'application/json'}}));
      if (files[0]) await c.put('./shared-file', new Response(files[0]));
      else await c.delete('./shared-file');
      return Response.redirect(new URL('./?shared=1', self.registration.scope).href, 303);
    })());
    return;
  }
  if (e.request.method !== 'GET') return;
  if (url.pathname.endsWith('/manifest.webmanifest')) { e.respondWith(themedManifest(e.request)); return; }
  if (url.pathname.endsWith('/version.json')) return;            // always from the network (update notes)
  e.respondWith(caches.open(VERSION).then(c => c.match(e.request, {ignoreSearch: true})).then(r => r || fetch(e.request)));
});

// The phone builds the app's icon and opening screen from the manifest. When a design other than the usual one is
// chosen in the app, the manifest the phone gets here points to that design's icon and colours. The choice itself is
// a single word kept on this phone ('kesef-prefs'); nothing else is read and nothing is sent.
const THEMED = {grid: '#FFFFFF', card: '#FFF9F2', garden: '#F7F5FF'};
async function themedManifest(req) {
  const r = (await (await caches.open(VERSION)).match(req, {ignoreSearch: true})) || await fetch(req);
  let t = '';
  try { const p = await (await caches.open('kesef-prefs')).match('./theme'); if (p) t = await p.text(); } catch {}
  if (!THEMED[t]) return r;
  const m = await r.clone().json();
  m.background_color = m.theme_color = THEMED[t];
  m.icons = m.icons.map(i => ({...i, src: i.src.replace('icon-', 'icon-' + t + '-')}));
  return new Response(JSON.stringify(m), {headers: {'content-type': 'application/manifest+json'}});
}
