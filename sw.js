// "איפה הכסף" – service worker.
// 1. Keeps a full copy of the app on the phone, so it opens without internet.
// 2. Receives chats shared from WhatsApp. The shared file is handled here, inside the phone,
//    and handed to the app; it is never sent anywhere.
// 3. Reminds, by a phone notification, when nothing was imported from the group for a few days. Checked inside the phone.
// 4. A new version is downloaded in the background but only takes over when the user taps "update".
const VERSION = 'kesef-4.5';
const FILES = ['./', './index.html', './app.js', './backup.js', './insights.js', './styles.css', './fonts.css', './themes.css', './theme-boot.js', './lib/xlsx.full.min.js', './changelog.json', './manifest.webmanifest', './icon-192.png', './icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES.map(f => new Request(f, {cache: 'reload'})))));
});

self.addEventListener('message', e => { if (e.data === 'skip-waiting') self.skipWaiting(); });

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k.startsWith('kesef-') && k !== VERSION) await caches.delete(k);   // other apps share this address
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
  if (url.pathname.endsWith('/version.json')) return;            // always from the network (update notes)
  e.respondWith(caches.open(VERSION).then(c => c.match(e.request, {ignoreSearch: true})).then(r => r || fetch(e.request)));
});


// The app leaves one small note in the cache "remind-kesef": is the reminder on, after how many days, and when the last
// import was. The check compares dates only. At most one notification in 20 hours; at night it comes without a sound.
const DAY = 864e5;
async function remind() {
  const c = await caches.open('remind-kesef'), read = async k => { try { const r = await c.match(k); return r ? await r.json() : {}; } catch { return {}; } };
  const s = await read('./remind'), log = await read('./remind-log'), now = Date.now();
  log.checked = now;
  const days = s.at ? Math.floor((now - s.at) / DAY) : 0;
  if (s.on && s.at && now - s.at >= s.days * DAY && !(log.shown && now - log.shown < 20 * 36e5)) {
    const h = new Date().getHours();
    try {
      await self.registration.showNotification('איפה הכסף', {tag: 'kesef-remind', renotify: !(h >= 22 || h < 7), silent: h >= 22 || h < 7, lang: 'he', dir: 'rtl', icon: 'icon-192.png',
        body: `${days === 2 ? 'יומיים' : days + ' ימים'} בלי ייבוא מהקבוצה. כדאי לייצא את הצ'אט לאפליקציה`});
      log.shown = now;
    } catch { log.failed = now; }
  }
  await c.put('./remind-log', new Response(JSON.stringify(log)));
}
self.addEventListener('periodicsync', e => { if (e.tag === 'kesef-remind') e.waitUntil(remind()); });
self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil((async () => {
    const w = (await self.clients.matchAll({type: 'window'})).find(x => x.url.startsWith(self.registration.scope));      // other apps share this address
    if (w) { try { await w.focus(); w.postMessage('open-stale'); return; } catch {} }
    await self.clients.openWindow('./?stale=1');
  })());
});
