// Is the automatic backup really there and complete? Used by the app (app.js) and by the background check (sw.js), so both judge the same way.
// Opens the copies for real, inside the phone, and compares them with the data in the app. Reads only: never writes a backup.
'use strict';
(() => {
const un64 = s => Uint8Array.from(atob(String(s).replace(/\s/g, '')), c => c.charCodeAt(0));
// what is about the phone and not about the money does not count as a difference
const KEEP = ['dirty', 'dirtySince', 'lastBackup', 'backupAt', 'lastExport', 'encOff', 'guideSeen', 'sharePref'];
const sig = d => JSON.stringify(d, function (k, v) { return this === d.meta && KEEP.includes(k) ? undefined : v; });
const no = k => Object.assign(new Error(k), {k});
const db = (name, store) => new Promise((res, rej) => { const q = indexedDB.open(name, 1); q.onupgradeneeded = () => q.result.createObjectStore(store); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); });
async function idb(name, store, key) {
  const d = await db(name, store);
  try { return await new Promise((res, rej) => { const g = d.transaction(store).objectStore(store).get(key); g.onsuccess = () => res(g.result); g.onerror = () => rej(g.error); }); } finally { d.close(); }
}
async function open(text, note) {
  let f; try { f = JSON.parse(text); } catch { throw no('bad'); }
  if (!f || f.app !== 'locked-backup' || f.of !== 'kesef' || !f.iv || !f.data) throw no('bad');
  if (f.salt !== note.salt) throw no('lock');
  let d; try {
    const p = await crypto.subtle.decrypt({name: 'AES-GCM', iv: un64(f.iv)}, note.key, un64(f.data));
    d = JSON.parse(await new Response(new Blob([p]).stream().pipeThrough(new DecompressionStream('gzip'))).text());
  } catch { throw no('bad'); }
  if (!d || !d.cfg || !Array.isArray(d.chat)) throw no('bad');
  return {d, t: f.t};
}
const res = (x, want) => ({k: sig(x.d) === want ? 'ok' : 'diff', t: x.t, n: [x.d.chat.length, (x.d.manual || []).length, (x.d.fixed || []).length]});
async function git(note, want) {
  if (!note) return {k: 'off'};
  const get = async (path, raw) => {
    let r; try { r = await fetch(`https://api.github.com/repos/${encodeURIComponent(note.owner)}/${encodeURIComponent(note.repo)}/contents/backups/kesef${path}`, {cache: 'no-store',
      headers: {Authorization: 'Bearer ' + note.token, Accept: raw ? 'application/vnd.github.raw+json' : 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28'}}); } catch { throw no('net'); }
    if (r.status === 401) throw no('auth');
    if (r.status === 403) throw no('forbidden');
    if (r.status === 404) return null;
    if (!r.ok) throw no('net');
    return raw ? r.text() : r.json();
  };
  try {
    // the last file this phone wrote; only when it is missing or different are the others opened too
    let best = null, bad = null;
    const look = async name => { const t = await get('/' + name, true); if (t == null) return; try { const x = res(await open(t, note), want); if (!best || x.k === 'ok' || (best.k !== 'ok' && x.t > best.t)) best = x; } catch (e) { bad = e.k || 'bad'; } };
    const last = note.at ? `${note.dev}-${new Date(note.at).getDay()}.json` : '';
    if (last) await look(last);
    if (best && best.k === 'ok') return best;
    const broken = bad;      // the newest copy itself does not open: an older good one is no comfort
    const l = await get('');
    for (const x of Array.isArray(l) ? l : []) if (x.name !== last && x.name.startsWith(note.dev + '-')) { await look(x.name); if (best && best.k === 'ok') return best; }
    return broken ? {k: broken} : best || {k: bad || 'none'};
  } catch (e) { return {k: e.k || 'net'}; }
}
// ask: only from a tap. Without it a file that needs permission is simply not checked
async function file(note, want, ask) {
  try {
    const h = await idb('vault-files', 'h', 'kesef');
    if (!h) return {k: 'nofile'};
    if (!note) return {k: 'off'};
    if (h.queryPermission && await h.queryPermission({mode: 'readwrite'}) !== 'granted' && !(ask && await h.requestPermission({mode: 'readwrite'}) === 'granted')) return {k: 'perm'};
    return res(await open(await (await h.getFile()).text(), note), want);
  } catch (e) { return {k: e && e.k ? e.k : e && e.name === 'NotFoundError' ? 'gone' : 'bad'}; }
}
const HARD = {git: ['auth', 'forbidden', 'none', 'lock', 'bad'], file: ['gone', 'lock', 'bad']};
self.KCheck = {sig, git, file, idb,
  // what is wrong, or '' – no connection, or a file that was not opened, is not a fault
  fault: l => !l ? '' : l.git && HARD.git.includes(l.git.k) ? 'git' : l.file && HARD.file.includes(l.file.k) ? 'file' : l.diffAt && l.at - l.diffAt > 20 * 36e5 ? 'diff' : '',
  // adds a new result to the last one; a check that could not reach GitHub leaves the last real result as it is
  merge(old, g, f, bg) {
    const o = old || {}, now = Date.now(), l = {...o, file: f || o.file};
    if (bg) l.bg = now;
    if (g && (g.k !== 'net' || !o.git)) { l.git = g; if (g.k !== 'net') l.at = now; }
    if (g && g.k === 'diff') l.diffAt = o.diffAt || now; else if (g && g.k !== 'net') delete l.diffAt;
    if (!self.KCheck.fault(l)) delete l.shown;      // all is well again: a new fault is told at once
    return l;
  }};
})();
