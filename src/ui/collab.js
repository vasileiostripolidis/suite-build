// Συνεργασία σε πραγματικό χρόνο στο τοπικό δίκτυο (χωρίς cloud): ο οικοδεσπότης ανοίγει έναν μικρό
// διακομιστή μέσα στην εφαρμογή και οι συνάδελφοι συνδέονται με τον κωδικό πρόσκλησης. Οι αλλαγές
// συγχωνεύονται χωρίς συγκρούσεις (CRDT, Yjs) και φαίνονται οι δρομείς/επιλογές των άλλων με το όνομά τους.
// Πέρα από το Word: λειτουργεί χωρίς λογαριασμό και χωρίς ίντερνετ, και τα δεδομένα δεν φεύγουν από το δίκτυο.
import { $, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import * as P from '../core/platform.js';

const COLORS = ['#d13438', '#0078d4', '#107c10', '#8764b8', '#ca5010', '#038387', '#c239b3', '#986f0b'];
let S = null; // { ydoc, ws, awareness, plugins, host, code, peers }

const userName = () => store.get('user', '') || 'Χρήστης';
const myColor = () => { const n = userName(); let h = 0; for (const c of n) h = (h * 31 + c.charCodeAt(0)) >>> 0; return COLORS[h % COLORS.length]; };

async function libs() {
  const [Y, YP, sync, aw, enc, dec] = await Promise.all([import('yjs'), import('y-prosemirror'), import('y-protocols/sync'), import('y-protocols/awareness'), import('lib0/encoding'), import('lib0/decoding')]);
  return { Y, YP, sync, aw, enc, dec };
}
const invoke = async (c, a) => (await import('@tauri-apps/api/core')).invoke(c, a);

function bar() {
  $('#collabBar')?.remove();
  document.body.insertAdjacentHTML('beforeend', `<div id="collabBar" class="collab-bar"><span class="cb-dot"></span><span id="cbText">Σύνδεση…</span><span id="cbPeers" class="cb-peers"></span>${S.host ? '<button class="pill sm" data-cb="invite">Πρόσκληση</button>' : ''}<button class="pill sm" data-cb="leave">${S.host ? 'Τέλος κοινής χρήσης' : 'Αποσύνδεση'}</button></div>`);
  $('#collabBar').addEventListener('click', (e) => { const k = e.target.closest('[data-cb]')?.dataset.cb; if (k === 'leave') stop(); if (k === 'invite') showInvite(); });
}
function renderPeers() {
  if (!S) return; const st = S.awareness.getStates(); const list = [];
  st.forEach((v, id) => { if (id !== S.ydoc.clientID && v.user) list.push(v.user); });
  $('#cbPeers') && ($('#cbPeers').innerHTML = list.map((u) => `<span class="cb-peer" style="background:${escHtml(u.color)}" title="${escHtml(u.name)}">${escHtml(u.name.split(/\s+/).map((x) => x[0]).join('').slice(0, 2).toUpperCase())}</span>`).join(''));
  $('#cbText') && ($('#cbText').textContent = S.connected ? (list.length ? `Συνεργασία: ${list.length + 1} άτομα` : S.host ? 'Σε αναμονή συναδέλφων…' : 'Συνδέθηκε') : 'Επανασύνδεση…');
}

function connect(url, onSynced) {
  const { sync, aw, enc, dec } = S.L;
  const ws = new WebSocket(url); ws.binaryType = 'arraybuffer'; S.ws = ws;
  const send = (buf) => { if (ws.readyState === 1) ws.send(buf); };
  S.send = send;
  ws.onopen = () => {
    S.connected = true; renderPeers();
    const e = enc.createEncoder(); enc.writeVarUint(e, 0); sync.writeSyncStep1(e, S.ydoc); send(enc.toUint8Array(e));
    const a = enc.createEncoder(); enc.writeVarUint(a, 1); enc.writeVarUint8Array(a, aw.encodeAwarenessUpdate(S.awareness, [S.ydoc.clientID])); send(enc.toUint8Array(a));
  };
  ws.onmessage = (ev) => {
    const d = dec.createDecoder(new Uint8Array(ev.data)); const t = dec.readVarUint(d);
    if (t === 0) {
      const e = enc.createEncoder(); enc.writeVarUint(e, 0);
      const kind = sync.readSyncMessage(d, e, S.ydoc, 'remote');
      if (enc.length(e) > 1) send(enc.toUint8Array(e));
      if (kind === 1 && onSynced) { const f = onSynced; onSynced = null; f(); } // SyncStep2
      if (kind === 0) { // κάποιος νέος ζήτησε κατάσταση: στείλε και τη δική μας awareness
        const a = enc.createEncoder(); enc.writeVarUint(a, 1); enc.writeVarUint8Array(a, aw.encodeAwarenessUpdate(S.awareness, [S.ydoc.clientID])); send(enc.toUint8Array(a));
      }
    } else if (t === 1) aw.applyAwarenessUpdate(S.awareness, dec.readVarUint8Array(d), 'remote');
    else if (t === 2) { // ο οικοδεσπότης έκλεισε
      toast('Ο οικοδεσπότης τερμάτισε την κοινή χρήση. Το έγγραφο μένει ανοιχτό ως δικό σου αντίγραφο.'); stop(true);
    }
  };
  ws.onclose = () => { if (!S || S.ws !== ws) return; S.connected = false; renderPeers(); setTimeout(() => { if (S && S.ws === ws) connect(url); }, 2000); };
  ws.onerror = () => {};
}

async function start(host, url, code) {
  const L = await libs(); const { Y, YP, aw, enc } = L;
  const ydoc = new Y.Doc(); const frag = ydoc.getXmlFragment('prosemirror'); const meta = ydoc.getMap('meta');
  const awareness = new aw.Awareness(ydoc); awareness.setLocalStateField('user', { name: userName(), color: myColor() });
  S = { L, ydoc, awareness, host, code, url, connected: false };
  ydoc.on('update', (u, origin) => { if (origin === 'remote') return; const e = enc.createEncoder(); enc.writeVarUint(e, 0); L.sync.writeUpdate(e, u); S.send?.(enc.toUint8Array(e)); });
  awareness.on('update', ({ added, updated, removed }, origin) => { renderPeers(); if (origin === 'remote') return; const e = enc.createEncoder(); enc.writeVarUint(e, 1); enc.writeVarUint8Array(e, aw.encodeAwarenessUpdate(awareness, [...added, ...updated, ...removed])); S.send?.(enc.toUint8Array(e)); });
  // ρυθμίσεις σελίδας (περιθώρια, κεφαλίδες κ.λπ.)
  meta.observe((ev) => { if (ev.transaction.local) return; const pg = meta.get('page'); if (pg) { Object.assign(state.page, JSON.parse(pg)); import('./page.js').then((m) => m.applyPage()); } if (meta.get('name') && !S.host) state.name = meta.get('name'); });
  const attach = () => {
    const cursor = YP.yCursorPlugin(awareness, { cursorBuilder: (u) => { const c = document.createElement('span'); c.className = 'collab-caret'; c.style.borderColor = u.color; const l = document.createElement('div'); l.className = 'collab-label'; l.style.background = u.color; l.textContent = u.name; c.appendChild(l); return c; }, selectionBuilder: (u) => ({ style: `background-color:${u.color}33`, class: 'collab-sel' }) });
    S.plugins = [YP.ySyncPlugin(frag), cursor];
    for (const p of S.plugins) editor.registerPlugin(p);
    bar(); renderPeers();
  };
  if (host) {
    YP.prosemirrorToYXmlFragment(editor.state.doc, frag);
    meta.set('page', JSON.stringify(state.page)); meta.set('name', state.name || 'Έγγραφο');
    attach(); connect(url);
    S.pageTimer = setInterval(() => { const pg = JSON.stringify(state.page); if (pg !== S.lastPage) { S.lastPage = pg; meta.set('page', pg); } }, 1500);
  } else {
    bar(); connect(url, () => { attach(); setDirty(true); toast('Συνδέθηκες στο κοινόχρηστο έγγραφο.'); });
    setTimeout(() => { if (S && !S.plugins) { toast('Δεν απάντησε ο οικοδεσπότης. Έλεγξε τον κωδικό και ότι είστε στο ίδιο δίκτυο.', null, true); stop(true); } }, 12000);
  }
}
export async function stop(silent = false) {
  if (!S) return; const s = S; S = null;
  try { s.awareness.setLocalState(null); } catch { /* */ }
  if (s.host && s.ws?.readyState === 1) { try { s.ws.send(Uint8Array.of(2)); } catch { /* */ } }
  try { s.ws?.close(); } catch { /* */ }
  clearInterval(s.pageTimer);
  for (const p of s.plugins || []) editor.unregisterPlugin(p.key);
  if (s.host && P.isDesktop) await invoke('collab_stop').catch(() => {});
  $('#collabBar')?.remove();
  if (!silent) toast(s.host ? 'Η κοινή χρήση τερμάτισε.' : 'Αποσυνδέθηκες.');
}

async function showInvite() {
  const c = S?.code; if (!c) return;
  await dialog('Πρόσκληση συναδέλφων', `<p>Δώσε στους συναδέλφους σου αυτόν τον κωδικό. Στο DOC τους: <b>Αρχείο → Κοινή χρήση → Σύνδεση σε κοινόχρηστο έγγραφο</b>.</p>
    <div class="collab-code" id="ccCode">${escHtml(c)}</div><button class="pill sm" id="ccCopy">Αντιγραφή</button>
    <p class="muted small">Πρέπει να είστε στο ίδιο δίκτυο (γραφείο, σπίτι ή VPN). Αν τα Windows ρωτήσουν για το τείχος προστασίας, επίτρεψε την πρόσβαση στα «Ιδιωτικά δίκτυα».</p>`, [{ label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#ccCopy').onclick = () => navigator.clipboard.writeText(c).then(() => toast('Αντιγράφηκε.')); });
}
async function share() {
  closeMenus(); if (S) return showInvite();
  if (!P.isDesktop) return toast('Η κοινή χρήση στο τοπικό δίκτυο λειτουργεί στην εφαρμογή Windows.');
  if (!store.get('user', '')) { const r = await dialog('Το όνομά σου', '<label>Πώς να σε βλέπουν οι συνάδελφοι;</label><input id="cuName">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (r !== 'ok' || !$('#cuName').value.trim()) return; store.set('user', $('#cuName').value.trim()); }
  let info; try { info = await invoke('collab_start'); } catch (e) { return toast('Δεν ήταν δυνατή η έναρξη κοινής χρήσης: ' + escHtml(String(e)), null, true); }
  const ip = (info.ips || [])[0] || '127.0.0.1'; const code = `${ip}:${info.port}/${info.token}`;
  await start(true, `ws://127.0.0.1:${info.port}/${info.token}`, code);
  showInvite();
}
async function join() {
  closeMenus(); if (S) return toast('Είσαι ήδη σε κοινόχρηστο έγγραφο.');
  const r = await dialog('Σύνδεση σε κοινόχρηστο έγγραφο', `<label>Κωδικός πρόσκλησης</label><input id="cjCode" placeholder="192.168.1.20:47823/k3j9…" style="width:100%"><label>Το όνομά σου</label><input id="cjName" value="${escHtml(store.get('user', ''))}">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Σύνδεση', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const code = $('#cjCode').value.trim().replace(/^ws:\/\//, ''); if (!/^[\w.-]+:\d+\/\w+$/.test(code)) return toast('Ο κωδικός δεν είναι έγκυρος.', null, true);
  if ($('#cjName').value.trim()) store.set('user', $('#cjName').value.trim());
  const { confirmDiscard } = await import('./file.js'); if (!(await confirmDiscard())) return;
  await start(false, `ws://${code}`, code);
}
export function init() {
  if (import.meta.env.DEV || import.meta.env.VITE_SELFTEST) window.__grafidaCollab = { start, stop, get: () => S };
  Object.assign(commands, { collabShare: share, collabJoin: join, collabStop: () => stop() });
  window.addEventListener('beforeunload', () => { if (S) stop(true); });
  const anchor = document.querySelector('[data-cmd="mailPdf"]')?.parentElement;
  anchor?.insertAdjacentHTML('afterbegin', `<button class="setting exp" data-cmd="collabShare"><i data-lucide="users-round"></i><div><b>Συνεργασία σε πραγματικό χρόνο</b><small>Επεξεργασία ταυτόχρονα με συναδέλφους στο ίδιο δίκτυο, χωρίς cloud.</small></div></button>
    <button class="setting exp" data-cmd="collabJoin"><i data-lucide="log-in"></i><div><b>Σύνδεση σε κοινόχρηστο έγγραφο</b><small>Με τον κωδικό πρόσκλησης που σου έδωσε ο συνάδελφος.</small></div></button>`);
  document.querySelector('[data-panel="review"] .group')?.insertAdjacentHTML('beforebegin', '<div class="group"><div class="row"><button class="btn big" data-cmd="collabShare"><i data-lucide="users-round"></i><span>Συνεργασία</span></button></div><label>Κοινή χρήση</label></div>');
  import('../core/icons.js').then((m) => m.icons());
}
