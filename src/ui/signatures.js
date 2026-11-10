// Ψηφιακές υπογραφές και γραμμή υπογραφής.
// Κάθε χρήστης έχει ζεύγος κλειδιών ECDSA P-256 (WebCrypto): το ιδιωτικό κλειδί μένει στη συσκευή (IndexedDB, μη εξαγώγιμο).
// Η υπογραφή καλύπτει το κείμενο και τη δομή του εγγράφου· οποιαδήποτε αλλαγή την ακυρώνει.
// Οι υπογραφές αποθηκεύονται μέσα στο .docx (κατάσταση εγγράφου) και επαληθεύονται στο άνοιγμα.
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { svgToDataUrl } from '../graphics/svg.js';
import * as P from '../core/platform.js';

const enc = new TextEncoder();
const b64 = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf)));
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
const hex = (buf) => [...new Uint8Array(buf)].map((x) => x.toString(16).padStart(2, '0')).join('');

/* ---------- κλειδιά ---------- */
function idb() { return new Promise((res, rej) => { const r = indexedDB.open('doc-sign', 1); r.onupgradeneeded = () => r.result.createObjectStore('keys'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); }
async function idbGet(k) { const db = await idb(); return new Promise((res) => { const q = db.transaction('keys').objectStore('keys').get(k); q.onsuccess = () => res(q.result || null); q.onerror = () => res(null); }); }
async function idbPut(k, v) { const db = await idb(); return new Promise((res, rej) => { const t = db.transaction('keys', 'readwrite'); t.objectStore('keys').put(v, k); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); }
async function fingerprint(jwk) { return hex(await crypto.subtle.digest('SHA-256', enc.encode(jwk.x + '.' + jwk.y))).slice(0, 32).replace(/(.{4})/g, '$1 ').trim().toUpperCase(); }
export async function myKey(create = true) {
  let k = await idbGet('me');
  if (!k && create) {
    const pair = await crypto.subtle.generateKey({ name: 'ECDSA', namedCurve: 'P-256' }, false, ['sign', 'verify']);
    const pub = await crypto.subtle.exportKey('jwk', pair.publicKey);
    k = { priv: pair.privateKey, pub: { kty: pub.kty, crv: pub.crv, x: pub.x, y: pub.y }, created: new Date().toISOString() };
    await idbPut('me', k);
  }
  if (k && !k.fp) k.fp = await fingerprint(k.pub);
  return k;
}

/* ---------- περιεχόμενο που υπογράφεται ---------- */
/** Σταθερή αναπαράσταση του εγγράφου (ανθεκτική στο άνοιγμα/αποθήκευση .docx): κείμενο ανά μπλοκ, πίνακες, εικόνες, γραμμές υπογραφής. */
export function canonical(doc = editor.state.doc) {
  const out = [];
  doc.descendants((n) => {
    if (n.type.name === 'image') { const s = n.attrs.sigline; out.push(s ? `[sig:${s.signer || ''}|${s.title || ''}|${s.signed ? s.signed.by + '@' + s.signed.date : ''}]` : '[img]'); return false; }
    if (n.type.name === 'tableRow') out.push('[tr]');
    if (n.isTextblock) { out.push(n.textContent.replace(/\s+/g, ' ').trim()); return false; }
    return true;
  });
  return out.filter((x) => x !== '').join('\n');
}
async function docHash() { return hex(await crypto.subtle.digest('SHA-256', enc.encode(canonical()))); }

/* ---------- υπογραφή / επαλήθευση ---------- */
async function signDocument({ purpose = '', title = '', lineId = null, signer: who = null } = {}) {
  const k = await myKey(); const hash = await docHash(); const date = new Date().toISOString();
  const signer = store.get('user', '') || who || 'Χρήστης';
  const payload = JSON.stringify({ hash, signer, title, purpose, date, lineId });
  const sig = await crypto.subtle.sign({ name: 'ECDSA', hash: 'SHA-256' }, k.priv, enc.encode(payload));
  const entry = { id: 's' + Date.now().toString(36), signer, title, purpose, date, lineId, hash, pub: k.pub, fp: k.fp, sig: b64(sig), alg: 'ECDSA-P256-SHA256' };
  state.page.signatures = [...(state.page.signatures || []), entry];
  setDirty(true);
  return entry;
}
export async function verify(e) {
  try {
    const key = await crypto.subtle.importKey('jwk', { ...e.pub, ext: true }, { name: 'ECDSA', namedCurve: 'P-256' }, false, ['verify']);
    const payload = JSON.stringify({ hash: e.hash, signer: e.signer, title: e.title, purpose: e.purpose, date: e.date, lineId: e.lineId });
    const ok = await crypto.subtle.verify({ name: 'ECDSA', hash: 'SHA-256' }, key, unb64(e.sig), enc.encode(payload));
    if (!ok) return { status: 'bad', text: 'Η υπογραφή δεν είναι έγκυρη (αλλοιωμένα δεδομένα υπογραφής).' };
    if ((await docHash()) !== e.hash) return { status: 'changed', text: 'Το έγγραφο άλλαξε μετά την υπογραφή — η υπογραφή δεν ισχύει πλέον.' };
    const me = await myKey(false); const trustedList = store.get('trustedSigners', []);
    const trusted = (me && me.fp === e.fp) || trustedList.some((t) => t.fp === e.fp);
    return trusted ? { status: 'valid', text: 'Έγκυρη υπογραφή· το έγγραφο δεν έχει αλλάξει.' } : { status: 'untrusted', text: 'Η υπογραφή είναι έγκυρη και το έγγραφο δεν έχει αλλάξει, αλλά ο υπογράφων δεν είναι στους αξιόπιστους.' };
  } catch (err) { return { status: 'bad', text: 'Αδύνατη η επαλήθευση: ' + err.message }; }
}
export async function verifyAll() { const list = state.page.signatures || []; return Promise.all(list.map(async (e) => ({ e, ...(await verify(e)) }))); }

/* ---------- γραμμή υπογραφής ---------- */
const dateStr = (d) => new Date(d).toLocaleDateString('el-GR', { day: 'numeric', month: 'numeric', year: 'numeric' });
export function siglineSvg(s) {
  const W = 360; const H = 140; const sg = s.signed;
  const mark = sg ? (sg.img ? `<image href="${sg.img}" x="40" y="22" width="300" height="70" preserveAspectRatio="xMidYMid meet"/>` : `<text x="190" y="80" text-anchor="middle" font-size="34" font-family="'Segoe Script','Brush Script MT','Lucida Handwriting',cursive" fill="#0b2f6b">${escHtml(sg.text || sg.by)}</text>`) : '';
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="#fff" fill-opacity="0"/>
    ${sg && s.showDate !== false ? `<text x="${W - 6}" y="16" text-anchor="end" font-size="12" font-family="Segoe UI, sans-serif" fill="#333">${escHtml(dateStr(sg.date))}</text>` : ''}
    <text x="8" y="88" font-size="26" font-family="Segoe UI, sans-serif" fill="#555">✕</text>${mark}
    <line x1="34" y1="94" x2="${W - 6}" y2="94" stroke="#222" stroke-width="1.2"/>
    <text x="34" y="112" font-size="13" font-weight="600" font-family="Segoe UI, sans-serif" fill="#111">${escHtml(s.signer || '')}</text>
    <text x="34" y="128" font-size="12" font-family="Segoe UI, sans-serif" fill="#444">${escHtml(s.title || '')}</text>
    ${sg ? `<text x="${W - 6}" y="128" text-anchor="end" font-size="10" font-family="Segoe UI, sans-serif" fill="#1b5cb8">Ψηφιακή υπογραφή: ${escHtml(sg.by)}</text>` : ''}</svg>`;
}
function siglineAttrs(s) { return { src: svgToDataUrl(siglineSvg(s)), width: 360, height: 140, sigline: s, alt: 'Γραμμή υπογραφής' + (s.signer ? ': ' + s.signer : '') }; }

async function siglineSetup(pos = null) {
  closeMenus();
  const n = pos != null ? editor.state.doc.nodeAt(pos) : null; const s = { signer: '', title: '', email: '', instr: 'Πριν από την υπογραφή αυτού του εγγράφου, βεβαιωθείτε ότι το περιεχόμενο που υπογράφετε είναι σωστό.', allowComments: false, showDate: true, ...(n?.attrs.sigline || {}) };
  const r = await dialog('Ρύθμιση υπογραφής', `<label>Προτεινόμενος υπογράφων (π.χ. Ιωάννης Παπαδόπουλος)</label><input type="text" id="slName" value="${escHtml(s.signer)}">
    <label>Τίτλος προτεινόμενου υπογράφοντος (π.χ. Διευθυντής)</label><input type="text" id="slTitle" value="${escHtml(s.title)}">
    <label>Διεύθυνση ηλεκτρονικού ταχυδρομείου προτεινόμενου υπογράφοντος</label><input type="text" id="slMail" value="${escHtml(s.email)}">
    <label>Οδηγίες προς τον υπογράφοντα</label><textarea id="slInstr" rows="2">${escHtml(s.instr)}</textarea>
    <label class="tg"><input type="checkbox" id="slCom" ${s.allowComments ? 'checked' : ''}> Να επιτρέπεται στον υπογράφοντα να προσθέτει σχόλια στο παράθυρο «Υπογραφή»</label>
    <label class="tg"><input type="checkbox" id="slDate" ${s.showDate !== false ? 'checked' : ''}> Εμφάνιση ημερομηνίας υπογραφής στη γραμμή υπογραφής</label>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const ns = { ...s, id: s.id || 'L' + Date.now().toString(36), signer: $('#slName').value.trim(), title: $('#slTitle').value.trim(), email: $('#slMail').value.trim(), instr: $('#slInstr').value, allowComments: $('#slCom').checked, showDate: $('#slDate').checked, signed: null };
  if (n) editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...siglineAttrs(ns) }));
  else editor.chain().focus().insertContent([{ type: 'image', attrs: siglineAttrs(ns) }, { type: 'paragraph' }]).run();
}

/** Παράθυρο «Υπογραφή»: πληκτρολόγηση ονόματος, σχεδίαση ή εικόνα· μετά υπογράφεται ψηφιακά όλο το έγγραφο. */
async function signDialog(pos = null) {
  closeMenus();
  const n = pos != null ? editor.state.doc.nodeAt(pos) : null; const s = n?.attrs.sigline || null;
  if (s?.signed) return detailsDialog(state.page.signatures?.find((e) => e.lineId === s.id));
  const k = await myKey();
  let drawn = null;
  const r = await dialog('Υπογραφή', `${s?.instr ? `<p class="muted small">${escHtml(s.instr)}</p>` : '<p class="muted small">Η ψηφιακή υπογραφή επιβεβαιώνει ότι το έγγραφο δεν άλλαξε μετά την υπογραφή. Το έγγραφο θα γίνει μόνο για ανάγνωση.</p>'}
    ${s ? `<div class="ms-row"><label class="tg"><input type="radio" name="sgK" value="typed" checked> Πληκτρολόγηση</label><label class="tg"><input type="radio" name="sgK" value="draw"> Σχεδίαση</label><label class="tg"><input type="radio" name="sgK" value="image"> Επιλογή εικόνας…</label></div>
    <div id="sgTyped"><label>Πληκτρολογήστε το όνομά σας</label><input type="text" id="sgText" value="${escHtml(store.get('user', '') || s.signer || '')}" style="font-family:'Segoe Script','Brush Script MT',cursive;font-size:20px"></div>
    <div id="sgDraw" hidden><canvas id="sgCv" width="420" height="110" style="border:1px solid #ccc;background:#fff;touch-action:none;cursor:crosshair"></canvas><button type="button" class="pill sm" id="sgClear">Απαλοιφή</button></div>
    <div id="sgImg" hidden><input type="file" id="sgFile" accept="image/*"></div>` : ''}
    <label>Σκοπός υπογραφής ${s?.allowComments || !s ? '' : '(δεν επιτρέπεται από τη γραμμή)'}</label><input type="text" id="sgPurpose" ${s && !s.allowComments ? 'disabled' : ''} placeholder="π.χ. Έγκριση">
    <label>Τίτλος υπογράφοντος</label><input type="text" id="sgTitle" value="${escHtml(s?.title || '')}">
    ${P.isDesktop ? '<label class="tg"><input type="checkbox" id="sgWin"> Υπογραφή με πιστοποιητικό των Windows (αναγνωρίζεται και από το Word· αποθηκεύει πρώτα το έγγραφο ως .docx)</label>' : ''}
    <p class="muted small">Υπογράφων: <b>${escHtml(store.get('user', '') || 'Χρήστης')}</b> · Αποτύπωμα κλειδιού: <code>${k.fp}</code></p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Υπογραφή', value: 'ok', primary: true }], (d) => {
    if (!s) return;
    const show = () => { const v = d.querySelector('input[name="sgK"]:checked').value; d.querySelector('#sgTyped').hidden = v !== 'typed'; d.querySelector('#sgDraw').hidden = v !== 'draw'; d.querySelector('#sgImg').hidden = v !== 'image'; };
    d.querySelectorAll('input[name="sgK"]').forEach((x) => x.addEventListener('change', show));
    const cv = d.querySelector('#sgCv'); const x = cv.getContext('2d'); x.lineWidth = 2.2; x.lineCap = 'round'; x.strokeStyle = '#0b2f6b'; let on = false; let any = false;
    const pt = (e) => { const rc = cv.getBoundingClientRect(); return [((e.clientX - rc.left) * cv.width) / rc.width, ((e.clientY - rc.top) * cv.height) / rc.height]; };
    cv.addEventListener('pointerdown', (e) => { on = true; any = true; cv.setPointerCapture(e.pointerId); const [a, b] = pt(e); x.beginPath(); x.moveTo(a, b); });
    cv.addEventListener('pointermove', (e) => { if (!on) return; const [a, b] = pt(e); x.lineTo(a, b); x.stroke(); });
    cv.addEventListener('pointerup', () => { on = false; drawn = any ? cv.toDataURL('image/png') : null; });
    d.querySelector('#sgClear').addEventListener('click', () => { x.clearRect(0, 0, cv.width, cv.height); any = false; drawn = null; });
    d.querySelector('#sgFile').addEventListener('change', (e) => { const f = e.target.files[0]; if (!f) return; const fr = new FileReader(); fr.onload = () => { drawn = fr.result; }; fr.readAsDataURL(f); });
  });
  if (r !== 'ok') return;
  const purpose = $('#sgPurpose')?.value || ''; const title = $('#sgTitle')?.value || '';
  if (s) {
    const kind = document.querySelector('#dlg input[name="sgK"]:checked')?.value || 'typed';
    const text = $('#sgText')?.value.trim();
    if (kind === 'typed' && !text) return toast('Πληκτρολόγησε το όνομά σου για να υπογράψεις.');
    if (kind !== 'typed' && !drawn) return toast(kind === 'draw' ? 'Σχεδίασε την υπογραφή σου.' : 'Επίλεξε μια εικόνα υπογραφής.');
    const signed = { by: store.get('user', '') || text || s.signer || 'Χρήστης', date: new Date().toISOString(), text: kind === 'typed' ? text : null, img: kind !== 'typed' ? drawn : null, purpose };
    const ns = { ...s, title: title || s.title, signed };
    const cur = editor.state.doc.nodeAt(pos);
    editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...cur.attrs, ...siglineAttrs(ns) }));
  }
  const useWin = !!$('#sgWin')?.checked;
  await signDocument({ purpose, title, lineId: s?.id || null, signer: ($('#sgText')?.value || '').trim() || null });
  await refresh(true);
  if (useWin) return winSign(purpose);
  toast('Το έγγραφο υπογράφηκε ψηφιακά. Αποθήκευσέ το για να κρατηθεί η υπογραφή.');
}

/* ---------- κατάσταση, γραμμή μηνυμάτων, παράθυρο υπογραφών ---------- */
const ICON = { valid: '✅', untrusted: '⚠️', changed: '❌', bad: '❌' };
async function setLocked(on) { const { setMode } = await import('./review.js'); setMode(on ? 'view' : 'edit'); }
function bar(res) {
  $('#sigBar')?.remove(); if (!res.length) return;
  const okAll = res.every((r) => r.status === 'valid' || r.status === 'untrusted');
  $('.workspace')?.insertAdjacentHTML('beforebegin', `<div id="sigBar" class="sec-bar ${okAll ? 'sig' : 'sigbad'}"><i data-lucide="signature"></i><b>${okAll ? 'ΥΠΟΓΕΓΡΑΜΜΕΝΟ' : 'ΜΗ ΕΓΚΥΡΕΣ ΥΠΟΓΡΑΦΕΣ'}</b><span>${okAll ? 'Το έγγραφο έχει υπογραφεί και είναι μόνο για ανάγνωση· η επεξεργασία θα αφαιρέσει τις υπογραφές.' : 'Κάποιες υπογραφές δεν είναι έγκυρες.'}</span><button class="pill sm" data-cmd="signaturesPane">Προβολή υπογραφών</button><button class="pill sm" id="sigEdit">Επεξεργασία ούτως ή άλλως</button><button class="btn sm sb-x" title="Κλείσιμο">×</button></div>`);
  $('#sigBar .sb-x').onclick = () => $('#sigBar').remove();
  $('#sigEdit').onclick = () => editAnyway();
  icons();
}
async function refresh(lock = false) { const res = await verifyAll(); bar(res); if (lock && res.length) await setLocked(true); renderPane(res); updateStatus(res); return res; }
function updateStatus(res) {
  let el = $('#sigStatus');
  if (!res.length) { el?.remove(); return; }
  if (!el) { $('#stLang')?.insertAdjacentHTML('afterend', '<button class="st-item" id="sigStatus" data-cmd="signaturesPane" title="Ψηφιακές υπογραφές"></button>'); el = $('#sigStatus'); }
  if (el) el.textContent = (res.every((r) => r.status === 'valid' || r.status === 'untrusted') ? '🖋 ' : '⚠ ') + `Υπογραφές: ${res.length}`;
}
async function editAnyway() {
  const r = await dialog('Επεξεργασία υπογεγραμμένου εγγράφου', '<p>Η επεξεργασία θα αφαιρέσει όλες τις υπογραφές από το έγγραφο. Θέλεις να συνεχίσεις;</p>', [{ label: 'Όχι', value: 'cancel' }, { label: 'Ναι', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  removeSignatures(); await setLocked(false);
}
function removeSignatures(only = null) {
  const keep = (state.page.signatures || []).filter((e) => only && e.id !== only);
  const removed = (state.page.signatures || []).filter((e) => !keep.includes(e));
  state.page.signatures = keep.length ? keep : null;
  // οι γραμμές υπογραφής επιστρέφουν σε «μη υπογεγραμμένες»
  const ids = new Set(removed.map((e) => e.lineId).filter(Boolean)); const tr = editor.state.tr; let ch = false;
  editor.state.doc.descendants((n, pos) => { const s = n.attrs?.sigline; if (s?.signed && (ids.has(s.id) || !only)) { tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...siglineAttrs({ ...s, signed: null }) }); ch = true; } });
  if (ch) editor.view.dispatch(tr);
  setDirty(true); refresh(false);
}
async function detailsDialog(e) {
  if (!e) return toast('Δεν βρέθηκε η υπογραφή.');
  const v = await verify(e);
  const r = await dialog('Λεπτομέρειες υπογραφής', `<p>${ICON[v.status]} ${escHtml(v.text)}</p>
    <table class="kv"><tr><td>Υπογράφων</td><td><b>${escHtml(e.signer)}</b></td></tr>${e.title ? `<tr><td>Τίτλος</td><td>${escHtml(e.title)}</td></tr>` : ''}${e.purpose ? `<tr><td>Σκοπός</td><td>${escHtml(e.purpose)}</td></tr>` : ''}
    <tr><td>Ημερομηνία</td><td>${escHtml(new Date(e.date).toLocaleString('el-GR'))}</td></tr><tr><td>Αλγόριθμος</td><td>${escHtml(e.alg)}</td></tr><tr><td>Αποτύπωμα κλειδιού</td><td><code>${escHtml(e.fp)}</code></td></tr><tr><td>Σύνοψη εγγράφου</td><td><code style="font-size:10px">${escHtml(e.hash)}</code></td></tr></table>`,
  [{ label: 'Κλείσιμο', value: 'cancel' }, ...(v.status === 'untrusted' ? [{ label: 'Εμπιστοσύνη σε αυτόν τον υπογράφοντα', value: 'trust' }] : [])]);
  if (r === 'trust') { store.set('trustedSigners', [...store.get('trustedSigners', []), { fp: e.fp, name: e.signer, pub: e.pub }]); refresh(false); toast('Ο υπογράφων προστέθηκε στους αξιόπιστους.'); }
}
function renderPane(res) {
  const p = $('#sigPane'); if (!p || p.hidden) return;
  const lines = []; editor.state.doc.descendants((n, pos) => { if (n.attrs?.sigline && !n.attrs.sigline.signed) lines.push({ s: n.attrs.sigline, pos }); });
  p.querySelector('.sp-body').innerHTML = (res.length ? `<h4>Έγκυρες/μη έγκυρες υπογραφές</h4>${res.map((r) => `<div class="sp-item" data-sid="${r.e.id}"><span>${ICON[r.status]}</span><div><b>${escHtml(r.e.signer)}</b><br><small>${escHtml(new Date(r.e.date).toLocaleString('el-GR'))}${r.e.purpose ? ' · ' + escHtml(r.e.purpose) : ''}</small></div><button class="pill sm" data-sdet="${r.e.id}">Λεπτομέρειες</button><button class="pill sm" data-srem="${r.e.id}">Κατάργηση</button></div>`).join('')}` : '<p class="muted small">Δεν υπάρχουν ψηφιακές υπογραφές.</p>')
    + (lines.length ? `<h4>Απαιτούμενες υπογραφές</h4>${lines.map((l) => `<div class="sp-item"><span>🖊</span><div><b>${escHtml(l.s.signer || 'Υπογράφων')}</b><br><small>${escHtml(l.s.title || '')}</small></div><button class="pill sm" data-ssign="${l.pos}">Υπογραφή…</button></div>`).join('')}` : '');
  p.querySelectorAll('[data-sdet]').forEach((b) => b.onclick = () => detailsDialog(state.page.signatures.find((e) => e.id === b.dataset.sdet)));
  p.querySelectorAll('[data-srem]').forEach((b) => b.onclick = async () => { const r = await dialog('Κατάργηση υπογραφής', '<p>Να καταργηθεί αυτή η υπογραφή;</p>', [{ label: 'Όχι', value: 'cancel' }, { label: 'Ναι', value: 'ok', primary: true }]); if (r === 'ok') { removeSignatures(b.dataset.srem); if (!(state.page.signatures || []).length) setLocked(false); } });
  p.querySelectorAll('[data-ssign]').forEach((b) => b.onclick = () => signDialog(+b.dataset.ssign));
}
async function pane() {
  closeMenus(); let p = $('#sigPane');
  if (!p) { document.body.insertAdjacentHTML('beforeend', '<div id="sigPane" class="side-float"><div class="sp-head"><b>Υπογραφές</b><button class="btn sm" id="spClose">×</button></div><div class="sp-body"></div></div>'); p = $('#sigPane'); $('#spClose').onclick = () => { p.hidden = true; }; }
  else p.hidden = !p.hidden;
  if (!p.hidden) renderPane(await verifyAll());
}

/* ---------- υπογραφές με πιστοποιητικό των Windows (OPC, συμβατές με το Word) ---------- */
let opcSigned = false;
let lastSigned = null;
async function winSign(purpose = '') {
  if (!P.isDesktop) return toast('Χρειάζεται η εφαρμογή των Windows.');
  if (!state.path || !/\.(docx|docm)$/i.test(state.path)) { toast('Αποθήκευσε πρώτα το έγγραφο ως .docx.'); const ok = await commands.saveAs?.(); if (!ok && !state.path) return; }
  else await commands.save?.();
  if (!state.path || !/\.(docx|docm)$/i.test(state.path)) return toast('Η υπογραφή με πιστοποιητικό χρειάζεται αρχείο .docx.');
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    // υπογραφή όπως στο Word (XML-DSig + XAdES + SignatureInfoV1)· το ιδιωτικό κλειδί χρησιμοποιείται μόνο από τα Windows
    let r = String(await invoke('cert_pick'));
    if (r.includes('|')) {
      const [thumb, certB64, name] = r.split('|');
      const { serialize } = await import('./file.js'); const X = await import('../io/xmldsig.js');
      const bytes = await serialize(state.name || 'Έγγραφο.docx');
      const certDer = Uint8Array.from(atob(certB64), (c) => c.charCodeAt(0));
      const b64 = (u8) => { let x = ''; for (let i = 0; i < u8.length; i += 0x8000) x += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(x); };
      const signed = await X.signOffice(bytes, certDer, async (data) => Uint8Array.from(atob(String(await invoke('cert_sign', { thumbprint: thumb, data: b64(data) }))), (c) => c.charCodeAt(0)), { purpose });
      await invoke('write_file', signed, { headers: { 'x-path': encodeURIComponent(state.path) } });
      lastSigned = signed; r = 'OK|' + name;
    }
    if (r === 'NOCERT') return dialog('Ψηφιακή υπογραφή', '<p>Δεν βρέθηκε έγκυρο πιστοποιητικό με ιδιωτικό κλειδί στο χώρο αποθήκευσης πιστοποιητικών των Windows.</p><p class="muted small">Μπορείς να αποκτήσεις ψηφιακό πιστοποιητικό από αρχή πιστοποίησης (π.χ. για πολίτες/επιχειρήσεις) ή να χρησιμοποιήσεις την υπογραφή του DOC.</p>', [{ label: 'OK', value: 'ok', primary: true }]);
    if (r === 'CANCEL') return;
    if (r.startsWith('OK|')) { const [, name] = r.split('|'); opcSigned = true; setDirty(false); toast(`Το έγγραφο υπογράφηκε με το πιστοποιητικό «${escHtml(name)}». Οποιαδήποτε αλλαγή και αποθήκευση θα ακυρώσει την υπογραφή.`); await verifyOpc(); return; }
    toast('Η υπογραφή απέτυχε: ' + escHtml(r), null, true);
  } catch (e) { toast('Η υπογραφή απέτυχε: ' + escHtml(String(e)), null, true); }
}
async function verifyOpc(data = null) {
  // εμφάνιση των υπογραφών OPC που υπάρχουν στο αρχείο
  let has = false;
  try { if (data) { const JSZip = (await import('jszip')).default; const z = await JSZip.loadAsync(data); has = Object.keys(z.files).some((f) => /^_xmlsignatures\//.test(f)); } else has = opcSigned; } catch { /* */ }
  if (!has) { opcSigned = false; return; }
  opcSigned = true; let rows = [];
  const src = data || lastSigned;
  if (src) { try { const X = await import('../io/xmldsig.js'); rows = (await X.verifyOffice(new Uint8Array(src))).map((x) => ({ valid: x.valid, signer: x.signer, date: x.date, fp: '', chain: true, problems: x.problems, partial: x.partial, purpose: x.purpose })); } catch (e) { console.warn('verify', e); } }
  if (!rows.length && P.isDesktop && state.path) { try { const { invoke } = await import('@tauri-apps/api/core'); rows = String(await invoke('opc_verify', { path: state.path })).split(/\r?\n/).filter(Boolean).map((l) => { const [v, n, d, t, ok] = l.split('|'); return { valid: /^Success$/i.test(v), signer: n, date: d, fp: t, chain: /true/i.test(ok) }; }); } catch { /* */ } }
  $('#sigBar')?.remove();
  const okAll = rows.length && rows.every((r) => r.valid);
  const txt = !rows.length ? 'Το έγγραφο περιέχει ψηφιακές υπογραφές με πιστοποιητικό (ο έλεγχός τους γίνεται στην εφαρμογή των Windows).' : okAll ? `Υπογραφή από ${rows.map((r) => escHtml(r.signer)).join(', ')}${rows.some((r) => !r.chain) ? ' (το πιστοποιητικό δεν είναι πλήρως αξιόπιστο)' : ''}.` : `Κάποια υπογραφή δεν είναι έγκυρη: ${escHtml(rows.find((r) => !r.valid)?.problems?.[0] || 'το έγγραφο άλλαξε μετά την υπογραφή')}.`;
  $('.workspace')?.insertAdjacentHTML('beforebegin', `<div id="sigBar" class="sec-bar ${okAll || !rows.length ? 'sig' : 'sigbad'}"><i data-lucide="signature"></i><b>${okAll ? 'ΥΠΟΓΕΓΡΑΜΜΕΝΟ' : rows.length ? 'ΜΗ ΕΓΚΥΡΗ ΥΠΟΓΡΑΦΗ' : 'ΥΠΟΓΕΓΡΑΜΜΕΝΟ'}</b><span>${txt} Η επεξεργασία θα αφαιρέσει τις υπογραφές.</span><button class="pill sm" id="sigEdit">Επεξεργασία ούτως ή άλλως</button><button class="btn sm sb-x" title="Κλείσιμο">×</button></div>`);
  $('#sigBar .sb-x').onclick = () => $('#sigBar').remove(); $('#sigEdit').onclick = async () => { const r = await dialog('Επεξεργασία υπογεγραμμένου εγγράφου', '<p>Η επεξεργασία και η αποθήκευση θα αφαιρέσουν τις ψηφιακές υπογραφές. Συνέχεια;</p>', [{ label: 'Όχι', value: 'cancel' }, { label: 'Ναι', value: 'ok', primary: true }]); if (r === 'ok') { opcSigned = false; $('#sigBar').remove(); setLocked(false); } };
  setLocked(true); icons();
}
export function init() {
  if (import.meta.env.DEV || import.meta.env.VITE_SELFTEST) window.__grafidaSig = () => import('../io/xmldsig.js');
  Object.assign(commands, {
    signature: () => siglineSetup(), signatureLine: () => siglineSetup(), signDoc: () => signDialog(), signaturesPane: pane,
    signLine: () => { const n = editor.state.selection.node; if (n?.attrs?.sigline) signDialog(editor.state.selection.from); else toast('Επίλεξε μια γραμμή υπογραφής.'); },
  });
  window.__grafidaSign = { canonical, verifyAll, signDocument, myKey, siglineSetup, signDialog, removeSignatures };
  editor.view.dom.addEventListener('dblclick', (e) => {
    const img = e.target.closest('img'); if (!img) return; const pos = editor.view.posAtDOM(img.closest('[data-resize-container]') || img, 0); const n = editor.state.doc.nodeAt(pos);
    if (n?.attrs.sigline) { e.preventDefault(); e.stopPropagation(); signDialog(pos); }
  }, true);
  // δεξί κλικ / επεξεργασία ρύθμισης: Shift+διπλό κλικ
  editor.view.dom.addEventListener('dblclick', (e) => { if (!e.shiftKey) return; const img = e.target.closest('img'); if (!img) return; const pos = editor.view.posAtDOM(img.closest('[data-resize-container]') || img, 0); if (editor.state.doc.nodeAt(pos)?.attrs.sigline && !editor.state.doc.nodeAt(pos).attrs.sigline.signed) siglineSetup(pos); });
  window.addEventListener('doc-opened', (e) => setTimeout(async () => { opcSigned = false; await refresh(true); if (/\.(docx|docm)$/i.test(e.detail?.name || '') && !(state.page.signatures || []).length) verifyOpc(e.detail?.data); }, 60));
  commands.signWindows = () => winSign('');
  window.addEventListener('doc-new', () => { $('#sigBar')?.remove(); updateStatus([]); });
  // κάρτα Πληροφορίες → Προστασία: «Προσθήκη ψηφιακής υπογραφής»
  const pm = $('#protectMenu'); pm?.insertAdjacentHTML('beforeend', '<button data-cmd="signDoc"><b>Προσθήκη ψηφιακής υπογραφής</b><br><small>Διασφάλιση της ακεραιότητας του εγγράφου με μια αόρατη ψηφιακή υπογραφή.</small></button><button data-cmd="signaturesPane"><b>Προβολή υπογραφών</b><br><small>Έλεγχος των υπογραφών του εγγράφου.</small></button>');
  // Εισαγωγή → η υπάρχουσα «Γραμμή υπογραφής» με μενού
  const btn = $('[data-panel="insert"] [data-cmd="signature"]');
  if (btn) btn.title = 'Γραμμή υπογραφής: εισαγωγή γραμμής για ψηφιακή υπογραφή (διπλό κλικ για υπογραφή)';
  icons();
}
