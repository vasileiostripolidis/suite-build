// Σχόλια (με απαντήσεις, όπως στο σύγχρονο Excel) και σημειώσεις (τα παλιά «σχόλια»).
// Μοντέλο: sheet.comments = Map(key(r,c) → { type:'note'|'thread', author, text, date, visible, w, h, done, replies:[{author,date,text}] })
import { S, $, sheet, toast, on, emit, commands } from './state.js';
import { render, onPaneDraw, cellRect, view, onAfterDraw } from './grid.js';
import { selectCell } from './sel.js';
import { key, keyRow, keyCol, colName } from '../engine/address.js';
import { denied } from './guard.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
export const userName = () => { try { return localStorage.getItem('xls.user') || S.osUser || 'Χρήστης'; } catch { return 'Χρήστης'; } };
const now = () => new Date().toISOString().replace(/Z$/, '');
const fmtDate = (d) => { try { return new Date(d.endsWith('Z') ? d : d + 'Z').toLocaleString('el-GR', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }); } catch { return d || ''; } };
const comments = () => sheet()?.comments || new Map();
export const commentAt = (r, c, sh = sheet()) => sh?.comments?.get(key(r, c)) || null;

/** Αλλαγή με αναίρεση. fn(map) */
function change(label, fn) { const si = S.si; S.doc.part(label, si, 'comments', () => { const sh = S.wb.sheets[si]; const m = new Map(sh.comments || []); fn(m); sh.comments = m; }, snapSel()); emit('changed'); render(); layout(); }

/* ---------- ενδείξεις στα κελιά ---------- */
onPaneDraw(({ ctx, z, rectIn }) => {
  if (!S.wb) return;
  for (const [k, cm] of comments()) {
    const r = keyRow(k); const c = keyCol(k); const rc = rectIn(r, c, r, c); if (!rc) continue;
    const s = Math.max(5, 6 * z);
    if (cm.type === 'thread') { ctx.fillStyle = cm.done ? '#9e9e9e' : '#7b4fd6'; ctx.beginPath(); ctx.moveTo(rc.x + rc.w - s * 1.5, rc.y + 1); ctx.lineTo(rc.x + rc.w - 1, rc.y + 1); ctx.lineTo(rc.x + rc.w - 1, rc.y + s * 1.5); ctx.closePath(); ctx.fill(); }
    else { ctx.fillStyle = '#e02020'; ctx.beginPath(); ctx.moveTo(rc.x + rc.w - s, rc.y + 1); ctx.lineTo(rc.x + rc.w - 1, rc.y + 1); ctx.lineTo(rc.x + rc.w - 1, rc.y + s); ctx.closePath(); ctx.fill(); }
  }
});

/* ---------- αναδυόμενα πλαίσια ---------- */
let layer = null; let hover = null; let editing = null; // editing: { si, k, el }
function ensureLayer() { if (!layer) { layer = document.createElement('div'); layer.className = 'cm-layer'; $('#gridWrap').appendChild(layer); } return layer; }
onAfterDraw(() => { if (S.wb) layout(); });
function boxPos(r, c, w) { const rc = cellRect(r, c); const V = view(); return { x: rc.x + rc.w + 12, y: Math.max(V.hh + 2, rc.y - 6), ax: rc.x + rc.w, ay: rc.y + 2, vis: rc.x + rc.w > V.hw && rc.y + rc.h > V.hh && rc.x < V.W && rc.y < V.H, w }; }
export function layout() {
  const L = ensureLayer(); const keep = new Set(); const showAll = !!S.showComments;
  for (const [k, cm] of comments()) {
    const id = `${S.si}:${k}`; const isEdit = editing && editing.id === id; const isHover = hover === id;
    const show = isEdit || isHover || (cm.type === 'note' && (cm.visible || showAll)) || (cm.type === 'thread' && showAll && false);
    if (!show) continue; keep.add(id);
    let el = L.querySelector(`[data-id="${CSS.escape(id)}"]`);
    const r = keyRow(k); const c = keyCol(k); const p = boxPos(r, c, cm.w || 200);
    if (!el) { el = document.createElement('div'); el.dataset.id = id; L.appendChild(el); }
    if (!isEdit) fillBox(el, cm, r, c);
    el.className = `cm-box cm-${cm.type}${isEdit ? ' edit' : ''}`; el.hidden = !p.vis && !isEdit;
    Object.assign(el.style, { left: p.x + 'px', top: p.y + 'px', width: (cm.type === 'note' ? cm.w || 180 : 280) + 'px' });
    if (cm.type === 'note') el.style.height = isEdit ? '' : (cm.h ? cm.h + 'px' : '');
    let ln = L.querySelector(`[data-line="${CSS.escape(id)}"]`); if (!ln) { ln = document.createElement('div'); ln.dataset.line = id; ln.className = 'cm-line'; L.appendChild(ln); }
    const dx = p.x - p.ax; const dy = p.y + 8 - p.ay; ln.hidden = el.hidden || cm.type === 'thread'; Object.assign(ln.style, { left: p.ax + 'px', top: p.ay + 'px', width: Math.hypot(dx, dy) + 'px', transform: `rotate(${Math.atan2(dy, dx)}rad)` });
  }
  if (editing) { keep.add(editing.id); const el = L.querySelector(`[data-id="${CSS.escape(editing.id)}"]`); const [, k] = editing.id.split(':'); if (el && !comments().has(+k)) { const p = boxPos(keyRow(+k), keyCol(+k), 200); Object.assign(el.style, { left: p.x + 'px', top: p.y + 'px', width: el.classList.contains('cm-thread') ? '280px' : '180px' }); } }
  for (const el of [...L.children]) { const id = el.dataset.id || el.dataset.line; if (!keep.has(id)) el.remove(); }
}
function fillBox(el, cm, r, c) {
  const sig = JSON.stringify(cm); if (el.dataset.sig === sig) return; el.dataset.sig = sig;
  if (cm.type === 'note') { el.innerHTML = `<div class="cm-author">${esc(cm.author)}:</div><div class="cm-text">${esc(cm.text).replace(/\n/g, '<br>')}</div>`; return; }
  el.innerHTML = `<div class="cm-head"><b>${esc(cm.author)}</b><span>${esc(fmtDate(cm.date))}</span>${cm.done ? '<span class="cm-done">Επιλύθηκε</span>' : ''}</div><div class="cm-text">${esc(cm.text).replace(/\n/g, '<br>')}</div>${(cm.replies || []).map((x) => `<div class="cm-reply"><div class="cm-head"><b>${esc(x.author)}</b><span>${esc(fmtDate(x.date))}</span></div><div class="cm-text">${esc(x.text).replace(/\n/g, '<br>')}</div></div>`).join('')}<div class="cm-cell">${colName(c)}${r + 1}</div>`;
}
// εμφάνιση με το ποντίκι πάνω από κελί με σχόλιο
document.addEventListener('mousemove', (e) => {
  if (!S.wb || editing) return; const g = $('#gridScroll'); if (!g) return; const rect = g.getBoundingClientRect();
  if (e.clientX < rect.left || e.clientY < rect.top || e.clientX > rect.right || e.clientY > rect.bottom) { if (hover && !e.target.closest('.cm-box')) { hover = null; layout(); } return; }
  const x = e.clientX - rect.left; const y = e.clientY - rect.top; let found = null;
  for (const [k] of comments()) { const rc = cellRect(keyRow(k), keyCol(k)); if (x >= rc.x && x <= rc.x + rc.w && y >= rc.y && y <= rc.y + rc.h) { found = `${S.si}:${k}`; break; } }
  if (found !== hover) { hover = found; layout(); }
}, { passive: true });
on('sheetChanged', () => { hover = null; closeEdit(false); layout(); });

/* ---------- επεξεργασία ---------- */
function closeEdit(commitIt = true) { if (!editing) return; const ed = editing; editing = null; if (commitIt) ed.commit?.(); layout(); $('#cellInput')?.focus(); }
/** Νέα σημείωση ή επεξεργασία της υπάρχουσας. */
export function editNote(r = S.sel.r, c = S.sel.c) {
  if (denied('objects')) return;
  const k = key(r, c); const cur = commentAt(r, c); if (cur && cur.type === 'thread') { toast('Το κελί έχει σχόλιο· χρησιμοποιήστε «Απάντηση».'); return openThread(r, c); }
  const id = `${S.si}:${k}`; hover = null; closeEdit(); const L = ensureLayer();
  const el = document.createElement('div'); el.dataset.id = id; el.className = 'cm-box cm-note edit'; L.appendChild(el);
  const author = cur?.author || userName();
  el.innerHTML = `<div class="cm-author">${esc(author)}:</div><textarea spellcheck="true">${esc(cur?.text || '')}</textarea>`;
  const ta = el.querySelector('textarea');
  editing = { id, commit: () => { const t = ta.value; if (!cur && !t.trim()) return; if (cur && t === cur.text) return; change(cur ? 'Επεξεργασία σημείωσης' : 'Νέα σημείωση', (m) => { m.set(k, { ...(cur || {}), type: 'note', author, text: t, date: cur?.date || now() }); }); } };
  layout(); setTimeout(() => { ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length); }, 0);
  ta.addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); closeEdit(true); } });
  ta.addEventListener('blur', () => setTimeout(() => { if (editing?.id === id && !el.contains(document.activeElement)) closeEdit(true); }, 120));
}
/** Νέο σχόλιο (νήμα) ή άνοιγμα του υπάρχοντος για απάντηση. */
export function openThread(r = S.sel.r, c = S.sel.c) {
  if (denied('objects')) return;
  const k = key(r, c); const cur = commentAt(r, c); if (cur && cur.type === 'note') return editNote(r, c);
  const id = `${S.si}:${k}`; hover = null; closeEdit(); const L = ensureLayer();
  const el = document.createElement('div'); el.dataset.id = id; el.className = 'cm-box cm-thread edit'; L.appendChild(el);
  const draw = () => {
    const cm = commentAt(r, c);
    el.innerHTML = (cm ? `<div class="cm-head"><b>${esc(cm.author)}</b><span>${esc(fmtDate(cm.date))}</span><button class="btn ic" data-a="more" title="Περισσότερες ενέργειες">⋯</button></div><div class="cm-text">${esc(cm.text).replace(/\n/g, '<br>')}</div>${(cm.replies || []).map((x) => `<div class="cm-reply"><div class="cm-head"><b>${esc(x.author)}</b><span>${esc(fmtDate(x.date))}</span></div><div class="cm-text">${esc(x.text).replace(/\n/g, '<br>')}</div></div>`).join('')}${cm.done ? '<div class="cm-done">Το νήμα επιλύθηκε</div>' : ''}` : `<div class="cm-head"><b>${esc(userName())}</b></div>`)
      + (cm?.done ? '<div class="cm-actions"><button class="pbtn" data-a="reopen">Εκ νέου άνοιγμα</button></div>' : `<textarea placeholder="${cm ? 'Απάντηση…' : 'Ξεκινήστε μια συζήτηση…'}" spellcheck="true"></textarea><div class="cm-actions"><button class="pbtn" data-a="cancel">Άκυρο</button><button class="pbtn primary" data-a="post">${cm ? 'Απάντηση' : 'Δημοσίευση'}</button></div>`);
    setTimeout(() => el.querySelector('textarea')?.focus(), 0);
  };
  editing = { id, commit: null }; layout(); draw();
  el.addEventListener('mousedown', (e) => e.stopPropagation());
  el.addEventListener('click', (e) => {
    const b = e.target.closest('[data-a]'); if (!b) return; const a = b.dataset.a; const cm = commentAt(r, c);
    if (a === 'cancel') return closeEdit(false);
    if (a === 'post') { const t = el.querySelector('textarea').value.trim(); if (!t) return; change(cm ? 'Απάντηση σε σχόλιο' : 'Νέο σχόλιο', (m) => { if (cm) m.set(k, { ...cm, replies: [...(cm.replies || []), { author: userName(), date: now(), text: t }] }); else m.set(k, { type: 'thread', author: userName(), date: now(), text: t, replies: [], id: guid() }); }); draw(); return; }
    if (a === 'reopen') { change('Εκ νέου άνοιγμα νήματος', (m) => m.set(k, { ...cm, done: false })); draw(); return; }
    if (a === 'more') { import('./menus.js').then(({ showMenu }) => { const rr = b.getBoundingClientRect(); showMenu(rr.left, rr.bottom, [{ label: 'Επίλυση νήματος', icon: 'check', fn: () => { change('Επίλυση νήματος', (m) => m.set(k, { ...cm, done: true })); draw(); } }, { label: 'Επεξεργασία σχολίου', icon: 'pencil', fn: async () => { const { dialog } = await import('./dialogs.js'); const res = await dialog({ title: 'Επεξεργασία σχολίου', body: `<textarea name="t" rows="5" style="width:360px">${esc(cm.text)}</textarea>` }); if (res && res.t.trim()) { change('Επεξεργασία σχολίου', (m) => m.set(k, { ...cm, text: res.t })); draw(); } } }, '-', { label: 'Διαγραφή νήματος', icon: 'trash-2', fn: () => { change('Διαγραφή σχολίου', (m) => m.delete(k)); closeEdit(false); } }]); }); }
  });
  el.addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); closeEdit(false); } if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); el.querySelector('[data-a=post]')?.click(); } });
}
document.addEventListener('mousedown', (e) => { if (editing && !e.target.closest('.cm-box') && !e.target.closest('.menu,dialog')) closeEdit(true); }, true);
const guid = () => '{' + 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (ch) => { const v = Math.floor(Math.random() * 16); return (ch === 'x' ? v : (v & 3) | 8).toString(16).toUpperCase(); }) + '}';

/* ---------- εντολές ---------- */
function deleteSel() { if (denied('objects')) return; const ks = []; for (const g of S.sel.ranges) for (const [k] of comments()) { const r = keyRow(k); const c = keyCol(k); if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) ks.push(k); } if (!ks.length) return toast('Δεν υπάρχει σχόλιο ή σημείωση στην επιλογή.'); change('Διαγραφή σχολίου', (m) => ks.forEach((k) => m.delete(k))); closeEdit(false); }
function step(dir, type) {
  const list = [...comments().entries()].filter(([, cm]) => !type || cm.type === type).map(([k]) => k).sort((a, b) => (keyRow(a) - keyRow(b)) || (keyCol(a) - keyCol(b)));
  if (!list.length) return toast('Δεν υπάρχουν σχόλια στο φύλλο.'); const cur = key(S.sel.r, S.sel.c);
  const k = dir > 0 ? list.find((x) => x > cur) ?? list[0] : [...list].reverse().find((x) => x < cur) ?? list[list.length - 1];
  selectCell(keyRow(k), keyCol(k)); const cm = comments().get(k); if (cm.type === 'thread') openThread(keyRow(k), keyCol(k)); else { hover = `${S.si}:${k}`; layout(); }
}
function toggleNote() { const cm = commentAt(S.sel.r, S.sel.c); if (!cm || cm.type !== 'note') return toast('Το κελί δεν έχει σημείωση.'); change(cm.visible ? 'Απόκρυψη σημείωσης' : 'Εμφάνιση σημείωσης', (m) => m.set(key(S.sel.r, S.sel.c), { ...cm, visible: !cm.visible })); }
function convertNotes() { const notes = [...comments().entries()].filter(([, cm]) => cm.type === 'note'); if (!notes.length) return toast('Δεν υπάρχουν σημειώσεις στο φύλλο.'); change('Μετατροπή σε σχόλια', (m) => { for (const [k, cm] of notes) m.set(k, { type: 'thread', author: cm.author, date: cm.date || now(), text: cm.text, replies: [], id: guid() }); }); toast(`Μετατράπηκαν ${notes.length} σημειώσεις σε σχόλια.`); }
Object.assign(commands, {
  newComment: () => openThread(), newNote: () => editNote(), editNote: () => editNote(), deleteComment: deleteSel,
  prevComment: () => step(-1), nextComment: () => step(1), prevNote: () => step(-1, 'note'), nextNote: () => step(1, 'note'),
  toggleNote, showAllComments: () => { S.showComments = !S.showComments; layout(); emit('showComments'); }, convertNotes,
});
