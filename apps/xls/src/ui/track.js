// Αναθεώρηση → Παρακολούθηση αλλαγών: ενεργοποίηση, επισήμανση στο πλέγμα (μπλε περίγραμμα + τρίγωνο,
// με αναδυόμενη περιγραφή), Αποδοχή/Απόρριψη, και Ιστορικό σε νέο φύλλο.
import { S, $, sheet, toast, on, emit, commands } from './state.js';
import { render, onPaneDraw, cellRect } from './grid.js';
import { dialog } from './dialogs.js';
import { selectCell } from './sel.js';
import { activateSheet, renderTabs } from './sheets.js';
import { userName } from './comments.js';
import { Doc } from '../core/doc.js';
import { intern } from '../core/styles.js';
import { recordEntry, undoEntry, redoEntry, pending, resolve, showVal, historyRows, trackOn } from '../core/track.js';
import { colName, key, keyRow, keyCol } from '../engine/address.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
let quiet = false; // κατά την απόρριψη δεν καταγράφονται νέες αναθεωρήσεις
Doc.hooks.push((doc, e, kind) => {
  if (doc.wb !== S.wb) return;
  if (kind === 'push') { if (!quiet) recordEntry(doc.wb, e, userName()); }
  else if (kind === 'undo') undoEntry(doc.wb, e); else redoEntry(doc.wb, e);
  syncButtons();
});
const fmtTime = (t) => { const d = new Date(t); return isNaN(d) ? '' : d.toLocaleString('el-GR', { day: 'numeric', month: 'numeric', year: 'numeric', hour: '2-digit', minute: '2-digit' }); };
const describe = (g) => `${esc(g.user)}, ${esc(fmtTime(g.time))}:<br>Αλλαγή κελιού ${g.sheet !== sheet().name ? esc(g.sheet) + '!' : ''}${colName(g.c)}${g.r + 1} από «${esc(showVal(g.old))}» σε «${esc(showVal(g.now))}».`;

/* ---------- επισήμανση ---------- */
let marks = new Map(); // key → ομάδα αλλαγών για το τρέχον φύλλο
function refreshMarks() { marks = new Map(); const t = S.wb?.props.track; if (!t?.on || t.highlight === false) return; for (const g of pending(S.wb, sheet().name)) marks.set(key(g.r, g.c), g); }
on('changed', () => { refreshMarks(); }); on('sheetChanged', () => { refreshMarks(); syncButtons(); }); on('bookReady', () => { refreshMarks(); syncButtons(); });
onPaneDraw(({ ctx, rectIn, print }) => {
  if (print || !marks.size) return;
  ctx.save(); ctx.strokeStyle = '#2b5797'; ctx.fillStyle = '#2b5797'; ctx.lineWidth = 1.5;
  for (const [k] of marks) {
    const rc = rectIn(keyRow(k), keyCol(k), keyRow(k), keyCol(k)); if (!rc) continue;
    ctx.strokeRect(rc.x + 1, rc.y + 1, rc.w - 3, rc.h - 3);
    ctx.beginPath(); ctx.moveTo(rc.x + 1, rc.y + 1); ctx.lineTo(rc.x + 8, rc.y + 1); ctx.lineTo(rc.x + 1, rc.y + 8); ctx.closePath(); ctx.fill();
  }
  ctx.restore();
});
let tip = null;
document.addEventListener('mousemove', (e) => {
  if (!marks.size || S.editing) { tip?.remove(); tip = null; return; }
  const g = $('#gridScroll'); if (!g) return; const R = g.getBoundingClientRect(); const x = e.clientX - R.left; const y = e.clientY - R.top;
  let found = null; if (x >= 0 && y >= 0 && x <= R.width && y <= R.height) for (const [k, grp] of marks) { const rc = cellRect(keyRow(k), keyCol(k)); if (x >= rc.x && x <= rc.x + rc.w && y >= rc.y && y <= rc.y + rc.h) { found = grp; break; } }
  if (!found || sheet().comments?.has(key(found.r, found.c))) { tip?.remove(); tip = null; return; }
  if (!tip) { tip = document.createElement('div'); tip.className = 'track-tip'; document.body.appendChild(tip); }
  const rc = cellRect(found.r, found.c); tip.innerHTML = describe(found); tip.style.left = R.left + rc.x + rc.w + 6 + 'px'; tip.style.top = R.top + rc.y + 'px';
}, { passive: true });

/* ---------- εντολές ---------- */
function syncButtons() { const on_ = !!S.wb && trackOn(S.wb); $('#trackToggle')?.classList.toggle('on', on_); const n = on_ ? pending(S.wb).length : 0; const b = $('#trackReview'); if (b) b.disabled = !n; }
export async function trackToggle() {
  const t = S.wb.props.track;
  if (t?.on) {
    const n = pending(S.wb).length;
    const r = await dialog({ title: 'Παρακολούθηση αλλαγών', body: `<p>Η απενεργοποίηση της παρακολούθησης διαγράφει το ιστορικό αλλαγών${n ? ` και αποδέχεται τις ${n} εκκρεμείς αλλαγές` : ''}. Συνέχεια;</p>`, ok: 'Απενεργοποίηση' });
    if (!r) return; delete S.wb.props.track;
  } else S.wb.props.track = { on: true, highlight: true, seq: 0, revs: [] };
  S.doc.touch(); refreshMarks(); syncButtons(); render();
  toast(S.wb.props.track ? 'Η παρακολούθηση αλλαγών είναι ενεργή. Οι αλλαγές σε κελιά επισημαίνονται με μπλε.' : 'Η παρακολούθηση αλλαγών απενεργοποιήθηκε.');
}
export async function trackHighlight() {
  const t = S.wb.props.track || {};
  const r = await dialog({
    title: 'Επισήμανση αλλαγών', width: '420px',
    body: `<label class="rad"><input type="checkbox" name="on"${t.on ? ' checked' : ''}> Παρακολούθηση αλλαγών κατά την επεξεργασία</label>
      <label class="rad"><input type="checkbox" name="hl"${t.highlight !== false ? ' checked' : ''}> Επισήμανση αλλαγών στην οθόνη</label>
      <label class="rad"><input type="checkbox" name="hist"> Λίστα αλλαγών σε νέο φύλλο</label>`,
  });
  if (!r) return;
  if (r.on !== !!t.on) { if (r.on) S.wb.props.track = { on: true, highlight: r.hl, seq: 0, revs: [] }; else { delete S.wb.props.track; } }
  else if (S.wb.props.track) S.wb.props.track.highlight = r.hl;
  S.doc.touch(); refreshMarks(); syncButtons(); render();
  if (r.hist) trackHistory();
}
export function trackHistory() {
  if (!trackOn(S.wb) || !S.wb.props.track.revs?.length) return toast('Δεν υπάρχουν καταγεγραμμένες αλλαγές.');
  const rows = historyRows(S.wb, colName); let name = 'Ιστορικό'; for (let i = 2; S.wb.sheetIndex(name) >= 0; i++) name = 'Ιστορικό ' + i;
  quiet = true;
  try {
    S.doc.structural('Ιστορικό αλλαγών', () => {
      const si = S.wb.sheets.length; const sh = S.wb.addSheet(name, si);
      const bold = intern(S.wb, { font: { b: true }, fill: { color: '#dde6f2' } });
      rows.forEach((row, r) => row.forEach((v, c) => { if (v !== '' && v != null) S.wb.setCell(si, r, c, { v, f: null, s: r === 0 ? bold : 0 }); }));
      [12, 11, 7, 14, 16, 12, 9, 18, 18, 10].forEach((w, c) => sh.cols.set(c, { w: w * 7 + 5 }));
      sh.props.freeze = { r: 1, c: 0 };
    });
  } finally { quiet = false; }
  S.si = -1; activateSheet(S.wb.sheetIndex(name)); renderTabs(); emit('changed');
  toast('Το φύλλο «' + name + '» δείχνει όλες τις καταγεγραμμένες αλλαγές.');
}
function rejectGroup(g) {
  const si = S.wb.sheetIndex(g.sheet); if (si < 0) return;
  const cur = S.wb.sheets[si].cell(g.r, g.c);
  quiet = true;
  try { S.doc.change('Απόρριψη αλλαγής', () => S.doc.put(si, g.r, g.c, g.old ? { v: g.old.v, f: g.old.f, s: cur?.s || 0 } : cur?.s ? { v: null, f: null, s: cur.s } : null)); } finally { quiet = false; }
}
export async function trackReview() {
  if (!trackOn(S.wb)) return toast('Η παρακολούθηση αλλαγών δεν είναι ενεργή.');
  let list = pending(S.wb); if (!list.length) return toast('Δεν υπάρχουν αλλαγές για αποδοχή ή απόρριψη.');
  let i = 0;
  const d = document.createElement('dialog'); d.className = 'track-dlg';
  const show = () => {
    list = pending(S.wb); if (!list.length) { d.close(); toast('Ολοκληρώθηκε ο έλεγχος των αλλαγών.'); return; }
    i = Math.min(i, list.length - 1); const g = list[i];
    const si = S.wb.sheetIndex(g.sheet); if (si !== S.si) activateSheet(si); selectCell(g.r, g.c); render();
    d.querySelector('.tr-pos').textContent = `Αλλαγή ${i + 1} από ${list.length}`;
    d.querySelector('.tr-desc').innerHTML = describe(g) + (g.n > 1 ? `<br><small>(${g.n} διαδοχικές αλλαγές στο κελί)</small>` : '');
  };
  d.innerHTML = `<div class="dlg-h">Αποδοχή ή απόρριψη αλλαγών</div><div class="dlg-b"><div class="tr-pos fc-lbl"></div><div class="tr-desc"></div></div>
    <div class="dlg-f"><button class="pbtn" data-a="prev">‹</button><button class="pbtn" data-a="next">›</button><span style="flex:1"></span>
    <button class="pbtn primary" data-a="acc">Αποδοχή</button><button class="pbtn" data-a="rej">Απόρριψη</button><button class="pbtn" data-a="accAll">Αποδοχή όλων</button><button class="pbtn" data-a="rejAll">Απόρριψη όλων</button><button class="pbtn" data-a="close">Κλείσιμο</button></div>`;
  document.body.appendChild(d);
  d.addEventListener('click', (e) => {
    const a = e.target.closest('[data-a]')?.dataset.a; if (!a) return; const g = list[i];
    if (a === 'close') return d.close();
    if (a === 'prev') i = (i - 1 + list.length) % list.length; else if (a === 'next') i = (i + 1) % list.length;
    else if (a === 'acc') resolve(S.wb, g.ids, 'accept');
    else if (a === 'rej') { rejectGroup(g); resolve(S.wb, g.ids, 'reject'); }
    else if (a === 'accAll') resolve(S.wb, list.flatMap((x) => x.ids), 'accept');
    else if (a === 'rejAll') { for (const x of [...list].reverse()) { rejectGroup(x); resolve(S.wb, x.ids, 'reject'); } }
    if (a !== 'prev' && a !== 'next') { S.doc.touch(); emit('changed'); syncButtons(); }
    refreshMarks(); render(); show();
  });
  d.addEventListener('close', () => { d.remove(); $('#cellInput').focus(); });
  d.showModal(); show();
}
Object.assign(commands, { trackToggle, trackHighlight, trackReview, trackHistory });
