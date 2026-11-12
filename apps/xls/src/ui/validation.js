// Επικύρωση δεδομένων: παράθυρο ρυθμίσεων, έλεγχος κατά την καταχώριση, αναπτυσσόμενες λίστες, μήνυμα εισαγωγής, κύκλωση μη έγκυρων.
import { isProtected } from './guard.js';
import { S, $, sheet, lastRange, toast, on, emit, commands } from './state.js';
import { render, onPaneDraw, cellRect } from './grid.js';
import { startEdit } from './editor.js';
import { selectCell } from './sel.js';
import { dialog } from './dialogs.js';
import { registerMenu, showMenu } from './menus.js';
import { subtractRanges } from './actions.js';
import { ruleAt, isValid, listItems, invalidCells } from '../core/validate.js';
import { parse } from '../engine/parser.js';
import { dateSerial, timeFrac } from '../engine/values.js';
import { colName, MAX_ROWS, MAX_COLS } from '../engine/address.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const TYPES = [['any', 'Οποιαδήποτε τιμή'], ['whole', 'Ακέραιος αριθμός'], ['decimal', 'Δεκαδικός αριθμός'], ['list', 'Λίστα'], ['date', 'Ημερομηνία'], ['time', 'Ώρα'], ['textLength', 'Μήκος κειμένου'], ['custom', 'Προσαρμογή']];
const OPS = [['between', 'μεταξύ'], ['notBetween', 'όχι μεταξύ'], ['equal', 'ίσο με'], ['notEqual', 'διάφορο του'], ['greaterThan', 'μεγαλύτερο από'], ['lessThan', 'μικρότερο από'], ['greaterThanOrEqual', 'μεγαλύτερο ή ίσο με'], ['lessThanOrEqual', 'μικρότερο ή ίσο με']];
const STYLES = [['stop', 'Διακοπή'], ['warning', 'Προειδοποίηση'], ['information', 'Πληροφορίες']];

/** Κείμενο χρήστη → τύπος: αριθμός, ημερομηνία (η/μ/εεεε), ώρα (ω:λ), «=τύπος». */
export function inputToFormula(t, type) {
  t = String(t ?? '').trim(); if (t === '') return '';
  if (t.startsWith('=')) return t.slice(1);
  let m;
  if (type === 'date' && (m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/.exec(t))) { const y = +m[3] < 100 ? 2000 + +m[3] : +m[3]; return String(dateSerial(y, +m[2], +m[1])); }
  if (type === 'time' && (m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(t))) return String(+timeFrac(+m[1], +m[2], +(m[3] || 0)).toFixed(10));
  const n = Number(t.replace(',', '.')); if (Number.isFinite(n)) return String(n);
  return '"' + t.replace(/"/g, '""') + '"';
}
function formulaToInput(f, type) {
  if (f == null || f === '') return '';
  if (/^-?[\d.]+(E[+-]?\d+)?$/i.test(f)) { const n = Number(f); if (type === 'date') { const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(n) * 86400000); return `${d.getUTCDate()}/${d.getUTCMonth() + 1}/${d.getUTCFullYear()}`; } if (type === 'time') { const s = Math.round((n - Math.floor(n)) * 86400); return `${Math.floor(s / 3600)}:${String(Math.floor((s % 3600) / 60)).padStart(2, '0')}`; } return f; }
  if (/^".*"$/s.test(f)) return f.slice(1, -1).replace(/""/g, '"');
  return '=' + f;
}

/* ---------- παράθυρο ---------- */
export async function validationDialog() {
  if (isProtected() && (toast('Η επικύρωση δεδομένων δεν αλλάζει σε προστατευμένο φύλλο.'), true)) return;
  const sh = sheet(); const cur = ruleAt(sh, S.sel.r, S.sel.c);
  // αν η επιλογή έχει διαφορετικούς κανόνες, ρωτάμε όπως το Excel
  const differs = sh.validations.some((v) => v !== cur && v.ranges.some((g) => S.sel.ranges.some((s) => !(g.r2 < s.r1 || g.r1 > s.r2 || g.c2 < s.c1 || g.c1 > s.c2))));
  let rule = cur && !differs ? JSON.parse(JSON.stringify(cur)) : { type: 'any', operator: 'between', formulas: ['', ''], allowBlank: true, dropdown: true, prompt: { show: true, title: '', text: '' }, error: { show: true, style: 'stop', title: '', text: '' } };
  if (differs) { const ok = await dialog({ title: 'Επικύρωση δεδομένων', body: '<div>Η επιλογή περιέχει κάποια κελιά χωρίς ρυθμίσεις επικύρωσης δεδομένων ή με διαφορετικές. Θέλετε να επεκταθεί η επικύρωση σε αυτά τα κελιά;</div>', ok: 'Ναι' }); if (!ok) return; }
  rule.formulas = (rule.formulas || ['', '']).map((f) => formulaToInput(f, rule.type)); rule.prompt ||= { show: true }; rule.error ||= { show: true, style: 'stop' };
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'dv-dlg';
    d.innerHTML = `<form method="dialog"><div class="dlg-h">Επικύρωση δεδομένων</div><div class="fc-tabs"><button type="button" data-t="set">Ρυθμίσεις</button><button type="button" data-t="prompt">Μήνυμα εισαγωγής</button><button type="button" data-t="error">Ειδοποίηση σφάλματος</button></div><div class="dlg-b dv-body"></div><div class="dlg-f"><button class="pbtn" type="button" data-clear style="margin-right:auto">Απαλοιφή όλων</button><button class="pbtn" type="button" data-x>Άκυρο</button><button class="pbtn primary" value="ok">OK</button></div></form>`;
    document.body.appendChild(d); const body = d.querySelector('.dv-body'); let tab = 'set'; let res = null;
    const P = {
      set: () => {
        const t = rule.type; const two = ['whole', 'decimal', 'date', 'time', 'textLength'].includes(t); const between = /between/i.test(rule.operator);
        const lbl = t === 'date' ? ['Ημερομηνία έναρξης:', 'Ημερομηνία λήξης:', 'Ημερομηνία:'] : t === 'time' ? ['Ώρα έναρξης:', 'Ώρα λήξης:', 'Ώρα:'] : t === 'textLength' ? ['Ελάχιστο:', 'Μέγιστο:', 'Μήκος:'] : ['Ελάχιστο:', 'Μέγιστο:', 'Τιμή:'];
        return `<div class="fc-lbl">Κριτήρια επικύρωσης</div><div class="dv-grid"><label>Επιτρέπονται:<select data-k="type">${TYPES.map(([v, l]) => `<option value="${v}"${v === t ? ' selected' : ''}>${l}</option>`).join('')}</select></label><label class="dv-chk"><input type="checkbox" data-k="allowBlank"${rule.allowBlank !== false ? ' checked' : ''}> Παράβλεψη κενών</label>
          ${two ? `<label>Δεδομένα:<select data-k="operator">${OPS.map(([v, l]) => `<option value="${v}"${v === rule.operator ? ' selected' : ''}>${l}</option>`).join('')}</select></label><span></span><label>${between ? lbl[0] : lbl[2]}<input data-k="f0" value="${esc(rule.formulas[0])}"></label><span></span>${between ? `<label>${lbl[1]}<input data-k="f1" value="${esc(rule.formulas[1])}"></label>` : ''}` : ''}
          ${t === 'list' ? `<label class="dv-chk"><input type="checkbox" data-k="dropdown"${rule.dropdown !== false ? ' checked' : ''}> Αναπτυσσόμενη λίστα στο κελί</label><span></span><label style="grid-column:1/3">Προέλευση (π.χ. Ναι,Όχι ή =$A$1:$A$10):<input data-k="f0" value="${esc(rule.formulas[0])}"></label>` : ''}
          ${t === 'custom' ? `<label style="grid-column:1/3">Τύπος:<input data-k="f0" value="${esc(rule.formulas[0] || '=')}"></label>` : ''}</div>`;
      },
      prompt: () => `<label class="dv-chk"><input type="checkbox" data-p="show"${rule.prompt.show !== false ? ' checked' : ''}> Εμφάνιση μηνύματος εισαγωγής όταν επιλέγεται το κελί</label><label>Τίτλος:<input data-p="title" value="${esc(rule.prompt.title || '')}" maxlength="32"></label><label>Μήνυμα εισαγωγής:<textarea data-p="text" rows="5" maxlength="255">${esc(rule.prompt.text || '')}</textarea></label>`,
      error: () => `<label class="dv-chk"><input type="checkbox" data-e="show"${rule.error.show !== false ? ' checked' : ''}> Εμφάνιση ειδοποίησης σφάλματος μετά την καταχώριση μη έγκυρων δεδομένων</label><label>Στυλ:<select data-e="style">${STYLES.map(([v, l]) => `<option value="${v}"${v === (rule.error.style || 'stop') ? ' selected' : ''}>${l}</option>`).join('')}</select></label><label>Τίτλος:<input data-e="title" value="${esc(rule.error.title || '')}" maxlength="32"></label><label>Μήνυμα σφάλματος:<textarea data-e="text" rows="5" maxlength="255">${esc(rule.error.text || '')}</textarea></label>`,
    };
    const show = (k) => { tab = k; d.querySelectorAll('.fc-tabs button').forEach((b) => b.classList.toggle('on', b.dataset.t === k)); body.innerHTML = P[k](); };
    body.addEventListener('input', (e) => { const t = e.target; if (t.dataset.k) { const k = t.dataset.k; if (k === 'f0' || k === 'f1') rule.formulas[+k[1]] = t.value; else if (t.type !== 'checkbox' && t.tagName !== 'SELECT') rule[k] = t.value; } if (t.dataset.p && t.type !== 'checkbox') rule.prompt[t.dataset.p] = t.value; if (t.dataset.e && t.type !== 'checkbox' && t.tagName !== 'SELECT') rule.error[t.dataset.e] = t.value; });
    body.addEventListener('change', (e) => { const t = e.target; if (t.dataset.k) { const k = t.dataset.k; if (t.type === 'checkbox') rule[k] = t.checked; else if (t.tagName === 'SELECT') { rule[k] = t.value; if (k === 'type') rule.formulas = ['', '']; show('set'); } } if (t.dataset.p && t.type === 'checkbox') rule.prompt.show = t.checked; if (t.dataset.e) { if (t.type === 'checkbox') rule.error.show = t.checked; else if (t.tagName === 'SELECT') rule.error.style = t.value; } });
    d.querySelector('.fc-tabs').addEventListener('click', (e) => { const b = e.target.closest('[data-t]'); if (b) show(b.dataset.t); });
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('[data-clear]').addEventListener('click', () => { res = 'clear'; d.close(); });
    d.querySelector('form').addEventListener('submit', (e) => {
      e.preventDefault();
      const t = rule.type; const two = ['whole', 'decimal', 'date', 'time', 'textLength'].includes(t); const between = /between/i.test(rule.operator);
      const need = t === 'list' || t === 'custom' ? 1 : two ? (between ? 2 : 1) : 0;
      for (let i = 0; i < need; i++) if (!String(rule.formulas[i] ?? '').trim() || rule.formulas[i] === '=') { toast(t === 'list' ? 'Συμπλήρωσε την προέλευση της λίστας.' : 'Συμπλήρωσε τις τιμές του κανόνα.'); show('set'); return; }
      const out = { ...rule }; out.formulas = rule.formulas.slice(0, need).map((x) => (t === 'list' && !String(x).startsWith('=') ? '"' + String(x).replace(/"/g, '""') + '"' : inputToFormula(x, t)));
      for (const f of out.formulas) { try { parse(String(f)); } catch (err) { toast('Η τιμή δεν είναι έγκυρη: ' + err.message); return; } }
      if (!two) delete out.operator;
      res = out; d.close();
    });
    d.addEventListener('close', () => { d.remove(); $('#cellInput').focus(); if (res) apply(res === 'clear' ? null : res); resolve(!!res); });
    d.showModal(); show('set');
  });
}
/** Εφαρμογή κανόνα (ή απαλοιφή) στην επιλογή. */
export function apply(rule) {
  const sh = sheet(); const sel = S.sel.ranges.map((g) => ({ ...g }));
  S.doc.part('Επικύρωση δεδομένων', S.si, 'validations', () => {
    const hit = (g) => sel.some((s) => !(g.r2 < s.r1 || g.r1 > s.r2 || g.c2 < s.c1 || g.c1 > s.c2));
    sh.validations = sh.validations.map((v) => ({ ...v, ranges: v.ranges.flatMap((g) => (hit(g) ? subtractRanges(g, sel) : [g])) })).filter((v) => v.ranges.length);
    if (rule && rule.type !== 'any' || rule && (rule.prompt?.text || rule.prompt?.title)) sh.validations.push({ ...rule, ranges: sel });
  }, snapSel());
  render(); emit('selection');
}

/* ---------- έλεγχος κατά την καταχώριση ---------- */
on('committed', async ({ si, r, c, all }) => {
  const sh = S.wb.sheets[si]; if (!sh.validations.length) return;
  const cells = all ? [] : [[r, c]];
  if (all) for (const g of S.sel.ranges) for (let rr = g.r1; rr <= Math.min(g.r2, g.r1 + 500); rr++) for (let cc = g.c1; cc <= Math.min(g.c2, g.c1 + 100); cc++) cells.push([rr, cc]);
  const bad = cells.find(([rr, cc]) => { const rule = ruleAt(sh, rr, cc); return rule && rule.error?.show !== false && !isValid(S.wb, si, rr, cc, rule); });
  if (!bad) return;
  const rule = ruleAt(sh, bad[0], bad[1]); const style = rule.error?.style || 'stop';
  const text = rule.error?.text || 'Αυτή η τιμή δεν ταιριάζει με τους περιορισμούς επικύρωσης δεδομένων που έχουν οριστεί για αυτό το κελί.';
  const title = rule.error?.title || 'XLS';
  const typed = S.wb.getInput(si, bad[0], bad[1]);
  const icon = style === 'stop' ? '⛔' : style === 'warning' ? '⚠️' : 'ℹ️';
  const buttons = style === 'stop' ? [['retry', 'Επανάληψη', true], ['cancel', 'Άκυρο']] : style === 'warning' ? [['yes', 'Ναι'], ['no', 'Όχι', true], ['cancel', 'Άκυρο']] : [['ok', 'OK', true], ['cancel', 'Άκυρο']];
  const ans = await alertBox(title, `<div class="dv-alert"><span>${icon}</span><div>${esc(text).replace(/\n/g, '<br>')}${style === 'warning' ? '<br><br>Θέλετε να συνεχίσετε;' : ''}</div></div>`, buttons);
  if (ans === 'yes' || ans === 'ok') return;
  S.doc.undo(); emit('changed'); render();
  if (ans === 'retry' || ans === 'no') { selectCell(bad[0], bad[1]); startEdit({ replace: true, text: typed }); }
});
function alertBox(title, body, buttons) {
  return new Promise((resolve) => {
    const d = document.createElement('dialog');
    d.innerHTML = `<form method="dialog"><div class="dlg-h">${esc(title)}</div><div class="dlg-b" style="max-width:440px">${body}</div><div class="dlg-f">${buttons.map(([v, l, p]) => `<button class="pbtn${p ? ' primary' : ''}" value="${v}">${l}</button>`).join('')}</div></form>`;
    document.body.appendChild(d); d.addEventListener('close', () => { const v = d.returnValue || 'cancel'; d.remove(); resolve(v); }); d.showModal(); d.querySelector('.primary')?.focus();
  });
}

/* ---------- αναπτυσσόμενη λίστα, μήνυμα εισαγωγής, κύκλοι ---------- */
export function openList(r = S.sel.r, c = S.sel.c) {
  const rule = ruleAt(sheet(), r, c); if (!rule || rule.type !== 'list' || rule.dropdown === false) return false;
  const items = listItems(S.wb, S.si, rule, r, c); if (!items.length) return true;
  const rc = cellRect(r, c); const gr = $('#gridScroll').getBoundingClientRect();
  const m = showMenu(gr.left + rc.x, gr.top + rc.y + rc.h, items.slice(0, 1000).map((t) => ({ label: esc(t), fn: () => { S.doc.change('Επιλογή από λίστα', () => S.doc.input(S.si, r, c, t)); emit('changed'); render(); } })));
  m.classList.add('dv-list'); m.style.minWidth = Math.max(rc.w, 120) + 'px'; return true;
}
onPaneDraw(({ ctx, z, rectIn, addButton, sheet: sh }) => {
  if (!sh.validations.length) return;
  const rule = ruleAt(sh, S.sel.r, S.sel.c);
  if (rule && rule.type === 'list' && rule.dropdown !== false && !S.editing) {
    const rc = rectIn(S.sel.r, S.sel.c, S.sel.r, S.sel.c);
    if (rc) { const s = Math.min(17 * z, rc.h); const x = rc.x + rc.w + 1; const y = rc.y + rc.h - s; ctx.fillStyle = '#f3f3f3'; ctx.fillRect(x, y, s, s); ctx.strokeStyle = '#a0a0a0'; ctx.strokeRect(Math.round(x) + 0.5, Math.round(y) + 0.5, Math.round(s) - 1, Math.round(s) - 1); ctx.fillStyle = '#444'; ctx.beginPath(); ctx.moveTo(x + s * 0.28, y + s * 0.42); ctx.lineTo(x + s * 0.72, y + s * 0.42); ctx.lineTo(x + s * 0.5, y + s * 0.66); ctx.fill(); addButton({ x, y, w: s, h: s, onClick: () => openList() }); }
  }
  if (S.circles?.si === S.si) for (const { r, c } of S.circles.list) { const rc = rectIn(r, c, r, c); if (!rc) continue; ctx.save(); ctx.strokeStyle = '#e00000'; ctx.lineWidth = 1.5; ctx.beginPath(); ctx.ellipse(rc.x + rc.w / 2, rc.y + rc.h / 2, rc.w / 2 + 3, rc.h / 2 + 2, 0, 0, Math.PI * 2); ctx.stroke(); ctx.restore(); }
});
let tip = null;
function showPrompt() {
  tip?.remove(); tip = null; if (S.editing) return;
  const rule = ruleAt(sheet(), S.sel.r, S.sel.c); if (!rule || rule.prompt?.show === false || (!rule.prompt?.title && !rule.prompt?.text)) return;
  const rc = cellRect(S.sel.r, S.sel.c); const gr = $('#gridScroll').getBoundingClientRect();
  tip = document.createElement('div'); tip.className = 'dv-tip'; tip.innerHTML = `${rule.prompt.title ? `<b>${esc(rule.prompt.title)}</b>` : ''}${rule.prompt.text ? `<div>${esc(rule.prompt.text).replace(/\n/g, '<br>')}</div>` : ''}`;
  tip.style.left = Math.min(innerWidth - 260, gr.left + rc.x + rc.w / 2) + 'px'; tip.style.top = Math.min(innerHeight - 120, gr.top + rc.y + rc.h + 6) + 'px'; document.body.appendChild(tip);
}
on('selection', () => { if (S.wb && sheet().validations.length) showPrompt(); else if (tip) { tip.remove(); tip = null; } });
on('sheetChanged', () => { tip?.remove(); tip = null; });
export function circleInvalid() { const list = invalidCells(S.wb, S.si); S.circles = { si: S.si, list }; render(); if (!list.length) toast('Δεν βρέθηκαν μη έγκυρα δεδομένα.'); else if (list.length >= 255) toast('Εμφανίζονται οι πρώτοι 255 κύκλοι.'); }
export function clearCircles() { S.circles = null; render(); }
on('changed', () => { if (S.circles) S.circles.list = invalidCells(S.wb, S.circles.si); });
// Alt+↓ ανοίγει τη λίστα
document.addEventListener('keydown', (e) => { if (e.altKey && e.key === 'ArrowDown' && document.activeElement?.id === 'cellInput' && !S.editing) { if (openList()) { e.preventDefault(); e.stopImmediatePropagation(); } } }, true);

registerMenu('validationMenu', () => [{ label: 'Επικύρωση δεδομένων…', icon: 'shield-check', fn: validationDialog }, { label: 'Κύκλωση μη έγκυρων δεδομένων', icon: 'circle-dashed', fn: circleInvalid }, { label: 'Απαλοιφή κύκλων επικύρωσης', fn: clearCircles }]);
Object.assign(commands, { validation: validationDialog });
void lastRange; void colName; void MAX_ROWS; void MAX_COLS;
