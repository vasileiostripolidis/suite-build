// Μακροεντολές VBA όπως στο Excel: απενεργοποιημένες από προεπιλογή (γραμμή «Ενεργοποίηση περιεχομένου»),
// αξιόπιστα αρχεία, διάλογος «Μακροεντολές» (Alt+F8), επεξεργαστής Visual Basic (Alt+F11), Workbook_Open/Auto_Open,
// αποθήκευση σε .xlsm. Ο διερμηνέας αγγίζει ΜΟΝΟ το βιβλίο: δεν υπάρχει πρόσβαση σε αρχεία, δίκτυο ή σύστημα.
import { S, $, sheet, toast, on, emit, commands } from './state.js';
import { render, renderNow, invalidateGeom, displayText } from './grid.js';
import { dialog } from './dialogs.js';
import { selectRange, currentRegion, dataChanged } from './sel.js';
import { styleAt, cssFont } from '../core/styles.js';
import { workbookToJSON } from '../core/serialize.js';
import { offsetRefs } from '../engine/refedit.js';
import { sortRange } from '../core/sorting.js';
import { hashPassword, checkPassword } from '../core/protect.js';
import { key } from '../engine/address.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const store = { get: (k, d) => { try { const v = localStorage.getItem('xls.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } }, set: (k, v) => { try { localStorage.setItem('xls.' + k, JSON.stringify(v)); } catch { /* */ } } };
export const macroMode = () => store.get('macroMode', 'notify'); // notify | disableAll | enableAll
const vba = () => S.wb?.vba || null;
export const hasCode = (wb = S.wb) => !!wb?.vba?.modules?.some((m) => /^\s*(Public\s+|Private\s+)?(Sub|Function)\s/im.test(m.code || ''));
const trusted = () => store.get('trustedFiles', []);

/* ---------- εκτέλεση ---------- */
let running = false; const immediate = [];
async function interp() {
  const [{ Interp, VbaError }, { createExcel }] = await Promise.all([import('../vba/interp.js'), import('../vba/excelom.js')]);
  const wb = S.wb;
  const X = createExcel({
    wb, active: () => S.si, setActive: (si) => { if (si !== S.si) commands.activateSheet(si); }, sel: () => S.sel,
    select: (si, g) => { if (si !== S.si) commands.activateSheet(si); selectRange(g.r1, g.c1, g.r2, g.c2); },
    status: (t) => toast(t), changed: (geom) => { if (geom) invalidateGeom(wb.sheets[S.si]); dirty = true; },
    userName: () => store.get('user', '') || S.osUser || 'Χρήστης', fileName: () => S.file?.name || $('#docName')?.textContent || 'Βιβλίο1', filePath: () => S.file?.path || '',
    isDirty: () => !!S.dirty, save: () => commands.save?.(), runMacro: (n, a) => runMacro(n, a, true), calculate: () => wb.recalcAll(),
    inputBox, displayText: (si, r, c) => { const sh = wb.sheets[si]; const st = styleAt(wb, sh, r, c); const v = wb.getValue(si, r, c); return v == null ? '' : displayText(v, st, 1e6, cssFont(st)).text; },
    offsetFormula: (f, dr, dc) => '=' + offsetRefs(f.slice(1), dr, dc),
    currentRegion: (si, r, c) => { const keep = S.si; S.si = si; try { return currentRegion(r, c); } finally { S.si = keep; } },
    copyRange: (si, g, dsi, r0, c0) => { const cells = []; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) cells.push([r, c, wb.sheets[si].cells.get(key(r, c))]); wb.transact(() => { for (const [r, c, cell] of cells) { const tr = r0 + r - g.r1; const tc = c0 + c - g.c1; if (!cell) { wb.setCell(dsi, tr, tc, { v: null, f: null, s: 0 }); continue; } if (cell.f != null) { wb.setInput(dsi, tr, tc, '=' + offsetRefs(cell.f, tr - r, tc - c)); const n = wb.sheets[dsi].cells.get(key(tr, tc)); if (n) n.s = cell.s; } else wb.setCell(dsi, tr, tc, { v: cell.v, f: null, s: cell.s || 0 }); } }); dirty = true; },
    shiftCells: (si, g, dir) => { const full = (g.c1 === 0 && g.c2 === 16383) || (g.r1 === 0 && g.r2 === 1048575); if (!full) throw new VbaError('Από μακροεντολή υποστηρίζεται εισαγωγή/διαγραφή ολόκληρων γραμμών ή στηλών (EntireRow/EntireColumn).', 1004); const rowsMode = g.c1 === 0 && g.c2 === 16383; const n = rowsMode ? g.r2 - g.r1 + 1 : g.c2 - g.c1 + 1; wb.shift(si, rowsMode ? 'row' : 'col', rowsMode ? g.r1 : g.c1, dir === 'down' || dir === 'right' ? n : -n); invalidateGeom(wb.sheets[si]); dirty = true; },
    autoFit: (si, g) => { if (si === S.si) { const cols = []; for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 300); c++) cols.push(c); import('./actions.js').then((A) => A.autoFitCols(cols)); } },
    merge: (si, g, on2) => { const sh = wb.sheets[si]; sh.merges = sh.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2); if (on2 && (g.r2 > g.r1 || g.c2 > g.c1)) sh.merges.push({ ...g }); dirty = true; },
    setLine: (si, axis, i, patch) => { const m = axis === 'row' ? wb.sheets[si].rows : wb.sheets[si].cols; const cur = { ...(m.get(i) || {}), ...patch }; for (const k of Object.keys(cur)) if (cur[k] == null || cur[k] === false) delete cur[k]; if (Object.keys(cur).length) m.set(i, cur); else m.delete(i); },
    sort: (si, g, keys, header) => { const tmp = { put: (s2, r, c, d) => wb.setCell(s2, r, c, d ? { v: d.f != null ? null : d.v ?? null, f: d.f ?? null, s: d.s || 0 } : { v: null, f: null, s: 0 }), change: (l, fn) => wb.transact(fn), capture() {}, capturePart() {}, setLine() {} }; sortRange(tmp, wb, si, g, keys, { header }); dirty = true; },
    structure: () => { if (wb.props.protection?.structure) throw new VbaError('Η δομή του βιβλίου εργασίας είναι προστατευμένη.', 1004); },
    renameSheet: (si, n) => { try { wb.renameSheet(si, n); } catch (e) { throw new VbaError(e.message, 1004); } dirty = true; },
    addSheet: (at) => { const name = wb.nextSheetName(); wb.addSheet(name, at); dirty = true; return wb.sheetIndex(name); },
    deleteSheet: (si) => { if (wb.sheets.length <= 1) throw new VbaError('Ένα βιβλίο πρέπει να έχει τουλάχιστον ένα φύλλο.', 1004); wb.deleteSheet(si); if (S.si >= wb.sheets.length) S.si = wb.sheets.length - 1; dirty = true; },
    protect: (si, pw) => { wb.sheets[si].props.protection = { on: true, pw: pw ? hashPassword(pw, { spin: 100000 }) : null, allow: wb.sheets[si].props.protection?.allow }; dirty = true; },
    unprotect: (si, pw) => { const p = wb.sheets[si].props.protection; if (p?.pw && !checkPassword(pw, p.pw)) throw new VbaError('Ο κωδικός πρόσβασης δεν είναι σωστός.', 1004); if (p) p.on = false; dirty = true; },
    protectBook: (pw) => { wb.props.protection = { structure: true, pw: pw ? hashPassword(String(pw)) : null }; dirty = true; },
    unprotectBook: (pw) => { const p = wb.props.protection; if (p?.pw && !checkPassword(String(pw ?? ''), p.pw)) throw new VbaError('Ο κωδικός πρόσβασης δεν είναι σωστός.', 1004); delete wb.props.protection; dirty = true; },
  });
  const host = { global: (n, args) => X.global(n, args), create: (t) => { throw new VbaError(`Η δημιουργία αντικειμένου «${t || ''}» δεν επιτρέπεται για λόγους ασφαλείας.`, 429); }, msgBox, inputBox, debugPrint: (t) => { immediate.push(String(t)); renderImmediate(); } };
  const I = new Interp(host); I.load(vba().modules); await I.init(); return I;
}
let dirty = false;
/** Εκτέλεση μακροεντολής. Όλες οι αλλαγές γίνονται ένα βήμα αναίρεσης. */
export async function runMacro(name, args = [], nested = false) {
  if (!vba() || !hasCode()) { toast('Δεν υπάρχουν μακροεντολές VBA σε αυτό το βιβλίο εργασίας.'); return; }
  if (!vba().enabled) { await dialog({ title: 'Microsoft Visual Basic for Applications', body: '<p style="max-width:420px">Δεν είναι δυνατή η εκτέλεση της μακροεντολής. Οι μακροεντολές σε αυτό το βιβλίο εργασίας είναι απενεργοποιημένες.</p><p class="fc-note">Πατήστε «Ενεργοποίηση περιεχομένου» στη γραμμή ασφαλείας ή αλλάξτε τις ρυθμίσεις στο Προγραμματιστής → Ασφάλεια μακροεντολών.</p>', cancel: null }); return; }
  if (nested) { const I = await interp(); return I.run(name, args); }
  if (running) return; running = true; dirty = false;
  const before = workbookToJSON(S.wb); const sel = { ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) };
  try { const I = await interp(); const r = await I.run(name, args); return r; }
  catch (e) {
    const line = e.vbLine ? ` (γραμμή ${e.vbLine})` : '';
    const r = await new Promise((res) => { dialog({ title: 'Microsoft Visual Basic for Applications', body: `<p><b>Σφάλμα εκτέλεσης «${e.num ?? 5}»:</b></p><p style="max-width:440px">${esc(e.message || String(e))}${line}</p>`, ok: 'Εντοπισμός σφαλμάτων', cancel: 'Τέλος' }).then(res); });
    if (r) openEditor(null, e.vbLine);
  } finally {
    running = false;
    if (dirty || JSON.stringify(before.sheets?.length) !== String(S.wb.sheets.length)) { const after = workbookToJSON(S.wb); S.doc.push({ type: 'snap', label: `Μακροεντολή ${name}`, before, after, sel }); }
    S.wb.recalcAll(); for (const sh of S.wb.sheets) invalidateGeom(sh); dataChanged(); S.cf?.invalidate(); emit('changed'); emit('sheets'); commands.renderTabs?.(); renderNow();
  }
}
async function runAuto() {
  if (!vba()?.enabled || !hasCode()) return;
  const { Interp } = await import('../vba/interp.js'); const I = new Interp({ global: () => undefined }); try { I.load(vba().modules); } catch { return; }
  for (const n of ['Workbook_Open', 'Auto_Open']) if (I.procs[n.toLowerCase()]) await runMacro(n);
}
const ICONS = { 16: '⛔', 32: '❓', 48: '⚠️', 64: 'ℹ️' };
async function msgBox(prompt, buttons = 0, title = 'Microsoft Excel') {
  const b = buttons & 7; const icon = ICONS[buttons & 0x70] || '';
  const sets = { 0: [['OK', 1]], 1: [['OK', 1], ['Άκυρο', 2]], 2: [['Ματαίωση', 3], ['Επανάληψη', 4], ['Παράβλεψη', 5]], 3: [['Ναι', 6], ['Όχι', 7], ['Άκυρο', 2]], 4: [['Ναι', 6], ['Όχι', 7]], 5: [['Επανάληψη', 4], ['Άκυρο', 2]] }[b] || [['OK', 1]];
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.innerHTML = `<form method="dialog"><div class="dlg-h">${esc(title)}</div><div class="dlg-b"><p style="white-space:pre-wrap;max-width:460px">${icon ? icon + ' ' : ''}${esc(prompt)}</p></div><div class="dlg-f">${sets.map(([l, v], i) => `<button class="pbtn${i === 0 ? ' primary' : ''}" value="${v}">${l}</button>`).join('')}</div></form>`;
    document.body.appendChild(d); d.addEventListener('close', () => { const v = +d.returnValue || (sets.some((s) => s[1] === 2) ? 2 : 1); d.remove(); $('#cellInput')?.focus(); resolve(v); }); d.showModal();
  });
}
async function inputBox(prompt, title = 'Microsoft Excel', def = '') { const r = await dialog({ title: esc(title), body: `<p style="white-space:pre-wrap;max-width:420px">${esc(prompt)}</p><input type="text" name="v" value="${esc(def)}" style="width:100%">` }); return r ? r.v : ''; }

/* ---------- ασφάλεια ---------- */
function bar() {
  $('#vbaBar')?.remove(); if (!vba() || !hasCode() || vba().enabled) return;
  const el = document.createElement('div'); el.id = 'vbaBar'; el.className = 'sec-bar';
  el.innerHTML = '<b>⚠ ΠΡΟΕΙΔΟΠΟΙΗΣΗ ΑΣΦΑΛΕΙΑΣ</b><span>Οι μακροεντολές έχουν απενεργοποιηθεί.</span><button class="pbtn" type="button" data-a="on">Ενεργοποίηση περιεχομένου</button><button class="btn ic" type="button" data-a="x" title="Κλείσιμο">×</button>';
  el.onclick = (e) => { const a = e.target.closest('[data-a]')?.dataset.a; if (a === 'on') enable(true); if (a === 'x') el.remove(); };
  $('#fbar').before(el);
}
async function enable(user) { if (!vba()) return; vba().enabled = true; $('#vbaBar')?.remove(); if (user && S.file?.path) store.set('trustedFiles', [...new Set([...trusted(), S.file.path])].slice(-200)); await runAuto(); }
/** Μετά το άνοιγμα αρχείου: ειδοποίηση ή ενεργοποίηση ανάλογα με τη ρύθμιση. */
export async function afterOpen() {
  $('#vbaBar')?.remove(); if (!vba()) return; vba().enabled = false; if (!hasCode()) return;
  const m = macroMode();
  if (m === 'enableAll' || (S.file?.path && trusted().includes(S.file.path))) return enable(false);
  if (m === 'notify') bar();
}
async function securityDialog() {
  const m = macroMode();
  const r = await dialog({ title: 'Κέντρο αξιοπιστίας — Ρυθμίσεις μακροεντολών', width: '520px', body: `${[['disableAll', 'Απενεργοποίηση όλων των μακροεντολών χωρίς ειδοποίηση'], ['notify', 'Απενεργοποίηση των μακροεντολών με ειδοποίηση (προτείνεται)'], ['enableAll', 'Ενεργοποίηση όλων των μακροεντολών (δεν συνιστάται)']].map(([k, l]) => `<label class="rad"><input type="radio" name="m" value="${k}"${m === k ? ' checked' : ''}> ${l}</label>`).join('')}
    <div class="fc-note" style="margin-top:8px">Οι μακροεντολές του XLS εκτελούνται σε απομονωμένο περιβάλλον: αλλάζουν μόνο το βιβλίο εργασίας και δεν έχουν πρόσβαση σε αρχεία, δίκτυο ή άλλα προγράμματα (Shell, CreateObject, Declare κ.λπ. απορρίπτονται).</div>
    <div class="fc-lbl" style="margin-top:10px">Αξιόπιστα αρχεία: ${trusted().length}</div><label class="rad"><input type="checkbox" name="clear"> Απαλοιφή της λίστας αξιόπιστων αρχείων</label>` });
  if (!r) return; store.set('macroMode', r.m); if (r.clear) store.set('trustedFiles', []); toast('Οι ρυθμίσεις μακροεντολών αποθηκεύτηκαν.');
}

/* ---------- διάλογος «Μακροεντολές» (Alt+F8) ---------- */
function procsOf() { const out = []; for (const m of vba()?.modules || []) for (const x of (m.code || '').matchAll(/^[ \t]*(?:Public\s+)?Sub\s+([\wͰ-Ͽ]+)\s*\(\s*\)/gim)) out.push({ name: x[1], mod: m.name }); return out; }
function removeProc(code, name) { const re = new RegExp(`^[ \\t]*(?:Public\\s+|Private\\s+)?(Sub|Function)\\s+${name}\\b[\\s\\S]*?^[ \\t]*End\\s+\\1[^\\n]*\\n?`, 'im'); return code.replace(re, ''); }
function ensureProject() { if (!S.wb.vba) S.wb.vba = { modules: [{ name: 'ThisWorkbook', type: 'document', code: '' }], enabled: true }; S.wb.vba.enabled = true; }
function changed() { emit('vbaChanged'); import('./files.js').then((F) => F.markDirty()); }
export const procList = () => procsOf().map((m) => m.name);
export async function macrosDialog() {
  const list = procsOf();
  let action = null;
  const r = await dialog({
    title: 'Μακροεντολή', width: '440px', ok: 'Εκτέλεση',
    body: `<label>Όνομα μακροεντολής:<input name="n" value="${esc(list[0]?.name || '')}" spellcheck="false"></label><select name="sel" size="9" style="width:100%">${list.map((m) => `<option value="${esc(m.name)}">${esc(m.name)}${m.mod !== 'Module1' ? ` <small>(${esc(m.mod)})</small>` : ''}</option>`).join('')}</select>
      <div class="cf-row"><button type="button" class="pbtn" data-a="edit">Επεξεργασία</button><button type="button" class="pbtn" data-a="create">Δημιουργία</button><button type="button" class="pbtn" data-a="del">Διαγραφή</button></div>
      <div class="fc-note">${!hasCode() ? 'Δεν υπάρχουν μακροεντολές σε αυτό το βιβλίο εργασίας.' : vba().enabled ? 'Οι μακροεντολές είναι ενεργοποιημένες για αυτό το βιβλίο.' : 'Οι μακροεντολές είναι απενεργοποιημένες για αυτό το βιβλίο.'}</div>`,
    onOpen: (d) => { const s = d.querySelector('[name=sel]'); const n = d.querySelector('[name=n]'); if (list.length) s.selectedIndex = 0; s.onchange = () => { n.value = s.value; }; s.ondblclick = () => d.querySelector('.pbtn.primary').click(); d.querySelectorAll('[data-a]').forEach((b) => b.addEventListener('click', () => { action = b.dataset.a; n.value = n.value || s.value; d.querySelector('form').requestSubmit(); })); },
  });
  if (!r) return; const name = (r.n || '').trim();
  if (!action) return name ? runMacro(name) : undefined;
  if (action === 'edit' && name) return openEditor(name);
  if (action === 'create') { if (!/^[A-Za-z_Ͱ-Ͽ][\wͰ-Ͽ]*$/.test(name)) return toast('Δώστε έγκυρο όνομα μακροεντολής (γράμματα, αριθμοί, _).'); ensureProject(); let mod = vba().modules.find((m) => m.name === 'Module1'); if (!mod) { mod = { name: 'Module1', type: 'module', code: '' }; vba().modules.push(mod); } if (!new RegExp(`Sub\\s+${name}\\b`, 'i').test(mod.code)) mod.code = (mod.code.trimEnd() + `\n\nSub ${name}()\n    \nEnd Sub\n`).replace(/^\n+/, ''); changed(); return openEditor(name); }
  if (action === 'del' && name && vba()) { for (const m of vba().modules) m.code = removeProc(m.code, name); changed(); toast(`Η μακροεντολή «${name}» διαγράφηκε.`); }
}

/* ---------- επεξεργαστής Visual Basic (Alt+F11) ---------- */
function renderImmediate() { const el = $('#vbeImm'); if (el) { el.textContent = immediate.slice(-200).join('\n'); el.scrollTop = el.scrollHeight; } }
export function openEditor(procName = null, line = null) {
  ensureProject(); let cur = 0;
  if (procName) { const i = vba().modules.findIndex((m) => new RegExp(`(Sub|Function)\\s+${procName}\\b`, 'i').test(m.code)); if (i >= 0) cur = i; }
  else { let i = vba().modules.findIndex((m) => m.type === 'module'); if (i < 0) { vba().modules.push({ name: 'Module1', type: 'module', code: '' }); i = vba().modules.length - 1; } cur = i; }
  let el = $('#vbe');
  if (!el) {
    el = document.createElement('div'); el.id = 'vbe'; el.className = 'vbe';
    el.innerHTML = `<div class="vbe-head"><b>Microsoft Visual Basic for Applications — <span id="vbeTitle"></span></b><span class="grow"></span><button class="pbtn" id="vbeRun" title="Εκτέλεση της διαδικασίας στη θέση του δρομέα (F5)">▶ Εκτέλεση (F5)</button><button class="pbtn" id="vbeAdd">Νέα μονάδα</button><button class="pbtn" id="vbeDel">Κατάργηση μονάδας</button><button class="pbtn primary" id="vbeClose">Κλείσιμο</button></div>
      <div class="vbe-body"><div class="vbe-side"><div class="fc-note">Έργο VBA</div><div id="vbeMods"></div></div><div class="vbe-main"><textarea id="vbeCode" spellcheck="false"></textarea><div class="fc-note">Άμεσο (Debug.Print)</div><pre id="vbeImm"></pre></div></div>`;
    document.body.appendChild(el);
  }
  el.hidden = false; $('#vbeTitle').textContent = S.file?.name || $('#docName')?.textContent || 'Βιβλίο1';
  const code = $('#vbeCode'); const mods = $('#vbeMods');
  const draw = () => { mods.innerHTML = vba().modules.map((m, i) => `<button class="vbe-mod${i === cur ? ' on' : ''}" data-i="${i}">${m.type === 'document' ? '📄' : m.type === 'class' ? '🧩' : '📘'} ${esc(m.name)}</button>`).join(''); mods.querySelectorAll('[data-i]').forEach((b) => { b.onclick = () => { cur = +b.dataset.i; draw(); load(); }; }); };
  const load = () => { code.value = vba().modules[cur]?.code || ''; };
  code.oninput = () => { if (vba().modules[cur]) { vba().modules[cur].code = code.value; changed(); } };
  code.onkeydown = (e) => { if (e.key === 'Tab') { e.preventDefault(); code.setRangeText('    ', code.selectionStart, code.selectionEnd, 'end'); code.oninput(); } if (e.key === 'F5') { e.preventDefault(); $('#vbeRun').click(); } if (e.key === 'Escape') { e.preventDefault(); el.hidden = true; $('#cellInput').focus(); } };
  $('#vbeClose').onclick = () => { el.hidden = true; $('#cellInput').focus(); };
  $('#vbeAdd').onclick = () => { let k = 1; while (vba().modules.some((m) => m.name === 'Module' + k)) k++; vba().modules.push({ name: 'Module' + k, type: 'module', code: '' }); cur = vba().modules.length - 1; changed(); draw(); load(); code.focus(); };
  $('#vbeDel').onclick = () => { const m = vba().modules[cur]; if (!m || m.type === 'document') return toast('Οι μονάδες του βιβλίου και των φύλλων δεν καταργούνται.'); vba().modules.splice(cur, 1); cur = 0; changed(); draw(); load(); };
  $('#vbeRun').onclick = async () => { const before = code.value.slice(0, code.selectionStart); const m = [...before.matchAll(/^\s*(?:Public\s+|Private\s+)?Sub\s+([\wͰ-Ͽ]+)\s*\(\s*\)/gim)].pop() || code.value.match(/^\s*(?:Public\s+)?Sub\s+([\wͰ-Ͽ]+)\s*\(\s*\)/im); if (!m) return toast('Τοποθετήστε τον δρομέα μέσα σε μια Sub χωρίς παραμέτρους.'); vba().enabled = true; $('#vbaBar')?.remove(); await runMacro(m[1]); };
  draw(); load(); renderImmediate();
  if (line) { const lines = code.value.split('\n'); const pos = lines.slice(0, line - 1).join('\n').length + (line > 1 ? 1 : 0); code.focus(); code.setSelectionRange(pos, pos + (lines[line - 1] || '').length); } else code.focus();
}
on('fileOpened', () => afterOpen());
Object.assign(commands, { macros: macrosDialog, vbaEditor: () => openEditor(), macroSecurity: securityDialog, runMacro: (n) => runMacro(n) });
document.addEventListener('keydown', (e) => { if (e.altKey && !e.ctrlKey && (e.key === 'F8' || e.key === 'F11')) { e.preventDefault(); e.stopPropagation(); (e.key === 'F8' ? macrosDialog : () => openEditor())(); } }, true);
void sheet; void render;
