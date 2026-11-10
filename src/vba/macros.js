// Μακροεντολές VBA όπως στο Word: απενεργοποιημένες από προεπιλογή με ειδοποίηση («Ενεργοποίηση περιεχομένου»),
// αξιόπιστα έγγραφα/θέσεις, διάλογος Μακροεντολές (Alt+F8), επεξεργαστής Visual Basic (Alt+F11), AutoOpen/Document_Open,
// καταγραφή μακροεντολής σε VBA και αποθήκευση του έργου VBA στο .docm.
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import * as P from '../core/platform.js';

let vba = null; // { modules: [{name, type, code}], enabled, changed }
const hasCode = () => !!vba?.modules?.some((m) => /^\s*(Public\s+|Private\s+)?(Sub|Function)\s/im.test(m.code || ''));
const mode = () => store.get('macroMode', 'notify'); // notify | disableAll | enableAll
const trustedDocs = () => store.get('trustedDocs', []);
const inTrustedLoc = (p) => !!p && store.get('trustedLocations', []).some((t) => p.toLowerCase().startsWith(String(t).toLowerCase()));

/* ---------- εκτέλεση ---------- */
async function interp() {
  const [{ Interp, VbaError }, { createWord }, AXE] = await Promise.all([import('./interp.js'), import('./wordom.js'), import('../editor/activex.js')]);
  const W = createWord(editor, {
    dirty: () => setDirty(true), docName: () => state.name || 'Έγγραφο1', docPath: () => state.path || '', isDirty: () => !!state.dirty, setSaved: (v) => setDirty(!v),
    save: () => commands.save?.(), saveAs: () => commands.saveAs?.(), print: () => commands.printNow?.() || commands.print?.(), userName: () => store.get('user', '') || 'Χρήστης',
    status: (t) => toast(escHtml(t)), runMacro: (n, a) => runMacro(n, a, true), commands, bodySize: () => state.page.design?.bodySize || 11,
    prop: (k) => state.page.props?.[k] || '', setProp: (k, v) => { state.page.props = { ...(state.page.props || {}), [k]: v }; setDirty(true); },
    tracking: () => !!editor.storage.trackChanges?.enabled, setTracking: (v) => { if (editor.storage.trackChanges) editor.storage.trackChanges.enabled = v; commands.syncTrack?.(); },
    revisionCount: () => { let n = 0; editor.state.doc.descendants((x) => { if (x.marks?.some((m) => m.type.name === 'insertion' || m.type.name === 'deletion')) n++; }); return n; },
    commentCount: () => { let n = 0; editor.state.doc.descendants((x) => { if (x.marks?.some((m) => m.type.name === 'comment')) n++; }); return n; },
    pages: () => document.querySelectorAll('.ProseMirror [data-rm-pagination] > .rm-page-break').length || 1,
    tableCmd: (pos, cmd) => { editor.commands.setTextSelection(pos + 3); editor.commands[cmd]?.(); },
    styleIdByName: (n) => { const s = Object.entries(state.page.styles || {}).find(([, v]) => (v.name || '').toLowerCase() === String(n).toLowerCase()); return s ? s[0] : null; },
    styleName: (id) => (id && state.page.styles?.[id]?.name) || null,
  });
  const host = {
    global: (n, args) => {
      const ax = axObj(n); if (ax) return ax;
      const g = W.global(n, args);
      // ThisDocument.CheckBox1 / Me.CheckBox1
      if (/^(thisdocument|me|activedocument)$/i.test(n) && g && typeof g.vbGet === 'function' && !g.__axWrap) { const base = g; return { __axWrap: true, vbGet: (m, a, st) => axObj(m) || base.vbGet(m, a, st), vbSet: (m, v, a) => base.vbSet(m, v, a), vbIndex: base.vbIndex?.bind(base) }; }
      return g;
    },
    create: (t) => { throw new VbaError(`Η δημιουργία αντικειμένου «${t || ''}» δεν υποστηρίζεται.`, 429); },
    msgBox, inputBox, debugPrint: (t) => { immediate.push(t); renderImmediate(); },
  };
  function axObj(n) {
    const api = AXE.axRegistry.get(String(n).toLowerCase()); if (!api) return null;
    const P = () => api.ctl.props || {}; const items = () => api.ctl.items || [];
    const bool = (v) => (v === '1' || v === 'True' ? true : v === '0' || v === 'False' ? false : v);
    return {
      vbGet(m, a = []) {
        const k = String(m).toLowerCase(); const arg = (i) => a[i]?.v ?? a[i];
        switch (k) {
          case 'value': return ['checkbox', 'option', 'toggle'].includes(api.ctl.kind) ? bool(P().value ?? '0') : (P().value ?? '');
          case 'text': return P().value ?? '';
          case 'caption': return P().caption ?? '';
          case 'name': return api.ctl.name;
          case 'listcount': return items().length;
          case 'listindex': return items().indexOf(P().value ?? '');
          case 'list': return items()[+arg(0)] ?? '';
          case 'enabled': case 'visible': return api.ctl[k] !== false;
          case 'groupname': return P().groupName || '';
          case 'width': return Math.round(((P().width || 0) / 2540) * 72);
          case 'height': return Math.round(((P().height || 0) / 2540) * 72);
          case 'additem': { const it = [...items()]; const idx = a.length > 1 ? +arg(1) : it.length; it.splice(idx, 0, String(arg(0))); api.update({ items: it }); return undefined; }
          case 'removeitem': { const it = [...items()]; it.splice(+arg(0), 1); api.update({ items: it }); return undefined; }
          case 'clear': api.update({ items: [], props: { value: '' } }); return undefined;
          case 'setfocus': return undefined;
          case 'object': return this;
          default: throw new VbaError(`Η ιδιότητα ή μέθοδος «${m}» δεν υποστηρίζεται από το ${api.ctl.name}`, 438);
        }
      },
      vbSet(m, v, a = []) {
        const k = String(m).toLowerCase();
        if (k === 'value' || k === 'text') { const val = typeof v === 'boolean' ? (v ? '1' : '0') : String(v ?? ''); return api.update({ props: { value: val } }); }
        if (k === 'caption') return api.update({ props: { caption: String(v ?? '') } });
        if (k === 'listindex') return api.update({ props: { value: items()[+v] ?? '' } });
        if (k === 'enabled' || k === 'visible') return api.update({ [k]: !!v });
        if (k === 'list') { const it = [...items()]; it[+(a[0]?.v ?? a[0])] = String(v); return api.update({ items: it }); }
        throw new VbaError(`Η ιδιότητα «${m}» δεν μπορεί να οριστεί στο ${api.ctl.name}`, 438);
      },
    };
  }
  const I = new Interp(host); I.load(vba.modules); await I.init(); return I;
}
let running = false;
export async function runMacro(name, args = [], nested = false) {
  if (!vba || !hasCode()) { toast('Δεν υπάρχουν μακροεντολές VBA σε αυτό το έγγραφο.'); return; }
  if (!vba.enabled) { await dialog('Microsoft Visual Basic for Applications', '<p>Δεν είναι δυνατή η εκτέλεση της μακροεντολής. Οι μακροεντολές σε αυτό το έργο είναι απενεργοποιημένες.</p><p class="muted small">Πάτησε «Ενεργοποίηση περιεχομένου» στη γραμμή ασφαλείας ή άλλαξε τις ρυθμίσεις στο Αρχείο → Επιλογές → Κέντρο αξιοπιστίας.</p>', [{ label: 'OK', value: 'ok', primary: true }]); return; }
  if (running && !nested) return;
  running = true; const t0 = performance.now();
  try { const I = await interp(); const r = await I.run(name, args); return r; }
  catch (e) {
    const line = e.vbLine ? ` (γραμμή ${e.vbLine})` : '';
    const r = await dialog('Microsoft Visual Basic for Applications', `<p><b>Σφάλμα εκτέλεσης «${e.num ?? 5}»:</b></p><p>${escHtml(e.message || String(e))}${line}</p>`, [{ label: 'Τέλος', value: 'end' }, { label: 'Εντοπισμός σφαλμάτων', value: 'debug', primary: true }]);
    if (r === 'debug') openEditor(null, e.vbLine);
  } finally { running = false; void t0; }
}
async function runAuto(kind) {
  if (!vba?.enabled || !hasCode()) return;
  const names = kind === 'open' ? ['Document_Open', 'AutoOpen'] : kind === 'new' ? ['Document_New', 'AutoNew'] : ['Document_Close', 'AutoClose'];
  const I = await interp().catch(() => null); if (!I) return;
  for (const n of names) if (I.procs[n.toLowerCase()]) await runMacro(n);
}
const ICONS = { 16: '⛔', 32: '❓', 48: '⚠️', 64: 'ℹ️' };
async function msgBox(prompt, buttons = 0, title = 'Microsoft Word') {
  const b = buttons & 7; const icon = ICONS[buttons & 0x70] || '';
  const sets = { 0: [['OK', 1]], 1: [['OK', 1], ['Άκυρο', 2]], 2: [['Ματαίωση', 3], ['Επανάληψη', 4], ['Παράβλεψη', 5]], 3: [['Ναι', 6], ['Όχι', 7], ['Άκυρο', 2]], 4: [['Ναι', 6], ['Όχι', 7]], 5: [['Επανάληψη', 4], ['Άκυρο', 2]] }[b] || [['OK', 1]];
  const def = (buttons & 0x300) >> 8;
  const r = await dialog(title, `<p style="white-space:pre-wrap">${icon ? icon + ' ' : ''}${escHtml(prompt)}</p>`, sets.map(([l, v], i) => ({ label: l, value: String(v), primary: i === def })));
  return +r || (sets.find((s) => s[1] === 2) ? 2 : 1);
}
async function inputBox(prompt, title = 'Microsoft Word', def = '') {
  const r = await dialog(title, `<p style="white-space:pre-wrap">${escHtml(prompt)}</p><input type="text" id="vbaIn" value="${escHtml(def)}" style="width:100%">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  return r === 'ok' ? $('#vbaIn').value : '';
}

/* ---------- ασφάλεια ---------- */
function bar() {
  $('#vbaBar')?.remove();
  if (!vba || !hasCode() || vba.enabled) return;
  $('.workspace')?.insertAdjacentHTML('beforebegin', '<div id="vbaBar" class="sec-bar pv"><i data-lucide="shield-alert"></i><b>ΠΡΟΕΙΔΟΠΟΙΗΣΗ ΑΣΦΑΛΕΙΑΣ</b><span>Οι μακροεντολές έχουν απενεργοποιηθεί.</span><button class="pill sm" id="vbaEnable">Ενεργοποίηση περιεχομένου</button><button class="btn sm sb-x" title="Κλείσιμο">×</button></div>');
  $('#vbaEnable').onclick = () => enable(true); $('#vbaBar .sb-x').onclick = () => $('#vbaBar').remove(); icons();
}
async function enable(user = false) {
  if (!vba) return; vba.enabled = true; $('#vbaBar')?.remove();
  if (user && state.path) store.set('trustedDocs', [...new Set([...trustedDocs(), state.path])].slice(-200));
  await runAuto('open');
}
async function onOpened() {
  const B6 = await import('../ui/partB6.js'); await B6.vbaLoaded();
  const bin = B6.getVbaBin(); vba = null; $('#vbaBar')?.remove();
  if (!bin) return;
  try { const { extractVba } = await import('./ovba.js'); const r = extractVba(bin); vba = { modules: r.modules.map((m) => ({ name: m.name, type: m.type, code: m.code })), enabled: false, changed: false }; }
  catch (e) { console.warn('vba', e); return; }
  if (!hasCode()) return;
  const m = mode();
  if (m === 'enableAll' || trustedDocs().includes(state.path) || inTrustedLoc(state.path)) return enable(false);
  if (m === 'notify') bar();
}

/* ---------- διάλογος Μακροεντολές ---------- */
async function macrosDialog() {
  closeMenus();
  const list = []; if (vba) { const { Interp } = await import('./interp.js'); try { const I = new Interp({ global: () => undefined }); I.load(vba.modules); list.push(...I.macros()); } catch (e) { toast('Σφάλμα σύνταξης στον κώδικα VBA: ' + escHtml(e.message), null, true); } }
  const r = await dialog('Μακροεντολές', `<label>Όνομα μακροεντολής</label><input type="text" id="vmName" value="${escHtml(list[0]?.name || '')}">
    <select id="vmList" size="9" style="width:100%">${list.map((m) => `<option value="${escHtml(m.name)}">${escHtml(m.name)}</option>`).join('')}</select>
    <div class="ms-row" style="justify-content:space-between"><span class="muted small">Μακροεντολές σε: ${escHtml(state.name || 'Έγγραφο1')} (έγγραφο)</span><span class="muted small" id="vmState">${!vba || !hasCode() ? '' : vba.enabled ? 'Ενεργοποιημένες' : 'Απενεργοποιημένες'}</span></div>`,
  [{ label: 'Διαγραφή', value: 'del', danger: true }, { label: 'Επεξεργασία…', value: 'edit' }, { label: 'Δημιουργία', value: 'create' }, { label: 'Ενέργειες DOC…', value: 'actions' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'Εκτέλεση', value: 'run', primary: true }], (d) => {
    const s = d.querySelector('#vmList'); const n = d.querySelector('#vmName'); if (list.length) s.selectedIndex = 0; s.onchange = () => { n.value = s.value; }; s.ondblclick = () => { d.returnValue = 'run'; d.close(); };
  });
  const name = ($('#vmName')?.value || '').trim();
  if (r === 'run' && name) return runMacro(name);
  if (r === 'edit' && name) return openEditor(name);
  if (r === 'create') { if (!/^[A-Za-z_Ͱ-Ͽ][\wͰ-Ͽ]*$/.test(name)) return toast('Δώσε έγκυρο όνομα μακροεντολής (γράμματα, αριθμοί, _).'); ensureProject(); const mod = vba.modules.find((m) => m.name === 'NewMacros') || (vba.modules.push({ name: 'NewMacros', type: 'module', code: '' }), vba.modules[vba.modules.length - 1]); if (!new RegExp(`Sub\\s+${name}\\b`, 'i').test(mod.code)) mod.code = `${mod.code.trimEnd()}\n\nSub ${name}()\n'\n' ${name} Μακροεντολή\n'\n\nEnd Sub\n`.replace(/^\n+/, ''); changed(); return openEditor(name); }
  if (r === 'del' && name && vba) { for (const m of vba.modules) m.code = removeProc(m.code, name); changed(); toast(`Η μακροεντολή «${escHtml(name)}» διαγράφηκε.`); }
  if (r === 'actions') commands.macros?.();
}
function removeProc(code, name) { const re = new RegExp(`^[ \\t]*(?:Public\\s+|Private\\s+)?(Sub|Function)\\s+${name}\\b[\\s\\S]*?^[ \\t]*End\\s+\\1[^\\n]*\\n?`, 'im'); return code.replace(re, ''); }
function ensureProject() { if (!vba) vba = { modules: [{ name: 'ThisDocument', type: 'document', code: '' }], enabled: true, changed: true }; vba.enabled = true; }
function changed() { if (!vba) return; vba.changed = true; setDirty(true); }

/* ---------- επεξεργαστής Visual Basic ---------- */
const immediate = [];
function renderImmediate() { const el = $('#vbeImm'); if (el) { el.textContent = immediate.slice(-200).join('\n'); el.scrollTop = el.scrollHeight; } }
function openEditor(procName = null, line = null) {
  closeMenus(); ensureProject(); let cur = 0;
  if (procName) { const i = vba.modules.findIndex((m) => new RegExp(`(Sub|Function)\\s+${procName}\\b`, 'i').test(m.code)); if (i >= 0) cur = i; }
  else if (vba.modules.length > 1 && !vba.modules[0].code.trim()) cur = 1;
  let el = $('#vbe');
  if (!el) {
    document.body.insertAdjacentHTML('beforeend', `<div id="vbe" class="vbe"><div class="vbe-head"><b>Microsoft Visual Basic for Applications — ${escHtml(state.name || 'Έγγραφο1')}</b><span class="grow"></span>
      <button class="pill sm" id="vbeRun" title="Εκτέλεση της διαδικασίας στη θέση του δρομέα (F5)">▶ Εκτέλεση (F5)</button><button class="pill sm" id="vbeAdd">Νέα μονάδα</button><button class="pill sm" id="vbeDel">Κατάργηση μονάδας</button><button class="btn sm" id="vbeClose" title="Κλείσιμο">×</button></div>
      <div class="vbe-body"><div class="vbe-side"><div class="muted small">Έργο (Project)</div><div id="vbeMods"></div></div><div class="vbe-main"><textarea id="vbeCode" spellcheck="false" class="no-i18n"></textarea><div class="muted small">Άμεσο (Immediate)</div><pre id="vbeImm" class="no-i18n"></pre></div></div></div>`);
    el = $('#vbe');
  }
  el.hidden = false;
  const code = $('#vbeCode'); const mods = $('#vbeMods');
  const render = () => { mods.innerHTML = vba.modules.map((m, i) => `<button class="vbe-mod${i === cur ? ' on' : ''}" data-i="${i}">${m.type === 'document' ? '📄' : m.type === 'class' ? '🧩' : '📘'} ${escHtml(m.name)}</button>`).join(''); mods.querySelectorAll('[data-i]').forEach((b) => b.onclick = () => { cur = +b.dataset.i; render(); load(); }); };
  const load = () => { code.value = vba.modules[cur]?.code || ''; };
  code.oninput = () => { if (vba.modules[cur]) { vba.modules[cur].code = code.value; changed(); } };
  code.onkeydown = (e) => { if (e.key === 'Tab') { e.preventDefault(); const s = code.selectionStart; code.setRangeText('    ', s, code.selectionEnd, 'end'); code.oninput(); } if (e.key === 'F5') { e.preventDefault(); $('#vbeRun').click(); } };
  $('#vbeClose').onclick = () => { el.hidden = true; };
  $('#vbeAdd').onclick = () => { let k = 1; while (vba.modules.some((m) => m.name === 'Module' + k)) k++; vba.modules.push({ name: 'Module' + k, type: 'module', code: '' }); cur = vba.modules.length - 1; changed(); render(); load(); };
  $('#vbeDel').onclick = () => { const m = vba.modules[cur]; if (!m || m.type === 'document') return toast('Η μονάδα ThisDocument δεν καταργείται.'); vba.modules.splice(cur, 1); cur = 0; changed(); render(); load(); };
  $('#vbeRun').onclick = async () => { const before = code.value.slice(0, code.selectionStart); const m = [...before.matchAll(/^\s*(?:Public\s+|Private\s+)?Sub\s+([\wͰ-Ͽ]+)\s*\(\s*\)/gim)].pop() || (code.value.match(/^\s*(?:Public\s+)?Sub\s+([\wͰ-Ͽ]+)\s*\(\s*\)/im)); if (!m) return toast('Βάλε τον δρομέα μέσα σε μια διαδικασία Sub χωρίς ορίσματα.'); vba.enabled = true; $('#vbaBar')?.remove(); immediate.push(`— ${m[1]} —`); renderImmediate(); await runMacro(m[1]); };
  render(); load(); renderImmediate();
  if (line) { const lines = code.value.split('\n'); const pos = lines.slice(0, line - 1).join('\n').length + (line > 1 ? 1 : 0); code.focus(); code.setSelectionRange(pos, pos + (lines[line - 1] || '').length); }
  else code.focus();
}

/* ---------- καταγραφή σε VBA (από την «Καταγραφή ενέργειας») ---------- */
const CMD_VBA = { bold: 'Selection.Font.Bold = wdToggle', italic: 'Selection.Font.Italic = wdToggle', underline: 'Selection.Font.Underline = wdUnderlineSingle', strike: 'Selection.Font.StrikeThrough = True',
  alignLeft: 'Selection.ParagraphFormat.Alignment = wdAlignParagraphLeft', alignCenter: 'Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter', alignRight: 'Selection.ParagraphFormat.Alignment = wdAlignParagraphRight', alignJustify: 'Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify',
  bulletList: 'Selection.Range.ListFormat.ApplyBulletDefault', orderedList: 'Selection.Range.ListFormat.ApplyNumberDefault', h1: 'Selection.Style = "Heading 1"', h2: 'Selection.Style = "Heading 2"', h3: 'Selection.Style = "Heading 3"', normal: 'Selection.Style = "Normal"',
  pageBreak: 'Selection.InsertBreak Type:=wdPageBreak', selectAll: 'Selection.WholeStory', growFont: 'Selection.Font.Grow', shrinkFont: 'Selection.Font.Shrink' };
export function recordedToVba(name, steps) {
  const L = [`Sub ${name.replace(/[^\wͰ-Ͽ]/g, '_')}()`, "'", `' ${name} Μακροεντολή`, "'"];
  for (const s of steps) {
    if (s.text != null) L.push(`    Selection.TypeText Text:="${s.text.replace(/"/g, '""')}"`);
    else if (s.key === 'Enter') L.push('    Selection.TypeParagraph');
    else if (s.key === 'Backspace') L.push('    Selection.TypeBackspace');
    else if (s.key === 'Tab') L.push('    Selection.TypeText Text:=vbTab');
    else if (s.cmd && CMD_VBA[s.cmd]) L.push('    ' + CMD_VBA[s.cmd]);
    else if (s.cmd) L.push(`    ' (εντολή DOC: ${s.cmd})`);
  }
  L.push('End Sub');
  return L.join('\n');
}
export function addRecorded(name, steps) { ensureProject(); let mod = vba.modules.find((m) => m.name === 'NewMacros'); if (!mod) { mod = { name: 'NewMacros', type: 'module', code: '' }; vba.modules.push(mod); } mod.code = removeProc(mod.code, name.replace(/[^\wͰ-Ͽ]/g, '_')).trimEnd() + '\n\n' + recordedToVba(name, steps) + '\n'; mod.code = mod.code.replace(/^\n+/, ''); changed(); }

/* ---------- αποθήκευση ---------- */
export async function beforeSave(formatId) {
  if (!vba || !hasCode()) return true;
  if (['docm', 'dotm'].includes(formatId)) { if (vba.changed) { const { buildVbaBin } = await import('./ovba.js'); (await import('../ui/partB6.js')).setVbaBin(buildVbaBin(vba.modules)); vba.changed = false; } return true; }
  if (['docx', 'dotx', 'strict'].includes(formatId)) toast('Οι μακροεντολές VBA δεν αποθηκεύονται σε έγγραφο .docx· για να τις κρατήσεις, αποθήκευσε ως «Έγγραφο Word με δυνατότητα μακροεντολών (*.docm)».');
  return true;
}

export function init() {
  window.addEventListener('doc-opened', () => setTimeout(onOpened, 30));
  window.addEventListener('doc-new', () => { vba = null; $('#vbaBar')?.remove(); });
  Object.assign(commands, { vbaMacros: macrosDialog, vbaEditor: () => openEditor(), vbaEnable: () => enable(true) });
  // συμβάντα στοιχείων ActiveX (π.χ. CheckBox1_Click): εκτελούνται μόνο αν οι μακροεντολές είναι ενεργές
  const fireEvent = async (name) => { if (!vba?.enabled || !hasCode() || running) return; const I = await interp().catch(() => null); if (I?.procs[name.toLowerCase()]) await runMacro(name); };
  window.__grafidaVba = { fireEvent, hasProc: async (n) => !!(await interp().catch(() => null))?.procs[n.toLowerCase()], runMacro, imm: () => immediate.slice(), get: () => vba, enable, openEditor, setModules: (mods) => { vba = { modules: mods, enabled: true, changed: true }; } };
  document.addEventListener('keydown', (e) => {
    if (e.altKey && !e.ctrlKey && e.key === 'F8') { e.preventDefault(); macrosDialog(); }
    if (e.altKey && !e.ctrlKey && e.key === 'F11') { e.preventDefault(); const v = $('#vbe'); if (v && !v.hidden) v.hidden = true; else openEditor(); }
  }, true);
  // κορδέλα: Προβολή → Μακροεντολές (VBA)· Προγραμματιστής → Visual Basic / Μακροεντολές
  $$('[data-panel="view"] [data-cmd="macros"]').forEach((b) => { b.dataset.cmd = 'vbaMacros'; });
  const dev = $('[data-panel="developer"] .group');
  dev?.insertAdjacentHTML('beforebegin', '<div class="group"><div class="row"><button class="btn big" data-cmd="vbaEditor" title="Visual Basic (Alt+F11)"><i data-lucide="file-code-2"></i><span>Visual Basic</span></button><button class="btn big" data-cmd="vbaMacros" title="Μακροεντολές (Alt+F8)"><i data-lucide="list-checks"></i><span>Μακροεντολές</span></button></div><label>Κώδικας</label></div>');
  // Κέντρο αξιοπιστίας: ρύθμιση μακροεντολών όπως στο Word
  const row = [...$$('[data-opt-page="trust"] .setting')].find((s) => /Μακροεντολές/.test(s.textContent));
  if (row) row.outerHTML = `<div class="setting"><div><b>Ρυθμίσεις μακροεντολών</b><small>Οι μακροεντολές VBA εκτελούνται μόνο μέσα στο έγγραφο: δεν έχουν πρόσβαση σε αρχεία, προγράμματα ή στο διαδίκτυο.</small></div><select id="optMacroMode" class="select"><option value="disableAll">Απενεργοποίηση όλων χωρίς ειδοποίηση</option><option value="notify">Απενεργοποίηση με ειδοποίηση</option><option value="enableAll">Ενεργοποίηση όλων (δεν συνιστάται)</option></select></div>
    <div class="setting"><div><b>Αξιόπιστα έγγραφα</b><small>Έγγραφα για τα οποία πάτησες «Ενεργοποίηση περιεχομένου».</small></div><button class="pill sm" id="optClearTrusted">Απαλοιφή</button></div>`;
  const sel = $('#optMacroMode'); if (sel) { sel.value = mode(); sel.onchange = () => store.set('macroMode', sel.value); }
  $('#optClearTrusted')?.addEventListener('click', () => { store.set('trustedDocs', []); toast('Τα αξιόπιστα έγγραφα απαλείφθηκαν.'); });
  icons();
  void P;
}
