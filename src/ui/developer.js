// Καρτέλα «Προγραμματιστής»: στοιχεία ελέγχου περιεχομένου, λειτουργία σχεδίασης, ιδιότητες, πεδία φόρμας παλαιού τύπου,
// προστασία για συμπλήρωση φορμών, πρότυπα (σύνδεση/αυτόματη ενημέρωση στυλ), «Ενέργειες» (ασφαλείς μακροεντολές του DOC:
// καταγραφή εντολών/κειμένου και αναπαραγωγή — δεν εκτελείται ποτέ κώδικας VBA).
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, selectTab, setDirty, toast, toggleMenu } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { CC_TYPES, ccCtx, ccDisplay, focusNextCc } from '../editor/contentcontrol.js';
import * as P from '../core/platform.js';

const ccAt = () => { const s = editor.state.selection; if (s.node?.type.name === 'contentControl') return { n: s.node, pos: s.from }; const $p = s.$from; const after = $p.nodeAfter; if (after?.type.name === 'contentControl') return { n: after, pos: s.from }; const before = $p.nodeBefore; if (before?.type.name === 'contentControl') return { n: before, pos: s.from - before.nodeSize }; return null; };
const setCc = (pos, patch) => { const n = editor.state.doc.nodeAt(pos); if (!n) return; editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { cc: { ...n.attrs.cc, ...patch } }).setMeta('ccForce', true)); setDirty(true); };

function insertCc(type, extra = {}) {
  closeMenus();
  const base = { type, title: '', tag: '', value: '', ...(type === 'dropdown' || type === 'combo' ? { items: [{ t: 'Επιλέξτε ένα στοιχείο.', v: '' }] } : {}), ...(type === 'date' ? { fmt: 'd/M/yyyy' } : {}), ...extra };
  const { from, to, empty } = editor.state.selection;
  if (!empty && (type === 'text' || type === 'rich')) base.value = editor.state.doc.textBetween(from, to, ' ');
  ch().insertContent({ type: 'contentControl', attrs: { cc: base } }).run(); setDirty(true);
}

async function ccProps(pos = ccAt()?.pos) {
  closeMenus(); if (pos == null) return toast('Τοποθέτησε τον δρομέα σε ένα στοιχείο ελέγχου περιεχομένου.');
  const cc = { ...editor.state.doc.nodeAt(pos).attrs.cc };
  const list = (cc.type === 'dropdown' || cc.type === 'combo');
  const r = await dialog('Ιδιότητες στοιχείου ελέγχου περιεχομένου', `<div class="grid2"><div><label>Τίτλος</label><input type="text" id="ccTitle" value="${escHtml(cc.title || '')}"></div><div><label>Ετικέτα (tag)</label><input type="text" id="ccTag" value="${escHtml(cc.tag || '')}"></div>
    <div><label>Χρώμα</label><input type="color" id="ccColor" value="${cc.color || '#1b5cb8'}"></div><div><label>Κείμενο κράτησης θέσης</label><input type="text" id="ccPh" value="${escHtml(cc.placeholder || '')}"></div></div>
    <label>Κλείδωμα</label><label class="tg"><input type="checkbox" id="ccLD" ${cc.lockDel ? 'checked' : ''}> Δεν είναι δυνατή η διαγραφή του στοιχείου ελέγχου</label><br><label class="tg"><input type="checkbox" id="ccLE" ${cc.lockEdit ? 'checked' : ''}> Δεν είναι δυνατή η επεξεργασία των περιεχομένων</label>
    ${cc.type === 'text' ? `<br><label class="tg">Μέγιστο μήκος <input type="number" id="ccMax" min="0" value="${cc.maxLen || 0}" style="width:70px"></label>` : ''}
    ${cc.type === 'checkbox' ? `<div class="grid2"><div><label>Σύμβολο επιλεγμένου</label><input type="text" id="ccOn" maxlength="2" value="${escHtml(cc.on || '☒')}"></div><div><label>Σύμβολο μη επιλεγμένου</label><input type="text" id="ccOff" maxlength="2" value="${escHtml(cc.off || '☐')}"></div></div>` : ''}
    ${cc.type === 'date' ? `<label>Εμφάνιση ημερομηνίας ως</label><select id="ccFmt">${['d/M/yyyy', 'dd/MM/yyyy', 'd MMMM yyyy', 'dddd, d MMMM yyyy', 'MMMM yyyy', 'yyyy-MM-dd', 'd/M/yy', 'H:mm d/M/yyyy'].map((f) => `<option ${f === cc.fmt ? 'selected' : ''}>${f}</option>`).join('')}</select>` : ''}
    ${list ? `<label>Ιδιότητες αναπτυσσόμενης λίστας (μία ανά γραμμή: «Εμφανιζόμενο όνομα» ή «Όνομα|Τιμή»)</label><textarea id="ccItems" rows="5">${escHtml((cc.items || []).map((i) => (i.t === i.v ? i.t : `${i.t}|${i.v}`)).join('\n'))}</textarea>` : ''}
    ${cc.type === 'text' || cc.type === 'rich' ? `<label>Σύνδεση με ιδιότητα εγγράφου</label><select id="ccBind"><option value="">(καμία)</option>${Object.entries({ title: 'Τίτλος', subject: 'Θέμα', author: 'Συντάκτης', company: 'Εταιρεία', keywords: 'Λέξεις-κλειδιά', category: 'Κατηγορία', status: 'Κατάσταση', manager: 'Διαχειριστής', description: 'Σχόλια' }).map(([k, l]) => `<option value="${k}" ${cc.bind === k ? 'selected' : ''}>${l}</option>`).join('')}</select>` : ''}
    ${cc.legacy ? `<label class="tg"><input type="checkbox" id="ccShade" ${cc.shade !== false ? 'checked' : ''}> Σκίαση πεδίου φόρμας</label><br><label>Προεπιλεγμένη τιμή</label><input type="text" id="ccDef" value="${escHtml(cc.def ?? '')}">` : ''}`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const g = (id) => $('#' + id);
  const patch = { title: g('ccTitle').value.trim(), tag: g('ccTag').value.trim(), color: g('ccColor').value === '#1b5cb8' ? null : g('ccColor').value, placeholder: g('ccPh').value || null, lockDel: g('ccLD').checked, lockEdit: g('ccLE').checked };
  if (g('ccMax')) patch.maxLen = +g('ccMax').value || null;
  if (g('ccOn')) { patch.on = g('ccOn').value || '☒'; patch.off = g('ccOff').value || '☐'; }
  if (g('ccFmt')) patch.fmt = g('ccFmt').value;
  if (g('ccItems')) patch.items = g('ccItems').value.split('\n').map((l) => l.trim()).filter(Boolean).map((l) => { const [t, v] = l.split('|'); return { t, v: v ?? t }; });
  if (g('ccBind')) patch.bind = g('ccBind').value || null;
  if (g('ccShade')) { patch.shade = g('ccShade').checked; patch.def = g('ccDef').value; }
  setCc(pos, patch);
}

function toggleDesign() {
  ccCtx.design = !ccCtx.design; document.body.classList.toggle('cc-design', ccCtx.design);
  $$('[data-cmd="ccDesign"]').forEach((b) => b.classList.toggle('on', ccCtx.design));
}
function resetForm() {
  const tr = editor.state.tr; let n = 0;
  editor.state.doc.descendants((node, pos) => { if (node.type.name === 'contentControl' && node.attrs.cc.legacy) { const cc = node.attrs.cc; tr.setNodeMarkup(pos, undefined, { cc: { ...cc, value: cc.type === 'checkbox' ? cc.value : (cc.def ?? ''), checked: cc.type === 'checkbox' ? !!cc.defChecked : cc.checked } }); n++; } return true; });
  tr.setMeta('ccForce', true); editor.view.dispatch(tr); toast(n ? `Έγινε επαναφορά ${n} πεδίων φόρμας.` : 'Δεν υπάρχουν πεδία φόρμας παλαιού τύπου.');
}
function toggleShading() {
  const on = !store.get('formShading', true); store.set('formShading', on); document.body.classList.toggle('no-form-shade', !on);
}

/* ---------- προστασία για συμπλήρωση φορμών ---------- */
function protectForms() {
  closeMenus();
  const on = !document.body.classList.contains('forms-locked');
  document.body.classList.toggle('forms-locked', on); state.formsLocked = on;
  editor.setEditable(!on);
  $$('[data-cmd="protectForms"]').forEach((b) => b.classList.toggle('on', on));
  toast(on ? 'Το έγγραφο προστατεύτηκε: συμπληρώνονται μόνο τα στοιχεία ελέγχου (Tab για το επόμενο).' : 'Η προστασία καταργήθηκε.');
  if (on) setTimeout(() => focusNextCc(editor, -1), 50);
}

/* ---------- πρότυπα ---------- */
async function templatesDialog() {
  closeMenus(); const t = state.page.template || {};
  const r = await dialog('Πρότυπα και πρόσθετα', `<label>Πρότυπο εγγράφου</label><div class="ms-row"><input type="text" id="tplPath" value="${escHtml(t.path || 'Normal')}" readonly style="flex:1"><button type="button" class="pill sm" id="tplPick">Σύνδεση…</button></div>
    <label class="tg"><input type="checkbox" id="tplAuto" ${t.auto ? 'checked' : ''}> Αυτόματη ενημέρωση στυλ εγγράφου (κάθε φορά που ανοίγει το έγγραφο)</label>
    <label>Καθολικά πρότυπα (τα στυλ τους είναι διαθέσιμα σε όλα τα έγγραφα)</label><div id="tplGlobals">${store.get('globalTemplates', []).map((g, i) => `<label class="tg"><input type="checkbox" data-gt="${i}" ${g.on ? 'checked' : ''}> ${escHtml(P.baseName(g.path))}</label><br>`).join('') || '<p class="muted small">Κανένα.</p>'}</div>
    <div class="ms-row"><button type="button" class="pill sm" id="tplAddG">Προσθήκη…</button><button type="button" class="pill sm" id="tplOrg">Οργανωτής…</button></div>
    <p class="muted small">Τα πρόσθετα COM/VSTO και οι μακροεντολές VBA δεν φορτώνονται ποτέ (ασφάλεια).</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    let picked = null;
    d.querySelector('#tplPick').onclick = async () => { const f = await P.openFile(); if (!f) return; picked = f; d.querySelector('#tplPath').value = f.path || f.name; d._picked = f; };
    d.querySelector('#tplAddG').onclick = async () => { const f = await P.openFile(); if (!f?.path) return toast('Χρειάζεται η εφαρμογή υπολογιστή για καθολικά πρότυπα.'); store.set('globalTemplates', [...store.get('globalTemplates', []), { path: f.path, on: true }]); d.querySelector('#tplGlobals').insertAdjacentHTML('beforeend', `<label class="tg"><input type="checkbox" checked disabled> ${escHtml(f.name)}</label><br>`); };
    d.querySelector('#tplOrg').onclick = () => { d.close('org'); };
    void picked;
  });
  if (r === 'org') return commands.stylesOrganizer?.();
  if (r !== 'ok') return;
  const f = $('#dlg')._picked; const auto = $('#tplAuto').checked;
  const gl = store.get('globalTemplates', []); $$('[data-gt]').forEach((c) => { gl[+c.dataset.gt].on = c.checked; }); store.set('globalTemplates', gl);
  state.page.template = { path: f ? (f.path || f.name) : t.path, auto }; setDirty(true);
  if (f) { const n = await applyTemplateStyles(f.data); toast(`Συνδέθηκε το πρότυπο· ενημερώθηκαν ${n} στυλ.`); }
}
async function applyTemplateStyles(data) {
  try {
    const JSZip = (await import('jszip')).default; const zip = await JSZip.loadAsync(data); const xml = await zip.file('word/styles.xml')?.async('string'); if (!xml) return 0;
    const { importStylesXml } = await import('./styles.js'); const n = importStylesXml(xml); commands.refreshStyles?.(); return n || 0;
  } catch (e) { toast('Δεν ήταν δυνατή η ανάγνωση του προτύπου: ' + escHtml(e.message || ''), null, true); return 0; }
}
/** Καλείται μετά το άνοιγμα εγγράφου: αυτόματη ενημέρωση στυλ από το συνδεδεμένο πρότυπο. */
export async function afterOpen() {
  const t = state.page.template; if (!t?.auto || !t.path || !P.isDesktop) return;
  try { const f = await P.readPath(t.path); const n = await applyTemplateStyles(f.data); if (n) toast(`Τα στυλ ενημερώθηκαν από το πρότυπο «${escHtml(P.baseName(t.path))}».`); } catch { /* το πρότυπο δεν βρέθηκε */ }
}

/* ---------- Ενέργειες (ασφαλείς μακροεντολές) ---------- */
let rec = null;
const macros = () => store.get('docMacros', []);
function recordStart() {
  closeMenus();
  if (rec) return recordStop();
  dialog('Καταγραφή ενέργειας', `<label>Όνομα ενέργειας</label><input type="text" id="mcName" value="Ενέργεια${macros().length + 1}"><label>Ανάθεση σε πλήκτρα (προαιρετικό)</label><input type="text" id="mcKey" placeholder="Πάτησε συνδυασμό, π.χ. Ctrl+Alt+1" readonly><label class="tg"><input type="checkbox" id="mcQat"> Κουμπί στη γραμμή γρήγορης πρόσβασης</label><label>Περιγραφή</label><input type="text" id="mcDesc">
    <p class="muted small">Καταγράφονται οι εντολές της κορδέλας και το κείμενο που πληκτρολογείς. Δεν εκτελείται κώδικας — μόνο ενέργειες του DOC.</p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const mk = d.querySelector('#mcKey'); mk.dataset.captureKeys = '1'; mk._onKey = (e) => { if (['Control', 'Alt', 'Shift', 'Meta'].includes(e.key)) return; mk.value = [e.ctrlKey && 'Ctrl', e.altKey && 'Alt', e.shiftKey && 'Shift', e.key.length === 1 ? e.key.toUpperCase() : e.key].filter(Boolean).join('+'); };
  }).then((r) => {
    if (r !== 'ok') return;
    rec = { name: $('#mcName').value.trim() || 'Ενέργεια', key: $('#mcKey').value || null, qat: $('#mcQat').checked, desc: $('#mcDesc').value, steps: [] };
    document.body.classList.add('recording'); $$('[data-cmd="macroRecord"] span').forEach((s) => { s.textContent = 'Διακοπή καταγραφής'; });
    $('#stRec')?.removeAttribute('hidden'); editor.commands.focus();
  });
}
function recordStop() {
  const r = rec; rec = null; document.body.classList.remove('recording'); $$('[data-cmd="macroRecord"] span').forEach((s) => { s.textContent = 'Καταγραφή ενέργειας'; }); $('#stRec')?.setAttribute('hidden', '');
  if (!r?.steps.length) return toast('Δεν καταγράφηκαν βήματα.');
  // ένωση διαδοχικών κειμένων
  const steps = []; for (const s of r.steps) { const last = steps[steps.length - 1]; if (s.text != null && last?.text != null) last.text += s.text; else steps.push(s); }
  store.set('docMacros', [...macros().filter((m) => m.name !== r.name), { ...r, steps }]); renderQat();
  import('../vba/macros.js').then((V) => V.addRecorded(r.name, steps)); toast(`Η ενέργεια «${escHtml(r.name)}» αποθηκεύτηκε (${steps.length} βήματα).`);
}
const SKIP_CMDS = new Set(['macroRecord', 'macros', 'macroRun', 'devMenu', 'undo', 'redo']);
export async function runMacro(m) {
  for (const s of m.steps) {
    if (s.cmd && commands[s.cmd] && !SKIP_CMDS.has(s.cmd)) { try { await commands[s.cmd](); } catch { /* */ } }
    else if (s.text != null) editor.chain().focus().insertContent(s.text).run();
    else if (s.key === 'Enter') editor.chain().focus().splitBlock().run();
    else if (s.key === 'Backspace') editor.chain().focus().command(({ tr, state: st }) => { const { from } = st.selection; if (from > 1) tr.delete(from - 1, from); return true; }).run();
    else if (s.key === 'Tab') editor.chain().focus().insertContent('\t').run();
    await new Promise((r) => setTimeout(r, 30));
  }
}
async function macrosDialog() {
  closeMenus(); const list = macros();
  const r = await dialog('Ενέργειες (μακροεντολές DOC)', `<select id="mcList" size="8" style="width:100%">${list.map((m, i) => `<option value="${i}">${escHtml(m.name)}${m.key ? ` — ${escHtml(m.key)}` : ''}</option>`).join('')}</select><p class="muted small" id="mcInfo">${list.length ? '' : 'Δεν υπάρχουν ενέργειες. Χρησιμοποίησε «Καταγραφή ενέργειας».'}</p>
    <p class="muted small">Οι μακροεντολές VBA από αρχεία .docm δεν εκτελούνται ποτέ· μπορείς μόνο να δεις αν υπάρχουν (Αρχείο → Πληροφορίες).</p>`,
  [{ label: 'Διαγραφή', value: 'del', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'Εκτέλεση', value: 'run', primary: true }], (d) => {
    const sel = d.querySelector('#mcList'); sel.onchange = () => { const m = list[+sel.value]; d.querySelector('#mcInfo').textContent = m ? `${m.desc || ''} · Βήματα: ${m.steps.map((s) => s.cmd || (s.text != null ? `«${s.text.slice(0, 20)}»` : s.key)).join(' → ')}` : ''; }; if (list.length) { sel.value = '0'; sel.onchange(); }
  });
  const i = +$('#mcList')?.value; const m = list[i]; if (!m) return;
  if (r === 'run') runMacro(m);
  if (r === 'del') { store.set('docMacros', list.filter((_, k) => k !== i)); renderQat(); toast('Η ενέργεια διαγράφηκε.'); }
}
function renderQat() {
  $$('.qat-macro').forEach((b) => b.remove());
  const qat = $('.qat') || $('#qat') || document.querySelector('.titlebar .tb-left'); if (!qat) return;
  for (const m of macros().filter((x) => x.qat)) { const b = document.createElement('button'); b.className = 'btn sm qat-macro'; b.title = m.name; b.innerHTML = '<i data-lucide="zap"></i>'; b.onclick = () => runMacro(m); qat.appendChild(b); }
  icons();
}

function devRibbon() {
  if ($('#devTab')) return;
  $('[data-tab="view"]').insertAdjacentHTML('afterend', '<button class="tab" data-tab="developer" id="devTab" hidden>Προγραμματιστής</button>');
  $('#devTab').addEventListener('click', () => { selectTab('developer'); setTimeout(() => commands.fitRibbon?.(), 0); });
  $('[data-panel="view"]').insertAdjacentHTML('afterend', `<div class="panel" data-panel="developer">
    <div class="group"><div class="row"><button class="btn big" data-cmd="macros"><i data-lucide="list-checks"></i><span>Ενέργειες</span></button><div class="col"><button class="btn lbl" data-cmd="macroRecord"><i data-lucide="circle-dot"></i><span>Καταγραφή ενέργειας</span></button><button class="btn lbl" data-cmd="macroSecurity"><i data-lucide="shield-check"></i><span>Ασφάλεια μακροεντολών</span></button></div></div><label>Κώδικας</label></div>
    <div class="group"><div class="row">
      <div class="col"><div class="ms-row"><button class="btn" data-cmd="ccRich" title="Στοιχείο ελέγχου εμπλουτισμένου κειμένου"><b>Aa</b></button><button class="btn" data-cmd="ccText" title="Στοιχείο ελέγχου απλού κειμένου">Aa</button><button class="btn" data-cmd="ccPicture" title="Στοιχείο ελέγχου εικόνας"><i data-lucide="image"></i></button><button class="btn" data-cmd="ccGallery" title="Στοιχείο ελέγχου συλλογής δομικών στοιχείων"><i data-lucide="blocks"></i></button><button class="btn" data-cmd="ccRepeat" title="Στοιχείο ελέγχου επαναλαμβανόμενης ενότητας"><i data-lucide="list-plus"></i></button></div>
        <div class="ms-row"><button class="btn" data-cmd="ccCheckbox" title="Στοιχείο ελέγχου πλαισίου ελέγχου"><i data-lucide="check"></i></button><button class="btn" data-cmd="ccCombo" title="Στοιχείο ελέγχου σύνθετου πλαισίου"><i data-lucide="list"></i></button><button class="btn" data-cmd="ccDropdown" title="Στοιχείο ελέγχου αναπτυσσόμενης λίστας"><i data-lucide="chevron-down"></i></button><button class="btn" data-cmd="ccDate" title="Στοιχείο ελέγχου επιλογής ημερομηνίας"><i data-lucide="calendar"></i></button>
        <div class="dropdown"><button class="btn" data-cmd="legacyMenu" title="Εργαλεία παλαιού τύπου"><i data-lucide="briefcase"></i></button><div class="menu list-menu" id="legacyMenu"><div class="menu-h">Φόρμες παλαιού τύπου</div><button data-cmd="ffText">Πεδίο φόρμας κειμένου</button><button data-cmd="ffCheck">Πεδίο φόρμας πλαισίου ελέγχου</button><button data-cmd="ffDrop">Πεδίο φόρμας αναπτυσσόμενης λίστας</button><div class="menu-sep"></div><button data-cmd="ffShade">Σκίαση πεδίων φόρμας</button><button data-cmd="ffReset">Επαναφορά πεδίων φόρμας</button><div class="menu-h">Στοιχεία ελέγχου ActiveX</div><button data-axnew="checkbox">☑ Πλαίσιο ελέγχου</button><button data-axnew="textbox">▭ Πλαίσιο κειμένου</button><button data-axnew="button">⏺ Κουμπί εντολής</button><button data-axnew="option">◉ Κουμπί επιλογής</button><button data-axnew="combobox">▾ Σύνθετο πλαίσιο</button><button data-axnew="listbox">☰ Πλαίσιο λίστας</button><button data-axnew="toggle">⏻ Κουμπί εναλλαγής</button><button data-axnew="label">A Ετικέτα</button><div class="menu-sep"></div><button data-cmd="axProps">Ιδιότητες στοιχείου ActiveX…</button><button data-cmd="axCode">Προβολή κώδικα</button></div></div></div></div>
      <div class="col"><button class="btn lbl" data-cmd="ccDesign"><i data-lucide="pencil-ruler"></i><span>Λειτουργία σχεδίασης</span></button><button class="btn lbl" data-cmd="ccProps"><i data-lucide="settings-2"></i><span>Ιδιότητες</span></button><button class="btn lbl" data-cmd="ccUnwrap"><i data-lucide="x"></i><span>Κατάργηση στοιχείου</span></button></div>
    </div><label>Στοιχεία ελέγχου</label></div>
    <div class="group"><div class="row"><button class="btn big" data-cmd="protectForms"><i data-lucide="lock"></i><span>Περιορισμός επεξεργασίας (φόρμες)</span></button></div><label>Προστασία</label></div>
    <div class="group"><div class="row"><button class="btn big" data-cmd="templatesDialog"><i data-lucide="file-text"></i><span>Πρότυπο εγγράφου</span></button></div><label>Πρότυπα</label></div>
  </div>`);
  $('#chkNav')?.closest('label')?.insertAdjacentHTML('afterend', '<label><input type="checkbox" id="chkDev" /> Καρτέλα Προγραμματιστή</label>');
  const show = store.get('showDevTab', false); $('#devTab').hidden = !show; if ($('#chkDev')) $('#chkDev').checked = show;
  $('#chkDev')?.addEventListener('change', (e) => { store.set('showDevTab', e.target.checked); $('#devTab').hidden = !e.target.checked; });
  icons();
}

export function init() {
  devRibbon();
  if (!store.get('formShading', true)) document.body.classList.add('no-form-shade');
  ccCtx.props = () => state.page.props || {};
  ccCtx.setProp = (k, v) => { state.page.props = { ...(state.page.props || {}), [k]: v }; setDirty(true); editor.view.dispatch(editor.state.tr.setMeta('ccRefresh', true)); refreshBound(); };
  ccCtx.galleries = () => store.get('quickParts', []);
  ccCtx.insertBlock = (b, pos, size) => { if (!b) return; editor.chain().focus().command(({ tr }) => { tr.setMeta('ccForce', true); tr.delete(pos, pos + size); return true; }).setTextSelection(pos).insertContent(b.html).run(); };
  ccCtx.pickImage = () => P.pickImage();
  // καταγραφή: εντολές κορδέλας (data-cmd) και πληκτρολόγηση
  document.addEventListener('click', (e) => { if (!rec) return; const b = e.target.closest('[data-cmd]'); if (b && !SKIP_CMDS.has(b.dataset.cmd) && !b.closest('#dlg')) rec.steps.push({ cmd: b.dataset.cmd }); }, true);
  editor.view.dom.addEventListener('beforeinput', (e) => { if (!rec) return; if (e.inputType === 'insertText' && e.data) rec.steps.push({ text: e.data }); else if (e.inputType === 'insertParagraph') rec.steps.push({ key: 'Enter' }); else if (e.inputType === 'deleteContentBackward') rec.steps.push({ key: 'Backspace' }); });
  editor.view.dom.addEventListener('keydown', (e) => { if (rec && e.key === 'Tab' && !e.ctrlKey) rec.steps.push({ key: 'Tab' }); });
  // συντομεύσεις ενεργειών
  document.addEventListener('keydown', (e) => {
    if (rec || document.querySelector('#dlg[open]')) return;
    const k = [e.ctrlKey && 'Ctrl', e.altKey && 'Alt', e.shiftKey && 'Shift', e.key.length === 1 ? e.key.toUpperCase() : e.key].filter(Boolean).join('+');
    const m = macros().find((x) => x.key === k); if (m) { e.preventDefault(); runMacro(m); }
    // Tab ανάμεσα στα στοιχεία ελέγχου όταν η φόρμα είναι κλειδωμένη
    if (state.formsLocked && e.key === 'Tab' && !e.target.closest?.('#dlg')) { e.preventDefault(); const c = editor.state.selection.node?.type.name === 'contentControl' ? editor.state.selection.from : -1; focusNextCc(editor, c, e.shiftKey); }
  });
  renderQat();
  Object.assign(commands, {
    ccRepeat: () => {
      // η επιλογή (ή η τρέχουσα παράγραφος) γίνεται το πρώτο στοιχείο της ενότητας
      const { $from, $to } = editor.state.selection; const range = $from.blockRange($to); if (!range) return;
      const slice = editor.state.doc.slice(range.start, range.end).content;
      const sec = editor.schema.nodes.repeatSection.create({ title: 'Επαναλαμβανόμενη ενότητα' }, editor.schema.nodes.repeatItem.create(null, slice.size ? slice : editor.schema.nodes.paragraph.create()));
      editor.view.dispatch(editor.state.tr.replaceWith(range.start, range.end, sec));
    },
    ccRich: () => insertCc('rich'), ccText: () => insertCc('text'), ccPicture: () => insertCc('picture'), ccGallery: () => insertCc('gallery'),
    ccCheckbox: () => insertCc('checkbox', { checked: false }), ccCombo: () => insertCc('combo'), ccDropdown: () => insertCc('dropdown'), ccDate: () => insertCc('date'),
    legacyMenu: () => toggleMenu('#legacyMenu'),
    ffText: () => insertCc('text', { legacy: true, value: '', placeholder: '     ', def: '' }), ffCheck: () => insertCc('checkbox', { legacy: true, checked: false, defChecked: false }), ffDrop: () => insertCc('dropdown', { legacy: true, items: [{ t: '    ', v: '' }] }),
    ffShade: () => { closeMenus(); toggleShading(); }, ffReset: () => { closeMenus(); resetForm(); },
    ccDesign: toggleDesign, ccProps: () => ccProps(),
    ccUnwrap: () => { const c = ccAt(); if (!c) return toast('Τοποθέτησε τον δρομέα σε ένα στοιχείο ελέγχου.'); const txt = c.n.attrs.cc.type === 'checkbox' ? ccDisplay(c.n.attrs.cc) : ccDisplay(c.n.attrs.cc); editor.chain().focus().command(({ tr }) => { tr.setMeta('ccForce', true); if (txt) tr.replaceWith(c.pos, c.pos + c.n.nodeSize, editor.schema.text(txt)); else tr.delete(c.pos, c.pos + c.n.nodeSize); return true; }).run(); },
    protectForms, templatesDialog, macros: macrosDialog, macroRecord: recordStart,
    macroSecurity: () => dialog('Ασφάλεια μακροεντολών', '<p>Το DOC <b>δεν εκτελεί ποτέ</b> μακροεντολές VBA ή στοιχεία ActiveX από αρχεία (.docm, .dotm, .doc). Ανοίγει μόνο το περιεχόμενό τους.</p><p class="muted small">Οι «Ενέργειες» του DOC είναι καταγεγραμμένες εντολές της εφαρμογής και αποθηκεύονται μόνο στον υπολογιστή σου.</p>', [{ label: 'OK', value: 'ok', primary: true }]),
  });
  // ενημέρωση συνδεδεμένων στοιχείων όταν αλλάζουν οι ιδιότητες εγγράφου
  window.addEventListener('doc-props-changed', refreshBound);
}
function refreshBound() {
  const tr = editor.state.tr; let any = false;
  editor.state.doc.descendants((n, pos) => { if (n.type.name === 'contentControl' && n.attrs.cc.bind) { tr.setNodeMarkup(pos, undefined, { cc: { ...n.attrs.cc, rev: (n.attrs.cc.rev || 0) + 1 } }); any = true; } return true; });
  if (any) { tr.setMeta('ccForce', true).setMeta('addToHistory', false); editor.view.dispatch(tr); }
}
