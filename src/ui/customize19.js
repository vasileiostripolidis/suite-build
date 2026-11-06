// Προσαρμογή και διεπαφή: «Πείτε μου» (Alt+Q), Βοήθεια με αναζήτηση (F1), επιλογές εμφάνισης κορδέλας (πλήρης / μόνο καρτέλες /
// αυτόματη απόκρυψη / απλοποιημένη), λειτουργία αφής, ζωντανή προεπισκόπηση, προσαρμογή κορδέλας και πληκτρολογίου (Ctrl+Alt+Plus),
// επιπλέον Επιλογές (εμφάνιση, περιεχόμενο εγγράφου, επεξεργασία/εμφάνιση για προχωρημένους, θέσεις αρχείων, διεύθυνση, συμβατότητα).
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, selectTab, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { outlineCtx, okey } from '../editor/viewext.js';
import * as P from '../core/platform.js';

/* =================== κατάλογος εντολών =================== */
const TABN = { home: 'Κεντρική', insert: 'Εισαγωγή', draw: 'Σχέδιο', design: 'Σχεδίαση', layout: 'Διάταξη', references: 'Αναφορές', mailings: 'Στοιχεία αλληλογραφίας', review: 'Αναθεώρηση', view: 'Προβολή', developer: 'Προγραμματιστής', a11y: 'Προσβασιμότητα', table: 'Σχεδίαση πίνακα', tablelayout: 'Διάταξη πίνακα', picture: 'Μορφή εικόνας' };
export function commandIndex() {
  const seen = new Map();
  for (const el of $$('[data-cmd]')) {
    const cmd = el.dataset.cmd; if (/Menu$|^(fitRibbon)$/.test(cmd) || el.closest('#dlg') || el.closest('.statusbar')) continue;
    let label = (el.querySelector('span')?.textContent || el.textContent || el.title || '').replace(/\s+/g, ' ').trim(); if (!label || label.length > 60) label = el.title || label;
    if (!label) continue; label = label.replace(/…$/, '').trim();
    const panel = el.closest('[data-panel]')?.dataset.panel; const grp = el.closest('.group')?.querySelector(':scope > label')?.textContent || '';
    const key = cmd + '|' + label; if (!seen.has(key)) seen.set(key, { cmd, label, tab: TABN[panel] || '', group: grp, el });
  }
  for (const k of Object.keys(commands)) if (![...seen.values()].some((x) => x.cmd === k) && !/Menu$|^(fitRibbon|defineWordFor|setSensitivity)$/.test(k)) seen.set(k, { cmd: k, label: k.replace(/([A-Z])/g, ' $1').toLowerCase(), tab: '', group: '', el: null, raw: true });
  return [...seen.values()];
}
const norm = (s) => s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
function runEntry(e) {
  if (e.el && e.el.offsetParent) { e.el.click(); return; }
  const panel = e.el?.closest('[data-panel]')?.dataset.panel;
  if (panel && e.el?.closest('.menu')) { selectTab(panel); setTimeout(() => { e.el.click(); }, 50); return; }
  commands[e.cmd]?.();
}

/* =================== Πείτε μου (Alt+Q) =================== */
function tellMe() {
  closeMenus(); let box = $('#tellMe');
  if (!box) {
    document.body.insertAdjacentHTML('beforeend', '<div id="tellMe" class="tellme" hidden><input id="tellMeIn" placeholder="Πείτε μου τι θέλετε να κάνετε…" autocomplete="off"><div id="tellMeRes" class="tm-res"></div></div>');
    box = $('#tellMe'); const inp = $('#tellMeIn'); let sel = 0; let res = [];
    const render = () => {
      const q = norm(inp.value.trim()); const idx = commandIndex();
      res = q ? idx.map((e) => { const l = norm(e.label); const sc = l.startsWith(q) ? 3 : l.includes(q) ? 2 : norm(e.tab + ' ' + e.group).includes(q) ? 1 : q.split(/\s+/).every((w) => l.includes(w)) ? 1.5 : 0; return { e, sc: sc - (e.raw ? 0.5 : 0) }; }).filter((x) => x.sc > 0).sort((a, b) => b.sc - a.sc || a.e.label.length - b.e.label.length).slice(0, 9).map((x) => x.e) : (store.get('tellMeRecent', []).map((c) => idx.find((e) => e.cmd === c)).filter(Boolean));
      sel = Math.min(sel, Math.max(0, res.length - 1));
      $('#tellMeRes').innerHTML = (res.length ? `<div class="tm-h">${q ? 'Ενέργειες' : 'Πρόσφατα'}</div>` : '') + res.map((e, i) => `<div class="tm-item ${i === sel ? 'on' : ''}" data-i="${i}"><b>${escHtml(e.label)}</b>${e.tab ? `<span class="muted small">${escHtml(e.tab)}${e.group ? ' › ' + escHtml(e.group) : ''}</span>` : ''}</div>`).join('')
        + (q ? `<div class="tm-h">Περισσότερα</div><div class="tm-item" data-x="find"><b>Εύρεση «${escHtml(inp.value.trim())}» στο έγγραφο</b></div><div class="tm-item" data-x="help"><b>Βοήθεια για «${escHtml(inp.value.trim())}»</b></div>${commands.claudePane ? `<div class="tm-item" data-x="claude"><b>✨ Ρώτα το Claude: «${escHtml(inp.value.trim())}»</b></div>` : ''}` : '');
    };
    const go = (el) => {
      const q = inp.value.trim(); box.hidden = true;
      if (el?.dataset.x === 'find') { $('#findInput') && ($('#findInput').value = q); commands.find?.(); return; }
      if (el?.dataset.x === 'help') return helpDialog(q);
      if (el?.dataset.x === 'claude') { commands.claudePane(); setTimeout(() => { $('#claudePrompt').value = q; }, 80); return; }
      const e = res[el ? +el.dataset.i : sel]; if (!e) return; store.set('tellMeRecent', [e.cmd, ...store.get('tellMeRecent', []).filter((c) => c !== e.cmd)].slice(0, 6)); runEntry(e);
    };
    inp.addEventListener('input', () => { sel = 0; render(); });
    inp.addEventListener('keydown', (e) => { if (e.key === 'ArrowDown') { e.preventDefault(); sel = Math.min(sel + 1, res.length - 1); render(); } if (e.key === 'ArrowUp') { e.preventDefault(); sel = Math.max(0, sel - 1); render(); } if (e.key === 'Enter') { e.preventDefault(); go(null); } if (e.key === 'Escape') { box.hidden = true; editor.commands.focus(); } });
    $('#tellMeRes').addEventListener('mousedown', (e) => { const it = e.target.closest('.tm-item'); if (it) { e.preventDefault(); go(it.dataset.x ? it : it); } });
    inp.addEventListener('blur', () => setTimeout(() => { box.hidden = true; }, 150));
    box._render = render;
  }
  box.hidden = false; $('#tellMeIn').value = ''; box._render(); $('#tellMeIn').focus();
}

/* =================== Βοήθεια =================== */
const TIPS = [
  ['Αποθήκευση', 'Ctrl+S αποθηκεύει. Με «Αυτόματη αποθήκευση» τα έγγραφα που έχουν όνομα αποθηκεύονται μόνα τους. Αρχείο → Αποθήκευση ως για άλλη μορφή (PDF, ODT, RTF…).'],
  ['Στυλ και επικεφαλίδες', 'Χρησιμοποίησε τα στυλ «Επικεφαλίδα 1/2/3» για τίτλους: φτιάχνουν αυτόματα πίνακα περιεχομένων και παράθυρο περιήγησης (Ctrl+F).'],
  ['Πίνακας περιεχομένων', 'Αναφορές → Πίνακας περιεχομένων. Ενημέρωση με F9 ή δεξί κλικ → Ενημέρωση πεδίου.'],
  ['Αριθμοί σελίδας', 'Εισαγωγή → Αριθμός σελίδας ή διπλό κλικ στο υποσέλιδο.'],
  ['Παρακολούθηση αλλαγών', 'Αναθεώρηση → Παρακολούθηση αλλαγών (Ctrl+Shift+E). Αποδοχή/απόρριψη από την ίδια καρτέλα.'],
  ['Σχόλια', 'Επίλεξε κείμενο και Ctrl+Alt+M. Απάντηση με Ctrl+Enter.'],
  ['Συγχώνευση αλληλογραφίας', 'Στοιχεία αλληλογραφίας → Επιλογή παραληπτών (Excel/CSV/vCard) → Εισαγωγή πεδίου συγχώνευσης → Ολοκλήρωση.'],
  ['Εξισώσεις', 'Εισαγωγή → Εξίσωση ή Alt+=. Γράφεις LaTeX ή UnicodeMath· # (1) στο τέλος για αρίθμηση.'],
  ['Claude', 'Το κουμπί Claude γράφει, διορθώνει, συνοψίζει και αλλάζει το έγγραφο. Με «/» προσθέτεις αρχείο αναφοράς.'],
  ['Πλήκτρα', 'Alt για KeyTips, Alt+Q για «Πείτε μου», F4 για επανάληψη, Ctrl+F1 για σύμπτυξη κορδέλας, F6 για αλλαγή περιοχής.'],
  ['Εκτύπωση και PDF', 'Ctrl+P. Αρχείο → Εξαγωγή → PDF για αρχείο που φαίνεται ίδιο παντού.'],
  ['Ασφάλεια', 'Οι μακροεντολές δεν εκτελούνται ποτέ. Αρχείο → Πληροφορίες → Προστασία εγγράφου για «Σήμανση ως τελικού» και κωδικό τροποποίησης.'],
  ['Ανάκτηση', 'Αν κλείσει απρόσμενα, το DOC προσφέρει επαναφορά του τελευταίου αντιγράφου. Ιστορικό εκδόσεων: Αναθεώρηση → Ιστορικό εκδόσεων.'],
];
function helpDialog(q = '') {
  closeMenus();
  dialog('Βοήθεια', `<input type="search" id="hlpQ" placeholder="Αναζήτηση βοήθειας" value="${escHtml(q)}" style="width:100%"><div id="hlpRes" class="hlp-res"></div>
    <div class="ms-row" style="margin-top:8px"><button type="button" class="pill sm" id="hlpContact">Επικοινωνία με υποστήριξη</button><button type="button" class="pill sm" id="hlpShortcuts">Συντομεύσεις πληκτρολογίου</button><button type="button" class="pill sm" id="hlpNews">Τι νέο υπάρχει</button></div>`,
  [{ label: 'Κλείσιμο', value: 'ok', primary: true }], (d) => {
    const render = () => { const qq = norm(d.querySelector('#hlpQ').value.trim()); const tips = TIPS.filter(([t, b]) => !qq || norm(t + ' ' + b).includes(qq)); const cmds = qq ? commandIndex().filter((e) => norm(e.label).includes(qq)).slice(0, 8) : [];
      d.querySelector('#hlpRes').innerHTML = tips.map(([t, b]) => `<details ${qq ? 'open' : ''}><summary>${escHtml(t)}</summary><p>${escHtml(b)}</p></details>`).join('') + (cmds.length ? `<div class="tm-h">Εντολές</div>${cmds.map((e, i) => `<div class="tm-item" data-hc="${i}"><b>${escHtml(e.label)}</b> <span class="muted small">${escHtml(e.tab)}${e.group ? ' › ' + escHtml(e.group) : ''}</span></div>`).join('')}` : '') || '<p class="muted">Δεν βρέθηκαν αποτελέσματα. Δοκίμασε το Claude ή το «Πείτε μου» (Alt+Q).</p>';
      d.querySelectorAll('[data-hc]').forEach((x) => x.addEventListener('click', () => { d.close('ok'); runEntry(cmds[+x.dataset.hc]); })); };
    d.querySelector('#hlpQ').addEventListener('input', render); render();
    d.querySelector('#hlpContact').onclick = () => P.openUrl('mailto:121127677+vasileiostripolidis@users.noreply.github.com?subject=' + encodeURIComponent('DOC — υποστήριξη'));
    d.querySelector('#hlpShortcuts').onclick = () => { d.close('ok'); commands.shortcuts?.() || commands.keyboardShortcuts?.(); };
    d.querySelector('#hlpNews').onclick = () => { d.close('ok'); commands.whatsNew?.(); };
  });
}

/* =================== εμφάνιση κορδέλας / αφή =================== */
function setRibbonMode(m) {
  closeMenus(); store.set('ribbonMode', m);
  document.body.classList.toggle('ribbon-min', m === 'tabs'); document.body.classList.toggle('ribbon-auto', m === 'auto'); document.body.classList.toggle('ribbon-simple', m === 'simple'); document.body.classList.remove('ribbon-peek');
  store.set('ribbonMin', m === 'tabs'); setTimeout(() => commands.fitRibbon?.(), 30);
}
function ribbonModeButton() {
  $('.ribbon')?.insertAdjacentHTML('beforeend', `<div class="dropdown rb-mode"><button class="btn sm" data-cmd="ribbonModeMenu" title="Επιλογές εμφάνισης κορδέλας"><i data-lucide="chevron-down"></i></button><div class="menu list-menu" id="ribbonModeMenu" style="right:0;left:auto"><div class="menu-h">Εμφάνιση κορδέλας</div><button data-rbm="full">Πλήρης κορδέλα</button><button data-rbm="simple">Απλοποιημένη κορδέλα</button><button data-rbm="tabs">Εμφάνιση μόνο καρτελών</button><button data-rbm="auto">Αυτόματη απόκρυψη κορδέλας</button><div class="menu-sep"></div><button data-cmd="toggleTouch">Λειτουργία αφής/ποντικιού</button><button data-cmd="customizeRibbon">Προσαρμογή κορδέλας…</button><button data-cmd="customizeKeys">Προσαρμογή πληκτρολογίου…</button></div></div>`);
  $('#ribbonModeMenu').addEventListener('click', (e) => { const b = e.target.closest('[data-rbm]'); if (b) setRibbonMode(b.dataset.rbm); });
}

/* =================== ζωντανή προεπισκόπηση =================== */
const pvKey = new PluginKey('livePreview');
const livePreview = new Plugin({ key: pvKey, state: { init: () => null, apply: (tr, v) => (tr.getMeta(pvKey) !== undefined ? tr.getMeta(pvKey) : v && tr.docChanged ? null : v) }, props: { decorations(st) { const css = pvKey.getState(st); if (!css) return null; const { from, to, empty } = st.selection; const decos = []; if (empty || css.block) st.doc.nodesBetween(from, to, (n, pos) => { if (n.isTextblock) decos.push(Decoration.node(pos, pos + n.nodeSize, { style: css.style })); return !n.isTextblock; }); else decos.push(Decoration.inline(from, to, { style: css.style })); return DecorationSet.create(st.doc, decos); } } });
let pvT = null;
const preview = (style, block = false) => { clearTimeout(pvT); pvT = setTimeout(() => editor.view.dispatch(editor.state.tr.setMeta(pvKey, style ? { style, block } : null).setMeta('addToHistory', false)), style ? 120 : 0); };
function wirePreview() {
  if (!store.get('livePreview', true)) return;
  document.addEventListener('mouseover', (e) => {
    if (!store.get('livePreview', true)) return;
    const f = e.target.closest('#fontMenu [data-font]'); if (f) return preview(`font-family:'${f.dataset.font.replace(/'/g, '')}'`);
    const s = e.target.closest('#stylesGallery [data-style]'); if (s) { const inner = s.querySelector('span, b, div') || s; const cs = getComputedStyle(inner); return preview(`font-family:${cs.fontFamily};font-size:${cs.fontSize === '12px' ? '' : cs.fontSize};font-weight:${cs.fontWeight};color:${cs.color};font-style:${cs.fontStyle}`, true); }
    const c = e.target.closest('.menu [data-color], .menu .sw[data-c], .pal-row [data-c]'); if (c && c.closest('#fontColorMenu, #colorMenu, .font-color-menu')) return preview(`color:${c.dataset.color || c.dataset.c}`);
    const sz = e.target.closest('#sizeMenu [data-size]'); if (sz) return preview(`font-size:${sz.dataset.size}pt`);
  });
  document.addEventListener('mouseout', (e) => { if (e.target.closest('#fontMenu [data-font], #stylesGallery [data-style], .menu [data-color], .menu .sw, #sizeMenu [data-size]') && !e.relatedTarget?.closest?.('#fontMenu [data-font], #stylesGallery [data-style], .menu [data-color], .menu .sw, #sizeMenu [data-size]')) preview(null); });
  document.addEventListener('mousedown', () => preview(null), true);
}

/* =================== προσαρμογή κορδέλας =================== */
function applyRibbonCustom() {
  const c = store.get('ribbonCustom', { hidden: [], names: {}, custom: [] });
  for (const t of $$('.tabs .tab')) { const k = t.dataset.tab; if (!k || k === 'file') continue; if (c.names[k]) t.textContent = c.names[k]; if (!t.classList.contains('contextual') && k !== 'developer' && k !== 'a11y') t.style.display = c.hidden.includes(k) ? 'none' : ''; }
  $$('.tab[data-custom-tab]').forEach((x) => x.remove()); $$('.panel[data-custom-panel]').forEach((x) => x.remove());
  const idx = commandIndex();
  c.custom.forEach((ct, i) => {
    const key = 'custom' + i;
    $('.tabs [data-tab="view"]').insertAdjacentHTML('afterend', `<button class="tab" data-tab="${key}" data-custom-tab>${escHtml(ct.name)}</button>`);
    $('[data-panel="view"]').insertAdjacentHTML('afterend', `<div class="panel" data-panel="${key}" data-custom-panel><div class="group"><div class="row">${ct.cmds.map((cmd) => { const e = idx.find((x) => x.cmd === cmd); return `<button class="btn lbl" data-cmd="${escHtml(cmd)}"><i data-lucide="${e?.el?.querySelector('[data-lucide], svg')?.getAttribute('data-lucide') || 'circle-dot'}"></i><span>${escHtml(e?.label || cmd)}</span></button>`; }).join('')}</div><label>${escHtml(ct.group || 'Δική μου ομάδα')}</label></div></div>`);
    $(`.tab[data-tab="${key}"]`).addEventListener('click', () => { selectTab(key); setTimeout(() => commands.fitRibbon?.(), 0); });
  });
  icons();
}
async function customizeRibbon() {
  closeMenus(); const c = store.get('ribbonCustom', { hidden: [], names: {}, custom: [] }); const idx = commandIndex().filter((e) => !e.raw);
  const tabs = $$('.tabs .tab').filter((t) => t.dataset.tab && t.dataset.tab !== 'file' && !t.dataset.customTab && !t.classList.contains('contextual'));
  const r = await dialog('Προσαρμογή κορδέλας', `<div class="grid2 cr-grid"><div><label>Κύριες καρτέλες</label><div class="cr-tabs">${tabs.map((t) => `<div class="cr-row"><input type="checkbox" data-crh="${t.dataset.tab}" ${c.hidden.includes(t.dataset.tab) ? '' : 'checked'}><input type="text" data-crn="${t.dataset.tab}" value="${escHtml(c.names[t.dataset.tab] || TABN[t.dataset.tab] || t.textContent)}"></div>`).join('')}</div></div>
    <div><label>Νέα καρτέλα</label><input type="text" id="crName" placeholder="Όνομα καρτέλας" value="${escHtml(c.custom[0]?.name || '')}"><input type="text" id="crGroup" placeholder="Όνομα ομάδας" value="${escHtml(c.custom[0]?.group || '')}">
    <label>Εντολές (διάλεξε από τη λίστα)</label><input type="search" id="crFind" placeholder="Αναζήτηση εντολής"><select id="crAll" size="7" style="width:100%">${idx.map((e) => `<option value="${escHtml(e.cmd)}">${escHtml(e.label)}${e.tab ? ' — ' + escHtml(e.tab) : ''}</option>`).join('')}</select>
    <div class="ms-row"><button type="button" class="pill sm" id="crAdd">Προσθήκη ↓</button><button type="button" class="pill sm" id="crRem">Αφαίρεση</button></div><select id="crSel" size="5" style="width:100%">${(c.custom[0]?.cmds || []).map((cmd) => `<option value="${escHtml(cmd)}">${escHtml(idx.find((e) => e.cmd === cmd)?.label || cmd)}</option>`).join('')}</select></div></div>
    <div class="ms-row"><button type="button" class="pill sm" id="crExport">Εξαγωγή…</button><button type="button" class="pill sm" id="crImport">Εισαγωγή…</button><button type="button" class="pill sm" id="crReset">Επαναφορά όλων</button></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const g = (id) => d.querySelector('#' + id);
    g('crFind').addEventListener('input', () => { const q = norm(g('crFind').value); [...g('crAll').options].forEach((o) => { o.hidden = q && !norm(o.textContent).includes(q); }); });
    g('crAdd').onclick = () => { const o = g('crAll').selectedOptions[0]; if (o && ![...g('crSel').options].some((x) => x.value === o.value)) g('crSel').add(new Option(o.textContent.split(' — ')[0], o.value)); };
    g('crRem').onclick = () => { const o = g('crSel').selectedOptions[0]; if (o) o.remove(); };
    g('crExport').onclick = async () => { await P.saveFile(new TextEncoder().encode(JSON.stringify({ ribbon: store.get('ribbonCustom', {}), keys: store.get('customKeys', {}) }, null, 2)), { suggestedName: 'DOC-προσαρμογές.json' }); };
    g('crImport').onclick = async () => { const f = await P.openFile(); if (!f) return; try { const j = JSON.parse(new TextDecoder().decode(f.data)); if (j.ribbon) store.set('ribbonCustom', j.ribbon); if (j.keys) store.set('customKeys', j.keys); d.close('imported'); } catch { toast('Μη έγκυρο αρχείο προσαρμογών.', null, true); } };
    g('crReset').onclick = () => { store.set('ribbonCustom', { hidden: [], names: {}, custom: [] }); d.close('reset'); };
  });
  if (r === 'imported' || r === 'reset') { applyRibbonCustom(); toast(r === 'reset' ? 'Η κορδέλα επανήλθε.' : 'Οι προσαρμογές εισήχθησαν.'); return; }
  if (r !== 'ok') return;
  const hidden = $$('[data-crh]').filter((x) => !x.checked).map((x) => x.dataset.crh); const names = {}; $$('[data-crn]').forEach((x) => { if (x.value.trim() && x.value.trim() !== TABN[x.dataset.crn]) names[x.dataset.crn] = x.value.trim(); });
  const cmds = [...$('#crSel').options].map((o) => o.value); const custom = $('#crName').value.trim() && cmds.length ? [{ name: $('#crName').value.trim(), group: $('#crGroup').value.trim(), cmds }] : [];
  store.set('ribbonCustom', { hidden, names, custom }); applyRibbonCustom();
}

/* =================== προσαρμογή πληκτρολογίου =================== */
const comboOf = (e) => [e.ctrlKey && 'Ctrl', e.altKey && 'Alt', e.shiftKey && 'Shift', e.key.length === 1 ? (e.code.startsWith('Key') ? e.code.slice(3) : e.code.startsWith('Digit') ? e.code.slice(5) : e.key.toUpperCase()) : e.key === '+' || e.code === 'NumpadAdd' ? 'Plus' : e.key].filter(Boolean).join('+');
async function customizeKeys(preCmd = null) {
  closeMenus(); const idx = commandIndex(); const keys = store.get('customKeys', {});
  const styles = $$('#stylesGallery [data-style]').map((b) => ({ id: b.dataset.style, name: b.title.replace(/ \(.*\)$/, '') }));
  const r = await dialog('Προσαρμογή πληκτρολογίου', `<div class="grid2"><div><label>Κατηγορίες</label><select id="kbCat" size="4" style="width:100%"><option value="cmd" selected>Εντολές</option><option value="style">Στυλ</option><option value="sym">Σύμβολα</option></select><label>Αναζήτηση</label><input type="search" id="kbFind"></div>
    <div><label>Στοιχεία</label><select id="kbItems" size="9" style="width:100%"></select><input type="text" id="kbSym" placeholder="Σύμβολο (π.χ. €, ©, →)" hidden></div></div>
    <div class="grid2"><div><label>Τρέχοντα πλήκτρα</label><select id="kbCur" size="3" style="width:100%"></select><button type="button" class="pill sm" id="kbRemove">Κατάργηση</button></div><div><label>Πατήστε το νέο πλήκτρο συντόμευσης</label><input type="text" id="kbNew" readonly placeholder="π.χ. Ctrl+Alt+K"><div class="muted small" id="kbAssigned"></div><button type="button" class="pill sm primary" id="kbAssign">Ανάθεση</button></div></div>
    <div class="ms-row"><button type="button" class="pill sm" id="kbResetAll">Επαναφορά όλων</button><span class="muted small">Συμβουλή: Ctrl+Alt+Plus και μετά κλικ σε κουμπί της κορδέλας για ανάθεση πλήκτρων σε αυτό.</span></div>`,
  [{ label: 'Κλείσιμο', value: 'ok', primary: true }], (d) => {
    const g = (id) => d.querySelector('#' + id); let cat = 'cmd';
    const items = () => (cat === 'cmd' ? idx.filter((e) => !e.raw).map((e) => ({ v: e.cmd, t: `${e.label}${e.tab ? ' — ' + e.tab : ''}` })) : cat === 'style' ? styles.map((s) => ({ v: s.id, t: s.name })) : []);
    const fill = () => { const q = norm(g('kbFind').value); g('kbItems').innerHTML = items().filter((x) => !q || norm(x.t).includes(q)).map((x) => `<option value="${escHtml(x.v)}">${escHtml(x.t)}</option>`).join(''); g('kbSym').hidden = cat !== 'sym'; g('kbItems').hidden = cat === 'sym'; cur(); };
    const target = () => (cat === 'sym' ? g('kbSym').value : g('kbItems').value);
    const cur = () => { const t = target(); g('kbCur').innerHTML = Object.entries(store.get('customKeys', {})).filter(([, v]) => v.type === cat && v.v === t).map(([k]) => `<option>${k}</option>`).join(''); };
    g('kbCat').addEventListener('change', () => { cat = g('kbCat').value; fill(); }); g('kbFind').addEventListener('input', fill); g('kbItems').addEventListener('change', cur); g('kbSym').addEventListener('input', cur);
    g('kbNew').dataset.captureKeys = '1'; g('kbNew')._onKey = (e) => { if (['Control', 'Alt', 'Shift', 'Meta'].includes(e.key)) return; const c = comboOf(e); g('kbNew').value = c; const ex = store.get('customKeys', {})[c]; g('kbAssigned').textContent = ex ? `Ανατέθηκε σε: ${ex.label || ex.v}` : 'Δεν έχει ανατεθεί.'; };
    g('kbAssign').onclick = () => { const k = g('kbNew').value; const t = target(); if (!k || !t) return; const all = store.get('customKeys', {}); const label = cat === 'sym' ? t : g('kbItems').selectedOptions[0]?.textContent || t; all[k] = { type: cat, v: t, label }; store.set('customKeys', all); cur(); toast(`${escHtml(k)} → ${escHtml(label)}`); };
    g('kbRemove').onclick = () => { const k = g('kbCur').value; if (!k) return; const all = store.get('customKeys', {}); delete all[k]; store.set('customKeys', all); cur(); };
    g('kbResetAll').onclick = () => { store.set('customKeys', {}); cur(); toast('Όλες οι προσαρμοσμένες συντομεύσεις καταργήθηκαν.'); };
    fill(); if (preCmd) { g('kbItems').value = preCmd; cur(); g('kbNew').focus(); }
  });
  void r;
}
let pickNext = false;
function keyHandler() {
  // πεδία που «πιάνουν» συνδυασμούς πλήκτρων: πριν από κάθε άλλη συντόμευση
  window.addEventListener('keydown', (e) => { const t = document.activeElement; if (t?.dataset?.captureKeys) { e.preventDefault(); e.stopImmediatePropagation(); t._onKey?.(e); } }, true);
  window.addEventListener('keydown', (e) => {
    if (document.querySelector('#dlg[open]') || e.target.closest?.('#tellMe')) return;
    if (e.ctrlKey && e.altKey && (e.key === '+' || e.code === 'NumpadAdd' || e.code === 'Equal')) { e.preventDefault(); pickNext = true; document.body.classList.add('kb-pick'); toast('Κάνε κλικ σε ένα κουμπί της κορδέλας για να του αναθέσεις πλήκτρα.'); return; }
    if (e.altKey && !e.ctrlKey && (e.code === 'KeyQ')) { e.preventDefault(); tellMe(); return; }
    if (e.key === 'F1' && !e.ctrlKey && !e.altKey && !e.shiftKey) { e.preventDefault(); helpDialog(); return; }
    if (!e.ctrlKey && !e.altKey && !/^F\d+$/.test(e.key)) return;
    const k = comboOf(e); const m = store.get('customKeys', {})[k]; if (!m) return;
    e.preventDefault(); e.stopImmediatePropagation();
    if (m.type === 'cmd') { const en = commandIndex().find((x) => x.cmd === m.v); if (en) runEntry(en); else commands[m.v]?.(); }
    if (m.type === 'style') $(`#stylesGallery [data-style="${CSS.escape(m.v)}"]`)?.click();
    if (m.type === 'sym') editor.chain().focus().insertContent(m.v).run();
  }, true);
  document.addEventListener('click', (e) => { if (!pickNext) return; const b = e.target.closest('[data-cmd]'); if (!b) return; e.preventDefault(); e.stopImmediatePropagation(); pickNext = false; document.body.classList.remove('kb-pick'); customizeKeys(b.dataset.cmd); }, true);
}

/* =================== επιπλέον επιλογές =================== */
const setting = (id, title, small, ctrl) => `<div class="setting"><div><b>${title}</b>${small ? `<small>${small}</small>` : ''}</div>${ctrl}</div>`;
const sw = (id, on) => `<label class="switch"><input type="checkbox" id="${id}" ${on ? 'checked' : ''} /><span></span></label>`;
const OPT2 = {
  optPageGap: ['pageGap', true], optShowHl: ['showHighlight', true], optDocTips: ['docTips', true], optFieldShade: ['fieldShading', 'selected'], optBmBrackets: ['bookmarkBrackets', false], optCropMarks: ['cropMarks', false], optPicPh: ['picPlaceholders', false], optExpandHeads: ['expandHeadings', true],
  optDragDrop: ['dragDrop', true], optStylePrompt: ['stylePrompt', false], optScrollbars: ['scrollbars', true], optKeyTips: ['shortcutsInTips', true], optTouch: ['touchMode', false], optLive: ['livePreview', true],
  optDefFolder: ['defaultFolder', ''], optTplFolder: ['templatesFolder', ''], optAddress: ['userAddress', ''], optCompat: ['layoutCompat', 'word2019'],
};
function injectOptions() {
  const disp = $('[data-opt-page="display"]'); const adv = $('[data-opt-page="advanced"]'); const gen = $('[data-opt-page="general"]'); if (!disp || $('#optPageGap')) return;
  disp.insertAdjacentHTML('afterbegin', `<h3>Επιλογές εμφάνισης σελίδας</h3>${setting('', 'Εμφάνιση λευκού διαστήματος ανάμεσα στις σελίδες', 'Στη Διάταξη εκτύπωσης.', sw('optPageGap', true))}${setting('', 'Εμφάνιση επισημάνσεων', 'Το χρώμα επισήμανσης κειμένου.', sw('optShowHl', true))}${setting('', 'Εμφάνιση συμβουλών εγγράφου κατά την τοποθέτηση του δείκτη', 'Π.χ. διεύθυνση συνδέσμου, σχόλια.', sw('optDocTips', true))}`);
  adv.insertAdjacentHTML('beforeend', `<h3>Επιλογές επεξεργασίας για προχωρημένους</h3>${setting('', 'Να επιτρέπεται η μεταφορά και απόθεση κειμένου', '', sw('optDragDrop', true))}${setting('', 'Ερώτηση για ενημέρωση στυλ', 'Όταν εφαρμόζεις ξανά ένα στυλ σε κείμενο με αλλαγμένη μορφή.', sw('optStylePrompt', false))}${setting('', 'Ζωντανή προεπισκόπηση', 'Προσωρινή εμφάνιση γραμματοσειράς/στυλ/χρώματος όσο περνά το ποντίκι από πάνω.', sw('optLive', true))}
    <h3>Εμφάνιση περιεχομένου εγγράφου</h3>${setting('', 'Σκίαση πεδίων', '', `<select id="optFieldShade" class="select"><option value="never">Ποτέ</option><option value="always">Πάντα</option><option value="selected">Όταν επιλέγεται</option></select>`)}${setting('', 'Εμφάνιση αγκυλών σελιδοδεικτών', '', sw('optBmBrackets', false))}${setting('', 'Εμφάνιση σημαδιών περικοπής', '', sw('optCropMarks', false))}${setting('', 'Εμφάνιση κράτησης θέσης εικόνων', 'Πλαίσια αντί για εικόνες (πιο γρήγορη κύλιση).', sw('optPicPh', false))}${setting('', 'Επεκταμένες επικεφαλίδες κατά το άνοιγμα', '', sw('optExpandHeads', true))}
    <h3>Οθόνη</h3>${setting('', 'Εμφάνιση γραμμών κύλισης', '', sw('optScrollbars', true))}${setting('', 'Εμφάνιση πλήκτρων συντόμευσης στις συμβουλές οθόνης', '', sw('optKeyTips', true))}${setting('', 'Λειτουργία αφής', 'Μεγαλύτερα κουμπιά και αποστάσεις.', sw('optTouch', false))}
    <h3>Θέσεις αρχείων</h3>${setting('', 'Προεπιλεγμένος φάκελος εγγράφων', '', `<div class="ms-row"><input id="optDefFolder" class="select" style="width:220px" readonly><button class="pill sm" data-pick-folder="optDefFolder">Αλλαγή…</button></div>`)}${setting('', 'Φάκελος προσωπικών προτύπων', '', `<div class="ms-row"><input id="optTplFolder" class="select" style="width:220px" readonly><button class="pill sm" data-pick-folder="optTplFolder">Αλλαγή…</button></div>`)}${setting('', 'Θέση αρχείων ανάκτησης', 'Τα αντίγραφα ανάκτησης κρατιούνται στα δεδομένα της εφαρμογής.', '<span class="muted small">%APPDATA%\\DOC</span>')}
    <h3>Συμβατότητα</h3>${setting('', 'Διάταξη αυτού του εγγράφου σαν να δημιουργήθηκε σε', 'Επηρεάζει τη ρύθμιση συμβατότητας που γράφεται στο .docx.', `<select id="optCompat" class="select"><option value="word2019">Word 2013–2024</option><option value="word2010">Word 2010</option><option value="word2007">Word 2007</option><option value="word2003">Word 2003</option></select>`)}`);
  $('[data-opt-page="general"] .setting')?.insertAdjacentHTML('afterend', setting('', 'Διεύθυνση αλληλογραφίας', 'Χρησιμοποιείται ως διεύθυνση αποστολέα στους φακέλους.', '<textarea id="optAddress" class="select" rows="3" style="width:240px"></textarea>'));
  for (const [id, [k, d]] of Object.entries(OPT2)) { const el = document.getElementById(id); if (!el) continue; const v = store.get(k, d); if (el.type === 'checkbox') el.checked = !!v; else el.value = v; el.addEventListener('change', () => { store.set(k, el.type === 'checkbox' ? el.checked : el.value); applyOpt2(); }); }
  $$('[data-pick-folder]').forEach((b) => b.addEventListener('click', async () => { if (!P.isDesktop) return toast('Χρειάζεται η εφαρμογή υπολογιστή.'); try { const { open } = await import('@tauri-apps/plugin-dialog'); const p = await open({ directory: true }); if (p) { const el = document.getElementById(b.dataset.pickFolder); el.value = p; el.dispatchEvent(new Event('change')); } } catch (e) { toast(escHtml(e.message || String(e)), null, true); } }));
  const unit = $('#optUnit'); if (unit && !unit.querySelector('[value="pt"]')) unit.insertAdjacentHTML('beforeend', '<option value="pt">Στιγμές (pt)</option><option value="pi">Πίκες (pica)</option>');
}
function applyOpt2() {
  const g = (k, d) => store.get(k, d); const b = document.body.classList;
  b.toggle('no-page-gap', !g('pageGap', true)); b.toggle('hide-highlight', !g('showHighlight', true)); b.toggle('no-doc-tips', !g('docTips', true));
  b.toggle('field-shade-always', g('fieldShading', 'selected') === 'always'); b.toggle('field-shade-never', g('fieldShading', 'selected') === 'never');
  b.toggle('bm-brackets', g('bookmarkBrackets', false)); b.toggle('crop-marks', g('cropMarks', false)); b.toggle('pic-placeholders', g('picPlaceholders', false));
  b.toggle('no-scrollbars', !g('scrollbars', true)); b.toggle('touch-mode', g('touchMode', false));
  for (const el of $$('[data-cmd][title]')) { const t = el.title.replace(/ \((Ctrl|Alt|Shift|F\d)[^)]*\)$/, ''); if (!el.dataset.titleFull) el.dataset.titleFull = el.title; el.title = g('shortcutsInTips', true) ? el.dataset.titleFull : t; }
}

export function init() {
  editor.registerPlugin(livePreview); wirePreview();
  editor.registerPlugin(new Plugin({ key: new PluginKey('noDragDrop'), props: { handleDrop: (view, ev, slice, moved) => !store.get('dragDrop', true) && !!moved, handleDOMEvents: { dragstart: (view, ev) => { if (!store.get('dragDrop', true) && view.dom.contains(ev.target) && !ev.target.closest?.('img')) { ev.preventDefault(); return true; } return false; } } } }));
  ribbonModeButton(); const m = store.get('ribbonMode', store.get('ribbonMin', false) ? 'tabs' : 'full'); if (m !== 'full') setRibbonMode(m);
  injectOptions(); applyOpt2(); applyRibbonCustom(); keyHandler();
  // αυτόματη απόκρυψη: εμφάνιση όταν το ποντίκι πάει στην κορυφή
  document.addEventListener('mousemove', (e) => { if (!document.body.classList.contains('ribbon-auto')) return; document.body.classList.toggle('ribbon-auto-show', e.clientY < 40 || !!e.target.closest?.('.tabs, .ribbon, .menu, .titlebar')); });
  // επικεφαλίδες συμπτυγμένες στο άνοιγμα
  window.addEventListener('doc-opened', () => { if (!store.get('expandHeadings', true)) { editor.state.doc.forEach((n, pos) => { if (n.type.name === 'heading') outlineCtx.collapsed.add(pos); }); editor.view.dispatch(editor.state.tr.setMeta(okey, Date.now()).setMeta('addToHistory', false)); } });
  // αλλαγή μονάδων pt/pica στον χάρακα δεν υποστηρίζεται — ο χάρακας δείχνει cm/in, οι διάλογοι δέχονται «12pt» ή «1pi»
  Object.assign(commands, { tellMe, help: helpDialog, customizeRibbon, customizeKeys: () => customizeKeys(), ribbonModeMenu: () => import('../app/ui.js').then((u) => u.toggleMenu('#ribbonModeMenu')), toggleTouch: () => { closeMenus(); store.set('touchMode', !store.get('touchMode', false)); applyOpt2(); toast(store.get('touchMode', false) ? 'Λειτουργία αφής.' : 'Λειτουργία ποντικιού.'); } });
  // κουμπί «Πείτε μου» στη γραμμή τίτλου
  $('.search-pill')?.insertAdjacentHTML('afterend', '<button class="search-pill tellme-pill" data-cmd="tellMe" title="Πείτε μου τι θέλετε να κάνετε (Alt+Q)"><i data-lucide="lightbulb"></i><span>Πείτε μου</span></button>');
  icons();
}
