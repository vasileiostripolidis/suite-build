// Καρτέλα «Αρχείο»: Αρχική, Νέο, Άνοιγμα, Αποθήκευση, Εκτύπωση, Εξαγωγή, Πληροφορίες, Επιλογές, Σχετικά.
import { S, $, commands, esc, toast } from './state.js';
import { icons } from './icons.js';
import { THEMES, newPresentation, textFrom } from '../core/model.js';
import { slideCanvas } from './thumbs.js';
import * as F from './files.js';
import { getUpdateSettings, setUpdateSettings, checkForUpdates } from './updates.js';
import { version as APP_VERSION } from '../../package.json';

let root = null;
const NAV = [['home', 'house', 'Αρχική'], ['new', 'file-plus', 'Νέο'], ['open', 'folder-open', 'Άνοιγμα'], '-', ['info', 'info', 'Πληροφορίες'], ['save', 'save', 'Αποθήκευση'], ['saveas', 'save-all', 'Αποθήκευση ως'], ['print', 'printer', 'Εκτύπωση'], ['export', 'file-output', 'Εξαγωγή'], '-', ['options', 'settings', 'Επιλογές'], ['about', 'circle-help', 'Σχετικά']];

export function openBackstage(page = 'home') {
  if (S.editing) commands.endEdit?.();
  closeBackstage(); root = document.createElement('div'); root.className = 'backstage';
  root.innerHTML = `<nav class="bs-nav"><button class="bs-back" data-x title="Πίσω (Esc)"><i data-lucide="arrow-left"></i></button>${NAV.map((n) => (n === '-' ? '<div class="bs-sep"></div>' : `<button data-p="${n[0]}"><i data-lucide="${n[1]}"></i>${n[2]}</button>`)).join('')}<span class="grow"></span></nav><div class="bs-body"></div>`;
  document.body.appendChild(root); icons(root);
  root.querySelector('[data-x]').onclick = closeBackstage;
  root.querySelector('.bs-nav').addEventListener('click', (e) => { const p = e.target.closest('[data-p]')?.dataset.p; if (!p) return; if (p === 'save') { closeBackstage(); F.save(); return; } if (p === 'saveas') { closeBackstage(); F.saveAs(); return; } show(p); });
  root.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeBackstage(); }); root.tabIndex = -1; root.focus();
  show(page);
}
export function closeBackstage() { root?.remove(); root = null; }
export const backstageOpen = () => !!root;

function themeCard(t) {
  const p = newPresentation({ theme: t.id }); const sl = p.slides[0]; sl.shapes[0].text.paras = textFrom(t.id === 'office' ? 'Κενή παρουσίαση' : t.name);
  const save = S.pres; S.pres = p; const cv = slideCanvas(sl, 200); S.pres = save;
  const b = document.createElement('button'); b.className = 'tpl-card'; b.style.width = '200px';
  const th = document.createElement('div'); th.className = 'thumb'; th.style.height = 'auto'; th.style.lineHeight = '0'; th.appendChild(cv); b.appendChild(th);
  b.insertAdjacentHTML('beforeend', `<b>${t.id === 'office' ? 'Κενή παρουσίαση' : esc(t.name)}</b>`);
  b.onclick = async () => { if (!(await F.confirmDiscard())) return; closeBackstage(); commands.newPresentation(t.id); };
  return b;
}
function recentList(limit = 20) {
  const list = F.recent().slice(0, limit);
  if (!list.length) return '<ul class="recent"><li class="empty">Δεν υπάρχουν πρόσφατες παρουσιάσεις.</li></ul>';
  return `<ul class="recent">${list.map((r) => `<li data-path="${esc(r.path)}"><i data-lucide="presentation"></i><span>${esc(r.name)}</span><small>${esc(r.path)}</small></li>`).join('')}</ul>`;
}
function wireRecent(el) { el.querySelectorAll('[data-path]').forEach((li) => { li.onclick = async () => { if (!(await F.confirmDiscard())) return; closeBackstage(); F.openPath(li.dataset.path); }; }); }

function show(page) {
  root.querySelectorAll('.bs-nav [data-p]').forEach((b) => b.classList.toggle('on', b.dataset.p === page));
  const body = root.querySelector('.bs-body'); body.textContent = '';
  if (page === 'home' || page === 'new') {
    body.innerHTML = `<div class="bs-home-head"><h1>${page === 'home' ? 'Καλή σας μέρα' : 'Νέο'}</h1></div><div class="bs-cards" id="bsThemes"></div>${page === 'home' ? `<h2>Πρόσφατα</h2>${recentList(8)}` : ''}`;
    const cards = body.querySelector('#bsThemes'); for (const t of THEMES) cards.appendChild(themeCard(t));
  } else if (page === 'open') {
    body.innerHTML = `<h1>Άνοιγμα</h1><button class="bs-big" id="bsBrowse"><i data-lucide="folder-open"></i>Αναζήτηση…</button><h2>Πρόσφατα</h2>${recentList()}`;
    body.querySelector('#bsBrowse').onclick = () => { closeBackstage(); F.openDialog(); };
  } else if (page === 'info') {
    const p = S.pres; const n = p.slides.length; const media = Object.keys(p.media).length;
    body.innerHTML = `<h1>Πληροφορίες</h1><div class="bs-box"><h3>${esc($('#docName').textContent)}</h3>${S.file?.path ? `<small>${esc(S.file.path)}</small>` : '<small>Δεν έχει αποθηκευτεί σε αρχείο.</small>'}</div>
      <div class="bs-box"><h3>Ιδιότητες</h3><label class="fld">Τίτλος<input id="bsTitle" value="${esc(p.props?.title || '')}" class="sel" style="width:340px;height:30px"></label><label class="fld">Συντάκτης<input id="bsAuthor" value="${esc(p.props?.author || '')}" class="sel" style="width:340px;height:30px"></label>
      <div>Διαφάνειες: <b>${n}</b> · Κρυφές: <b>${p.slides.filter((s) => s.hidden).length}</b> · Εικόνες: <b>${media}</b> · Μέγεθος: <b>${Math.round(p.size.w / 72 * 2.54 * 10) / 10} × ${Math.round(p.size.h / 72 * 2.54 * 10) / 10} εκ.</b></div></div>`;
    const upd = () => S.hist.change('Ιδιότητες', () => { p.props = { ...p.props, title: body.querySelector('#bsTitle').value, author: body.querySelector('#bsAuthor').value }; }, { key: 'props' });
    body.querySelector('#bsTitle').oninput = upd; body.querySelector('#bsAuthor').oninput = upd;
  } else if (page === 'print') {
    body.innerHTML = `<h1>Εκτύπωση</h1><div class="bs-list"><button class="bs-item" data-a="all"><i data-lucide="printer"></i><div>Εκτύπωση όλων των διαφανειών<small>Μία διαφάνεια ανά σελίδα (οι κρυφές παραλείπονται)</small></div></button><button class="bs-item" data-a="current"><i data-lucide="file"></i><div>Εκτύπωση τρέχουσας διαφάνειας<small>Διαφάνεια ${S.cur + 1}</small></div></button></div>`;
    body.querySelectorAll('[data-a]').forEach((b) => { b.onclick = () => { closeBackstage(); F.printSlides(b.dataset.a); }; });
  } else if (page === 'export') {
    body.innerHTML = `<h1>Εξαγωγή</h1><div class="bs-list">
      <button class="bs-item" data-a="pdf"><i data-lucide="file-text"></i><div>Δημιουργία εγγράφου PDF<small>Διατηρεί τη διάταξη και τις γραμματοσειρές· κατάλληλο για αποστολή και εκτύπωση</small></div></button>
      <button class="bs-item" data-a="png"><i data-lucide="image"></i><div>Αποθήκευση τρέχουσας διαφάνειας ως εικόνα PNG<small>1920 pixel πλάτος</small></div></button>
      <button class="bs-item" data-a="ppsx"><i data-lucide="presentation"></i><div>Αποθήκευση ως Προβολή PowerPoint (.ppsx)<small>Ανοίγει απευθείας σε προβολή παρουσίασης</small></div></button>
      <button class="bs-item" data-a="potx"><i data-lucide="layout-template"></i><div>Αποθήκευση ως πρότυπο (.potx)</div></button></div>`;
    body.querySelectorAll('[data-a]').forEach((b) => { b.onclick = () => { closeBackstage(); F.exportAs(b.dataset.a); }; });
  } else if (page === 'options') {
    const u = getUpdateSettings();
    body.innerHTML = `<h1>Επιλογές</h1><div class="bs-box"><h3>Ενημερώσεις</h3>${u.locked ? '<p>Οι ενημερώσεις διαχειρίζονται από τον οργανισμό σας.</p>' : `<label class="fld">Έλεγχος για ενημερώσεις<select id="bsFreq" class="sel" style="width:240px">${[['launch', 'Σε κάθε εκκίνηση'], ['daily', 'Κάθε μέρα'], ['weekly', 'Κάθε εβδομάδα'], ['monthly', 'Κάθε μήνα'], ['manual', 'Μόνο χειροκίνητα']].map(([v, l]) => `<option value="${v}"${u.freq === v ? ' selected' : ''}>${l}</option>`).join('')}</select></label><label class="tg"><input type="checkbox" id="bsAuto"${u.auto ? ' checked' : ''}> Αυτόματη λήψη των ενημερώσεων</label><p><button class="pbtn" id="bsCheck">Έλεγχος τώρα</button></p><small>Με την ενημέρωση του PPT ενημερώνονται μαζί και οι άλλες εφαρμογές της σουίτας που είναι εγκατεστημένες.</small>`}</div>
      <div class="bs-box"><h3>Επεξεργασία</h3><label class="tg"><input type="checkbox" id="bsAutoSave"${localStorage.getItem('ppt.autosave') === '1' ? ' checked' : ''}> Αυτόματη αποθήκευση στο αρχείο κάθε 30 δευτερόλεπτα</label><label class="tg"><input type="checkbox" id="bsSpell"${S.spell !== false ? ' checked' : ''}> Ορθογραφικός έλεγχος κατά την πληκτρολόγηση</label></div>`;
    body.querySelector('#bsFreq')?.addEventListener('change', (e) => setUpdateSettings({ freq: e.target.value }));
    body.querySelector('#bsAuto')?.addEventListener('change', (e) => setUpdateSettings({ auto: e.target.checked }));
    body.querySelector('#bsCheck')?.addEventListener('click', () => checkForUpdates(true));
    body.querySelector('#bsAutoSave').addEventListener('change', (e) => { localStorage.setItem('ppt.autosave', e.target.checked ? '1' : '0'); $('#autoSaveTop').checked = e.target.checked; });
    body.querySelector('#bsSpell').addEventListener('change', (e) => { S.spell = e.target.checked; $('#notes').spellcheck = S.spell; });
  } else if (page === 'about') {
    body.innerHTML = `<h1>Σχετικά</h1><div class="bs-box" style="display:flex;gap:18px;align-items:center"><img src="/logo.png" width="72" height="72" alt=""><div><h3>PPT</h3>Suite ${APP_VERSION}<br>Παρουσιάσεις χωρίς σύνδεση, μέρος της σουίτας μαζί με το DOC, το XLS και το ONE.<br>Ανοίγει και αποθηκεύει αρχεία PowerPoint (.pptx). Χωρίς λογαριασμό και χωρίς παρακολούθηση.<br><small>© 2026 Τριπολίδης Βασίλειος · Δωρεάν χρήση, με επιφύλαξη παντός δικαιώματος.</small></div></div>
      <div class="bs-box"><h3>Συντομεύσεις</h3><table class="names-tbl">${[['F5 / Shift+F5', 'Προβολή από την αρχή / από την τρέχουσα'], ['Alt+F5', 'Προβολή παρουσιαστή'], ['Ctrl+M', 'Νέα διαφάνεια'], ['Ctrl+D', 'Διπλότυπο'], ['Ctrl+Z / Ctrl+Y', 'Αναίρεση / Επανάληψη'], ['F2 ή Enter', 'Επεξεργασία κειμένου του σχήματος'], ['Tab / Shift+Tab', 'Επίπεδο λίστας (στο κείμενο)'], ['Βέλη (+Ctrl)', 'Μετακίνηση σχήματος (λεπτή)'], ['Shift (σύρσιμο)', 'Ίσες πλευρές / ευθεία μετακίνηση'], ['Ctrl (σύρσιμο)', 'Αντίγραφο'], ['B / W στην προβολή', 'Μαύρη / λευκή οθόνη']].map(([k, d]) => `<tr><td><kbd>${k}</kbd></td><td>${d}</td></tr>`).join('')}</table></div>`;
  }
  icons(body); wireRecent(body);
  void toast;
}
