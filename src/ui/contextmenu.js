// Δεξί κλικ όπως στο Word: προτάσεις ορθογραφίας (λεξικά των Windows), επικόλληση, μορφοποίηση,
// σύνδεσμος, σχόλιο, συνώνυμα, μετάφραση και ειδικές επιλογές για πίνακα και εικόνα.
import { $, commands, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import * as P from '../core/platform.js';

const ignored = new Set();
const menu = () => $('#ctxMenu');
const close = () => { const m = menu(); if (m) m.hidden = true; };

/** Γλώσσα λέξης: ελληνικά αν έχει ελληνικούς χαρακτήρες, αλλιώς η γλώσσα επιμέλειας. */
const langOf = (w) => (/[Ͱ-Ͽἀ-῿]/.test(w) ? 'el-GR' : { en: 'en-US', de: 'de-DE', fr: 'fr-FR', es: 'es-ES', it: 'it-IT' }[state.lang] || 'en-US');

function wordRangeAt(pos) {
  const $p = editor.state.doc.resolve(pos);
  if (!$p.parent.isTextblock) return null;
  const t = $p.parent.textContent; const off = $p.parentOffset;
  const a = t.slice(0, off).match(/[\p{L}\p{M}\p{N}'’-]*$/u)[0].length; const b = t.slice(off).match(/^[\p{L}\p{M}\p{N}'’-]*/u)[0].length;
  if (!a && !b) return null;
  return { from: pos - a, to: pos + b, word: t.slice(off - a, off + b).replace(/^['’-]+|['’-]+$/g, '') };
}

async function spelling(word) {
  if (!P.isDesktop || !word || word.length < 2 || /\d/.test(word) || ignored.has(word.toLowerCase())) return null;
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    const [ok, list] = await invoke('spell_check', { word, lang: langOf(word) });
    return ok ? null : list;
  } catch { return null; }
}

const item = (label, cmd, { icon = '', kbd = '', cls = '', attrs = '' } = {}) =>
  `<button class="cx-item ${cls}" ${cmd ? `data-cx="${cmd}"` : ''} ${attrs}>${icon ? `<i data-lucide="${icon}"></i>` : '<i class="cx-noicon"></i>'}<span>${label}</span>${kbd ? `<kbd>${kbd}</kbd>` : ''}</button>`;
const sub = (label, icon, inner) => `<div class="cx-sub">${item(label, '', { icon, cls: 'has-sub' })}<div class="cx-subm">${inner}</div></div>`;
const sep = '<div class="cx-sep"></div>';

let actions = {};
async function open(e) {
  const v = editor.view;
  const hit = v.posAtCoords({ left: e.clientX, top: e.clientY });
  const sel = editor.state.selection;
  // όπως στο Word: αν το κλικ είναι έξω από την επιλογή, ο κέρσορας πηγαίνει εκεί
  if (hit && !(sel.from <= hit.pos && hit.pos <= sel.to && !sel.empty) && !sel.node) editor.commands.setTextSelection(hit.pos);
  const fieldEl = e.target.closest?.('.doc-field');
  if (fieldEl) { try { editor.commands.setNodeSelection(v.posAtDOM(fieldEl, 0)); } catch { /* */ } }
  const isField = editor.state.selection.node?.type.name === 'docField';
  const { empty } = editor.state.selection;
  const w = hit && !isField ? wordRangeAt(hit.pos) : null;
  const inTable = editor.isActive('table'); const isImg = editor.state.selection.node?.type.name === 'image';
  const href = editor.getAttributes('link').href;
  actions = {};
  let html = '';
  // γραμματική: προτάσεις από τη μπλε υπογράμμιση
  const gEl = e.target.closest?.('.gram-err');
  if (gEl && empty) {
    let reps = []; try { reps = JSON.parse(gEl.dataset.grep || '[]'); } catch { /* */ }
    let gFrom; try { gFrom = v.posAtDOM(gEl, 0); } catch { gFrom = null; }
    const frag = gEl.dataset.gfrag || gEl.textContent; const gTo = gFrom != null ? gFrom + frag.length : null;
    html += `<div class="cx-label">${escHtml(gEl.dataset.gmsg || 'Γραμματική')}</div>`;
    reps.slice(0, 4).forEach((r, i) => { actions['gr' + i] = () => editor.chain().focus().insertContentAt({ from: gFrom, to: gTo }, r).run(); html += item(`<b>${escHtml(r === ' ' ? '(ένα κενό)' : r)}</b>`, 'gr' + i); });
    actions.gIgnore = () => import('./grammarui.js').then((G) => G.ignore(frag, gEl.dataset.gmsg));
    actions.gRule = () => import('./grammarui.js').then((G) => G.disableRule(gEl.dataset.gmsg));
    html += item('Παράβλεψη μία φορά', 'gIgnore', { icon: 'eye-off' }) + item('Να μη γίνεται έλεγχος για αυτό το ζήτημα', 'gRule', { icon: 'ban' }) + sep;
  }
  const sugg = w && empty && !gEl ? await spelling(w.word) : null;
  if (sugg) {
    html += sugg.length ? sugg.map((s, i) => { actions['sg' + i] = () => editor.chain().focus().insertContentAt({ from: w.from, to: w.to }, s).run(); return item(`<b>${escHtml(s)}</b>`, 'sg' + i); }).join('') : item('<i>(Καμία πρόταση ορθογραφίας)</i>', '', { cls: 'disabled' });
    actions.ignore = () => { ignored.add(w.word.toLowerCase()); toast(`Η λέξη «${escHtml(w.word)}» θα αγνοείται σε αυτή τη συνεδρία.`); };
    actions.addDict = async () => {
      try { const { invoke } = await import('@tauri-apps/api/core'); await invoke('spell_add', { word: w.word, lang: langOf(w.word) }); ignored.add(w.word.toLowerCase()); toast(`Η λέξη «${escHtml(w.word)}» προστέθηκε στο λεξικό.`); }
      catch (err) { toast(escHtml(String(err)), null, true); }
    };
    html += item('Παράβλεψη όλων', 'ignore', { icon: 'eye-off' }) + item('Προσθήκη στο λεξικό', 'addDict', { icon: 'book-plus' }) + sep;
  }
  html += item('Αποκοπή', 'cut', { icon: 'scissors', kbd: 'Ctrl+X', cls: empty ? 'disabled' : '' })
    + item('Αντιγραφή', 'copy', { icon: 'copy', kbd: 'Ctrl+C', cls: empty ? 'disabled' : '' })
    + `<div class="cx-label">Επιλογές επικόλλησης:</div><div class="cx-row">
        <button class="cx-ico" data-cx="paste" title="Διατήρηση μορφοποίησης προέλευσης"><i data-lucide="clipboard-paste"></i></button>
        <button class="cx-ico" data-cx="pastePlain" title="Διατήρηση μόνο του κειμένου"><i data-lucide="clipboard-type"></i></button></div>` + sep;
  if (isField) {
    html += item('Ενημέρωση πεδίου', 'updateFields', { icon: 'refresh-cw', kbd: 'F9' }) + item('Επεξεργασία πεδίου…', 'editField', { icon: 'braces' })
      + item('Εναλλαγή κωδικών πεδίου', 'toggleFieldCode', { icon: 'code', kbd: 'Shift+F9' }) + item(editor.state.selection.node.attrs.locked ? 'Ξεκλείδωμα πεδίου' : 'Κλείδωμα πεδίου', editor.state.selection.node.attrs.locked ? 'unlockFields' : 'lockFields', { icon: 'lock', kbd: editor.state.selection.node.attrs.locked ? 'Ctrl+Shift+F11' : 'Ctrl+F11' })
      + item('Μετατροπή σε κείμενο', 'unlinkFields', { icon: 'unlink', kbd: 'Ctrl+Shift+F9' }) + sep;
  }
  if (isImg) {
    html += item('Αλλαγή εικόνας…', 'imgReplace', { icon: 'image' }) + item('Εναλλακτικό κείμενο…', 'imgAlt', { icon: 'text' })
      + item('Εισαγωγή λεζάντας…', 'caption', { icon: 'captions' }) + item('Επαναφορά μεγέθους', 'imgReset', { icon: 'rotate-ccw' }) + sep;
  }
  if (inTable) {
    html += sub('Εισαγωγή', 'table', item('Εισαγωγή γραμμής επάνω', 'addRowBefore') + item('Εισαγωγή γραμμής κάτω', 'addRowAfter') + item('Εισαγωγή στήλης αριστερά', 'addColumnBefore') + item('Εισαγωγή στήλης δεξιά', 'addColumnAfter'))
      + sub('Διαγραφή', 'trash-2', item('Διαγραφή γραμμής', 'deleteRow') + item('Διαγραφή στήλης', 'deleteColumn') + item('Διαγραφή πίνακα', 'deleteTable'))
      + item('Συγχώνευση κελιών', 'mergeCells', { icon: 'combine' }) + item('Διαίρεση κελιού', 'splitCell', { icon: 'split' }) + sep;
  }
  html += item('Γραμματοσειρά…', 'fontDialog', { icon: 'type', kbd: 'Ctrl+D' }) + item('Παράγραφος…', 'paragraphDialog', { icon: 'pilcrow' })
    + sub('Κουκκίδες & αρίθμηση', 'list', item('Κουκκίδες', 'bulletList', { icon: 'list' }) + item('Αρίθμηση', 'orderedList', { icon: 'list-ordered' }) + item('Λίστα εργασιών', 'taskList', { icon: 'list-checks' })) + sep;
  if (href) {
    actions.openLink = () => P.openUrl(href);
    actions.copyLink = () => navigator.clipboard?.writeText(href).then(() => toast('Ο σύνδεσμος αντιγράφηκε.'));
    actions.removeLink = () => editor.chain().focus().extendMarkRange('link').unsetLink().run();
    html += item('Επεξεργασία συνδέσμου…', 'link', { icon: 'link' }) + item('Άνοιγμα συνδέσμου', 'openLink', { icon: 'external-link' })
      + item('Αντιγραφή συνδέσμου', 'copyLink', { icon: 'clipboard-copy' }) + item('Κατάργηση συνδέσμου', 'removeLink', { icon: 'unlink' });
  } else html += item('Σύνδεσμος…', 'link', { icon: 'link', kbd: 'Ctrl+K' });
  html += item('Νέο σχόλιο', 'addComment', { icon: 'message-square-plus', kbd: 'Ctrl+Alt+M' }) + sep;
  const q = !empty ? editor.state.doc.textBetween(editor.state.selection.from, editor.state.selection.to, ' ').slice(0, 40) : (w?.word || '');
  if (q) { actions.findWord = () => { $('#findInput').value = q; commands.find(); }; html += item(`Αναζήτηση «${escHtml(q.length > 24 ? q.slice(0, 24) + '…' : q)}»`, 'findWord', { icon: 'search' }); }
  if (q) actions.defineIt = () => commands.defineWordFor?.(q);
  html += (q && !/\s/.test(q.trim()) ? item('Ορισμός', 'defineIt', { icon: 'book-a' }) : '') + item('Συνώνυμα', 'thesaurus', { icon: 'book-open-text' })
    + sub('Μετάφραση', 'languages', ['English|Αγγλικά', 'Ελληνικά|Ελληνικά', 'Deutsch|Γερμανικά', 'Français|Γαλλικά', 'Español|Ισπανικά', 'Italiano|Ιταλικά'].map((x) => { const [l, n] = x.split('|'); return item(`στα ${n}`, '', { attrs: `data-translate="sel|${l}"` }); }).join(''))
    + item('Ανάγνωση φωναχτά', 'readAloud', { icon: 'volume-2' })
    + item('Ρώτα το Claude', 'claudeOnSelection', { icon: 'sparkles', cls: 'claude' });
  const m = menu();
  m.innerHTML = html; m.hidden = false; icons();
  const r = m.getBoundingClientRect();
  m.style.left = Math.max(4, Math.min(e.clientX, window.innerWidth - r.width - 6)) + 'px';
  m.style.top = Math.max(4, Math.min(e.clientY, window.innerHeight - r.height - 6)) + 'px';
  m.classList.toggle('flip', e.clientX + r.width + 220 > window.innerWidth);
}

export function init() {
  const m = document.createElement('div'); m.id = 'ctxMenu'; m.className = 'ctx-menu'; m.hidden = true; document.body.appendChild(m);
  editor.view.dom.addEventListener('contextmenu', (e) => {
    if (e.shiftKey) return; // Shift + δεξί κλικ: το μενού του συστήματος
    e.preventDefault(); closeMenus(); $('#miniBar').hidden = true;
    open(e);
  });
  m.addEventListener('mousedown', (e) => e.preventDefault());
  m.addEventListener('click', (e) => {
    const b = e.target.closest('[data-cx], [data-translate]'); if (!b || b.classList.contains('disabled') || b.classList.contains('has-sub')) return;
    if (b.dataset.translate) { setTimeout(close, 0); return; } // το χειρίζεται η Αναθεώρηση → Μετάφραση
    close();
    const k = b.dataset.cx; (actions[k] || commands[k])?.();
  });
  document.addEventListener('mousedown', (e) => { if (!e.target.closest('#ctxMenu')) close(); });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') close(); });
  window.addEventListener('blur', close);
  $('#canvas').addEventListener('scroll', close, { passive: true });
}
