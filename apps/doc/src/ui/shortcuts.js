// Συντομεύσεις πληκτρολογίου και κλικ σε συνδέσμους.
import { $, ch, commands, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { insertLink, newComment, togglePainter } from './commands.js';
import { closeBackstage, newDoc, openDoc, save } from './file.js';
import { closeFind, openFind } from './find.js';
import { applyStyle, loadFonts } from './home.js';
import { setView } from './view.js';
import * as P from '../core/platform.js';



/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  /* ================= Keyboard ================= */
  document.addEventListener('keydown', (e) => {
    const mod = e.ctrlKey || e.metaKey;
    if (e.key === 'Escape') {
      if ($('#dlg').open) return;
      if (state.painter) return togglePainter();
      if (!$('#backstage').hidden) return closeBackstage();
      if (!$('#findbar').hidden) return closeFind();
      if (document.body.classList.contains('focus-mode')) return commands.focus();
    }
    if (!mod) { if (e.key === 'F12') { e.preventDefault(); save(true); } if (e.key === 'F7') { e.preventDefault(); commands.spell(); } return; }
    const k = e.key.toLowerCase();
    // Ctrl+Z / Ctrl+Y όταν η εστίαση δεν είναι στο κείμενο (π.χ. μετά από σύρσιμο στον χάρακα ή κλικ στην κορδέλα)
    if ((k === 'z' || k === 'y') && !e.altKey && !editor.view.dom.contains(document.activeElement) && !document.activeElement?.matches('input, textarea, select, [contenteditable="true"]')) {
      e.preventDefault(); return (k === 'y' || e.shiftKey) ? commands.redo() : commands.undo();
    }
    if (e.altKey && k === 'm') { e.preventDefault(); return newComment(); }
    if (e.shiftKey && k === 'e') { e.preventDefault(); return commands.trackToggle(); }
    if (e.shiftKey && (e.key === '>' || e.key === '.')) { e.preventDefault(); return commands.growFont(); }
    if (e.shiftKey && (e.key === '<' || e.key === ',')) { e.preventDefault(); return commands.shrinkFont(); }
    if (e.shiftKey && (e.key === '+' || e.code === 'Equal')) { e.preventDefault(); return commands.superscript(); }
    const map = {
      s: () => (e.shiftKey ? save(true) : save()), o: openDoc, n: () => newDoc(), p: commands.print,
      f: () => openFind(false), h: () => commands.replaceAdvanced(), k: insertLink,
      l: commands.alignLeft, e: commands.alignCenter, r: commands.alignRight, j: commands.alignJustify,
      y: commands.redo, '=': commands.subscript, '0': commands.zoom100,
    };
    if (map[k] && !(e.shiftKey && k !== 's')) { e.preventDefault(); map[k](); }
  }, true);
  /* ---------- Ctrl+κλικ σε σύνδεσμο ---------- */
  editor.view.dom.addEventListener('click', (e) => {
    const a = e.target.closest('a[href]');
    if (!a || (store.get('ctrlClick', true) && !(e.ctrlKey || e.metaKey))) return;
    e.preventDefault();
    const href = a.getAttribute('href');
    if (href.startsWith('#')) document.getElementById(href.slice(1))?.scrollIntoView({ block: 'center', behavior: 'smooth' });
    else P.openUrl(href);
  });
  /* ---------- Επιπλέον συντομεύσεις ---------- */
  document.addEventListener('keydown', (e) => {
    const mod = e.ctrlKey || e.metaKey;
    if (e.key === 'Escape' && document.body.classList.contains('read-mode')) return setView('print');
    if (!mod) return;
    const k = e.key.toLowerCase();
    if (e.altKey && ['1', '2', '3'].includes(e.key)) { e.preventDefault(); return applyStyle('h' + e.key); }
    if (e.shiftKey && k === 'n') { e.preventDefault(); e.stopPropagation(); return applyStyle('p'); }
    if (e.altKey && !e.shiftKey && k === 'v') { e.preventDefault(); e.stopPropagation(); return commands.pasteSpecial(); }
    if (e.shiftKey && !e.altKey && k === 'j') { e.preventDefault(); e.stopPropagation(); return commands.alignDistributed(); }
    if (e.shiftKey && k === 'v') { e.preventDefault(); e.stopPropagation(); return commands.pastePlain(); }
    if (!e.shiftKey && !e.altKey && k === 'd') { e.preventDefault(); return commands.fontDialog(); }
    if (k === ' ' && !e.shiftKey) { e.preventDefault(); return ch().unsetAllMarks().run(); }
    if (e.shiftKey && (k === '8' || e.key === '*')) { e.preventDefault(); return commands.showMarks(); }
  }, true);
  loadFonts();
}
