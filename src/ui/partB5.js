// Μέρος Β — Καρτέλες περιβάλλοντος, συμπεριφορές, AI, γλωσσικός έλεγχος, προσβασιμότητα: επιλογές στυλ πίνακα, διαίρεση κελιών
// με γραμμές/στήλες, περισσότερα στυλ εικόνας, ακριβές μέγεθος εικόνας, αλλαγή εικόνας από πρόχειρο/online, συλλογές εξίσωσης,
// τρόποι επιλογής (Ctrl+κλικ, αριστερό περιθώριο, F8), επιλογές σημαδιών μορφοποίησης, επανεγγραφή με εκδοχές, Θησαυρός,
// μορφοποιημένες αυτόματες διορθώσεις, παράθυρο Ορθογραφίας (F7), Υπαγόρευση με φωνητικές εντολές, ορόσημα για αναγνώστες οθόνης.
import { TableMap } from '@tiptap/pm/tables';
import { TextSelection } from '@tiptap/pm/state';
import { attachMouse, multiKey } from '../editor/multisel.js';
import { $, $$, ch, commands, escHtml, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast, wordAtCursor } from '../app/ui.js';
import { acCfg } from '../editor/autocorrect.js';
import * as P from '../core/platform.js';

/* =================== πίνακες =================== */
function tableAt() { const $p = editor.state.selection.$from; for (let d = $p.depth; d > 0; d--) if ($p.node(d).type.name === 'table') return { node: $p.node(d), pos: $p.before(d) }; return null; }
function styleOptions() {
  const btn = $('[data-cmd="toggleHeaderRow"]'); if (!btn) return;
  btn.closest('.row')?.insertAdjacentHTML('beforeend', `<div class="col tso">${[['total', 'Γραμμή συνόλων'], ['bandRows', 'Εναλλασσόμενες γραμμές'], ['first', 'Πρώτη στήλη'], ['last', 'Τελευταία στήλη'], ['bandCols', 'Εναλλασσόμενες στήλες']].map(([k, l]) => `<label class="tg small"><input type="checkbox" data-tso="${k}"> ${l}</label>`).join('')}</div>`);
  // μία φορά ανά καρέ, και μόνο όταν αλλάζει ο πίνακας ή οι επιλογές του
  let raf = 0; let last = null; const boxes = () => $$('[data-tso]');
  const sync = () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; const t = tableAt(); const o = t?.node.attrs.tso || {}; const sig = JSON.stringify(o); if (sig === last) return; last = sig; boxes().forEach((c) => { c.checked = !!o[c.dataset.tso]; }); }); };
  editor.on('selectionUpdate', sync);
  document.addEventListener('change', (e) => { const c = e.target.closest('[data-tso]'); if (!c) return; const t = tableAt(); if (!t) return; const o = { ...(t.node.attrs.tso || {}), [c.dataset.tso]: c.checked || undefined }; editor.view.dispatch(editor.state.tr.setNodeMarkup(t.pos, undefined, { ...t.node.attrs, tso: Object.keys(o).some((k) => o[k]) ? o : null })); });
}
async function splitCells() {
  closeMenus(); if (!editor.isActive('table')) return;
  if (editor.can().splitCell()) { const r0 = await dialog('Διαίρεση κελιών', '<p>Το κελί είναι συγχωνευμένο.</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Αποσυγχώνευση', value: 'merge' }, { label: 'Διαίρεση…', value: 'ok', primary: true }]); if (r0 === 'merge') return editor.chain().focus().splitCell().run(); if (r0 !== 'ok') return; }
  const r = await dialog('Διαίρεση κελιών', '<div class="grid2"><div><label>Αριθμός στηλών</label><input type="number" id="scC" min="1" max="20" value="2"></div><div><label>Αριθμός γραμμών</label><input type="number" id="scR" min="1" max="50" value="1"></div></div>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const nc = Math.max(1, +$('#scC').value); const nr = Math.max(1, +$('#scR').value);
  const t = tableAt(); if (!t) return; const map = TableMap.get(t.node); const $p = editor.state.selection.$from;
  let cellPos = null; for (let d = $p.depth; d > 0; d--) if (['tableCell', 'tableHeader'].includes($p.node(d).type.name)) { cellPos = $p.before(d) - t.pos - 1; break; }
  const rect = map.findCell(cellPos); const tr = editor.state.tr; const start = t.pos + 1; const S = editor.schema;
  // στήλες: αύξηση colspan των άλλων κελιών της ίδιας στήλης, αντικατάσταση του κελιού με nc κελιά
  if (nc > 1) {
    const seen = new Set();
    for (let row = 0; row < map.height; row++) { const idx = row * map.width + rect.left; const p = map.map[idx]; if (seen.has(p) || p === cellPos) continue; seen.add(p); const c = t.node.nodeAt(p); tr.setNodeMarkup(tr.mapping.map(start + p), undefined, { ...c.attrs, colspan: (c.attrs.colspan || 1) + nc - 1, colwidth: null }); }
    const cell = t.node.nodeAt(cellPos); const cells = [cell.type.create({ ...cell.attrs, colspan: 1, colwidth: null }, cell.content)]; for (let i = 1; i < nc; i++) cells.push(cell.type.createAndFill({ ...cell.attrs, colspan: 1, colwidth: null }));
    const at = tr.mapping.map(start + cellPos); tr.replaceWith(at, at + cell.nodeSize, cells);
  }
  // γραμμές: νέες γραμμές κάτω από τη γραμμή του κελιού, με rowspan στα υπόλοιπα κελιά
  if (nr > 1) {
    const ms = tr.steps.length; const M = (x) => tr.mapping.slice(ms).map(x); const tbl = tr.doc.nodeAt(t.pos); const m2 = TableMap.get(tbl); const rowIdx = rect.top; let rowPos = start; for (let i = 0; i <= rowIdx; i++) { if (i === rowIdx) break; rowPos += tbl.child(i).nodeSize; }
    const row = tbl.child(rowIdx); const newCells = []; let colCursor = 0;
    row.forEach((c, off) => { const span = c.attrs.colspan || 1; const inTarget = colCursor >= rect.left && colCursor < rect.left + nc; if (inTarget) { for (let s = 0; s < span; s++) newCells.push(c.type.createAndFill({ ...c.attrs, colspan: 1, rowspan: 1 })); } else tr.setNodeMarkup(M(rowPos + 1 + off), undefined, { ...c.attrs, rowspan: (c.attrs.rowspan || 1) + nr - 1 }); colCursor += span; });
    const after = M(rowPos + row.nodeSize); const rows = []; for (let i = 1; i < nr; i++) rows.push(S.nodes.tableRow.create(null, newCells.map((c) => c.type.createAndFill(c.attrs))));
    tr.insert(after, rows); void m2;
  }
  editor.view.dispatch(tr);
}

/* =================== εικόνες =================== */
const FRAMES2 = { soft: { softEdges: 8 }, reflect: { reflection: true, shadow: { blur: 4, dx: 0, dy: 2 } }, bevel: { bevel: true, border: { width: 2, color: '#d0d0d0' } }, glowBlue: { glow: { size: 10, color: '#5b9bd5' } }, oval: { cropShape: 'ellipse', shadow: { blur: 8, dx: 4, dy: 4 } }, rounded: { cropShape: 'rounded', border: { width: 3, color: '#ffffff' }, shadow: { blur: 10, dx: 0, dy: 4 } }, thickBlack: { border: { width: 8, color: '#000000' } }, simpleWhite: { border: { width: 10, color: '#ffffff' }, shadow: { blur: 6, dx: 2, dy: 2 } }, hexagon: { cropShape: 'hexagon' }, polaroid: { border: { width: 14, color: '#ffffff' }, shadow: { blur: 12, dx: 0, dy: 6 } }, metal: { border: { width: 6, color: '#a6a6a6' }, bevel: true }, drop: { shadow: { blur: 16, dx: 10, dy: 10 } } };
const FRAME_NAMES = { soft: 'Απαλές άκρες', reflect: 'Αντανάκλαση', bevel: 'Λοξότμηση', glowBlue: 'Λάμψη', oval: 'Οβάλ με σκιά', rounded: 'Στρογγυλεμένο λευκό', thickBlack: 'Παχύ μαύρο', simpleWhite: 'Απλό λευκό', hexagon: 'Εξάγωνο', polaroid: 'Πολαρόιντ', metal: 'Μεταλλικό', drop: 'Σκιά εκτεταμένη' };
function pictureExtras() {
  const grp = $('[data-frame-set=""]')?.parentElement; if (grp) grp.insertAdjacentHTML('beforeend', `<div class="dropdown"><button class="btn big" data-cmd="moreFramesMenu"><div class="pf pf-more">⋯</div><span>Περισσότερα</span></button><div class="menu fx-menu-grid" id="moreFramesMenu">${Object.keys(FRAMES2).map((k) => `<button class="fx-cell" data-frame2="${k}"><span class="pf2 pf2-${k}"></span><small>${FRAME_NAMES[k]}</small></button>`).join('')}</div></div>`);
  document.addEventListener('click', async (e) => { const b = e.target.closest('[data-frame2]'); if (!b) return; closeMenus(); const { applyFx } = await import('./picture10.js'); applyFx({ border: null, shadow: null, glow: null, softEdges: null, reflection: null, bevel: null, cropShape: null, ...FRAMES2[b.dataset.frame2] }); });
  commands.moreFramesMenu = () => import('../app/ui.js').then((u) => u.toggleMenu('#moreFramesMenu'));
  $('[data-img-size="25"]')?.parentElement?.insertAdjacentHTML('beforeend', '<button class="btn lbl" data-cmd="imageSizeDialog">Μέγεθος…</button>');
  commands.imageSizeDialog = async () => {
    closeMenus(); const n = editor.state.selection.node; if (n?.type.name !== 'image') return toast('Επίλεξε μια εικόνα.');
    const img = editor.view.nodeDOM(editor.state.selection.from)?.querySelector?.('img') || editor.view.nodeDOM(editor.state.selection.from);
    const w0 = +n.attrs.width || img?.naturalWidth || 300; const h0 = +n.attrs.height || (img?.naturalHeight ? (w0 * img.naturalHeight) / img.naturalWidth : w0 * 0.75); const cm = (px) => ((px / 96) * 2.54).toFixed(2);
    const r = await dialog('Μέγεθος εικόνας', `<div class="grid2"><div><label>Ύψος (cm)</label><input type="number" id="isH" step="0.01" value="${cm(h0)}"></div><div><label>Πλάτος (cm)</label><input type="number" id="isW" step="0.01" value="${cm(w0)}"></div><div><label>Κλίμακα ύψους (%)</label><input type="number" id="isSH" value="100"></div><div><label>Κλίμακα πλάτους (%)</label><input type="number" id="isSW" value="100"></div></div><label class="tg"><input type="checkbox" id="isLock" checked> Κλείδωμα αναλογίας διαστάσεων</label>`, [{ label: 'Επαναφορά', value: 'reset' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
      const g = (id) => d.querySelector('#' + id); const ratio = h0 / w0;
      g('isW').addEventListener('input', () => { if (g('isLock').checked) g('isH').value = (+g('isW').value * ratio).toFixed(2); g('isSW').value = Math.round((+g('isW').value / +cm(w0)) * 100); });
      g('isH').addEventListener('input', () => { if (g('isLock').checked) g('isW').value = (+g('isH').value / ratio).toFixed(2); g('isSH').value = Math.round((+g('isH').value / +cm(h0)) * 100); });
      g('isSW').addEventListener('input', () => { g('isW').value = ((+cm(w0) * +g('isSW').value) / 100).toFixed(2); g('isW').dispatchEvent(new Event('input')); });
      g('isSH').addEventListener('input', () => { g('isH').value = ((+cm(h0) * +g('isSH').value) / 100).toFixed(2); g('isH').dispatchEvent(new Event('input')); });
    });
    const px = (c) => Math.round((c / 2.54) * 96);
    if (r === 'reset') return ch().updateAttributes('image', { width: null, height: null }).run();
    if (r === 'ok') ch().updateAttributes('image', { width: px(+$('#isW').value), height: $('#isLock').checked ? null : px(+$('#isH').value) }).run();
  };
  // αλλαγή εικόνας
  const repl = { pos: null };
  commands.imgReplace = async () => {
    closeMenus(); const sel = editor.state.selection; if (sel.node?.type.name !== 'image') return toast('Επίλεξε μια εικόνα.');
    const r = await dialog('Αλλαγή εικόνας', '<div class="ms-row"><button type="button" class="pill" data-ir="file">Από αρχείο…</button><button type="button" class="pill" data-ir="clip">Από το πρόχειρο</button><button type="button" class="pill" data-ir="stock">Εικόνες stock…</button><button type="button" class="pill" data-ir="online">Εικόνες online…</button><button type="button" class="pill" data-ir="icon">Από εικονίδια…</button></div>', [{ label: 'Άκυρο', value: 'cancel' }], (d) => d.querySelectorAll('[data-ir]').forEach((b) => b.addEventListener('click', () => d.close(b.dataset.ir))));
    const set = (src) => { const n = editor.state.doc.nodeAt(sel.from); if (n?.type.name === 'image') editor.view.dispatch(editor.state.tr.setNodeMarkup(sel.from, undefined, { ...n.attrs, src, origSrc: null, fx: null, shape: null, chart: null, icon: null })); };
    if (r === 'file') { const s = await P.pickImage(); if (s) set(s); }
    if (r === 'clip') { try { const items = await navigator.clipboard.read(); for (const it of items) { const t = it.types.find((x) => x.startsWith('image/')); if (t) { const b = await it.getType(t); const s = await new Promise((res) => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(b); }); return set(s); } } toast('Το πρόχειρο δεν περιέχει εικόνα.'); } catch { toast('Δεν ήταν δυνατή η ανάγνωση του προχείρου.'); } }
    if (['stock', 'online', 'icon'].includes(r)) { repl.pos = sel.from; repl.count = editor.state.doc.childCount; toast('Διάλεξε την εικόνα· θα αντικαταστήσει την επιλεγμένη.'); ({ stock: commands.stockImages || commands.stockIcons, online: commands.onlinePictures, icon: commands.stockIcons || commands.iconsMenu }[r])?.(); }
  };
  editor.on('transaction', ({ transaction: tr }) => {
    if (repl.pos == null || !tr.docChanged) return; let newImg = null;
    tr.steps.forEach((s, i) => { const j = s.toJSON(); if (j.stepType === 'replace' && j.slice && /"type":"image"/.test(JSON.stringify(j.slice))) newImg = tr.mapping.slice(i).map(j.from); });
    if (newImg == null) return; const keep = repl.pos; repl.pos = null;
    setTimeout(() => { let found = null; editor.state.doc.nodesBetween(Math.max(0, newImg - 2), Math.min(editor.state.doc.content.size, newImg + 3), (n, p) => { if (n.type.name === 'image' && p !== keep) found = { n, p }; }); if (!found) return; const tgt = editor.state.doc.nodeAt(keep < found.p ? keep : keep + 0); const tr2 = editor.state.tr; tr2.delete(found.p, found.p + found.n.nodeSize); const tPos = tr2.mapping.map(keep); const t2 = tr2.doc.nodeAt(tPos); if (t2?.type.name === 'image') tr2.setNodeMarkup(tPos, undefined, { ...t2.attrs, src: found.n.attrs.src, origSrc: null, fx: null }); editor.view.dispatch(tr2); void tgt; }, 0);
  });
}

/* =================== συλλογές εξίσωσης =================== */
const EQ_GAL = {
  'Δομές': [['\\frac{a}{b}', 'Κλάσμα'], ['{}^{n}_{k}x', 'Δείκτες'], ['x^{n}', 'Εκθέτης'], ['x_{i}', 'Δείκτης'], ['\\sqrt{x}', 'Ρίζα'], ['\\sqrt[n]{x}', 'n-οστή ρίζα'], ['\\int_{a}^{b} f(x)\\,dx', 'Ολοκλήρωμα'], ['\\iint', 'Διπλό ∫'], ['\\oint', 'Επικαμπύλιο'], ['\\sum_{i=1}^{n}', 'Άθροισμα'], ['\\prod_{i=1}^{n}', 'Γινόμενο'], ['\\left( x \\right)', 'Παρενθέσεις'], ['\\left[ x \\right]', 'Αγκύλες'], ['\\left\\{ x \\right\\}', 'Άγκιστρα'], ['\\left| x \\right|', 'Απόλυτο'], ['\\sin\\theta', 'Συνάρτηση'], ['\\log_{b} x', 'Λογάριθμος'], ['\\lim_{x \\to 0}', 'Όριο'], ['\\hat{a}', 'Τόνος'], ['\\vec{v}', 'Διάνυσμα'], ['\\overline{AB}', 'Γραμμή'], ['\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}', 'Πίνακας 2×2'], ['\\begin{bmatrix} 1 & 0 & 0 \\\\ 0 & 1 & 0 \\\\ 0 & 0 & 1 \\end{bmatrix}', 'Μοναδιαίος 3×3'], ['\\begin{cases} x & x\\geq 0 \\\\ -x & x<0 \\end{cases}', 'Περιπτώσεις'], ['\\binom{n}{k}', 'Διωνυμικός']],
  'Ελληνικά': 'α β γ δ ε ζ η θ ι κ λ μ ν ξ π ρ σ τ υ φ χ ψ ω Γ Δ Θ Λ Ξ Π Σ Φ Ψ Ω'.split(' ').map((c) => [{ α: '\\alpha', β: '\\beta', γ: '\\gamma', δ: '\\delta', ε: '\\epsilon', ζ: '\\zeta', η: '\\eta', θ: '\\theta', ι: '\\iota', κ: '\\kappa', λ: '\\lambda', μ: '\\mu', ν: '\\nu', ξ: '\\xi', π: '\\pi', ρ: '\\rho', σ: '\\sigma', τ: '\\tau', υ: '\\upsilon', φ: '\\phi', χ: '\\chi', ψ: '\\psi', ω: '\\omega', Γ: '\\Gamma', Δ: '\\Delta', Θ: '\\Theta', Λ: '\\Lambda', Ξ: '\\Xi', Π: '\\Pi', Σ: '\\Sigma', Φ: '\\Phi', Ψ: '\\Psi', Ω: '\\Omega' }[c], c]),
  'Τελεστές': [['\\pm', '±'], ['\\mp', '∓'], ['\\times', '×'], ['\\div', '÷'], ['\\cdot', '·'], ['\\leq', '≤'], ['\\geq', '≥'], ['\\neq', '≠'], ['\\approx', '≈'], ['\\equiv', '≡'], ['\\propto', '∝'], ['\\infty', '∞'], ['\\partial', '∂'], ['\\nabla', '∇'], ['\\in', '∈'], ['\\notin', '∉'], ['\\subset', '⊂'], ['\\cup', '∪'], ['\\cap', '∩'], ['\\forall', '∀'], ['\\exists', '∃'], ['\\emptyset', '∅'], ['\\angle', '∠'], ['\\perp', '⊥'], ['^{\\circ}', '°']],
  'Βέλη': [['\\rightarrow', '→'], ['\\leftarrow', '←'], ['\\leftrightarrow', '↔'], ['\\Rightarrow', '⇒'], ['\\Leftarrow', '⇐'], ['\\Leftrightarrow', '⇔'], ['\\uparrow', '↑'], ['\\downarrow', '↓'], ['\\mapsto', '↦'], ['\\longrightarrow', '⟶'], ['\\xrightarrow{x}', '→ με κείμενο']],
};
function equationGalleries() {
  new MutationObserver(() => {
    const d = $('#dlg'); if (!d?.open || !/εξίσωση/i.test($('#dlgTitle')?.textContent || '') || d.querySelector('.eq-gal')) return;
    const ta = d.querySelector('#eqTex'); if (!ta) return;
    ta.insertAdjacentHTML('beforebegin', `<div class="eq-gal"><div class="tabs-row">${Object.keys(EQ_GAL).map((k, i) => `<button type="button" class="${i ? '' : 'on'}" data-eqg="${k}">${k}</button>`).join('')}</div>${Object.entries(EQ_GAL).map(([k, list], i) => `<div class="eq-gal-p" data-eqgp="${k}" ${i ? 'hidden' : ''}>${list.map(([tex, l]) => `<button type="button" class="pill sm" data-tex2="${escHtml(tex)}" title="${escHtml(tex)}">${escHtml(l)}</button>`).join('')}</div>`).join('')}</div>`);
    d.querySelectorAll('[data-eqg]').forEach((b) => b.addEventListener('click', () => { d.querySelectorAll('[data-eqg]').forEach((x) => x.classList.toggle('on', x === b)); d.querySelectorAll('[data-eqgp]').forEach((p) => { p.hidden = p.dataset.eqgp !== b.dataset.eqg; }); }));
    d.querySelectorAll('[data-tex2]').forEach((b) => b.addEventListener('click', () => { const s = ta.selectionStart; ta.value = ta.value.slice(0, s) + b.dataset.tex2 + ta.value.slice(ta.selectionEnd); ta.focus(); ta.dispatchEvent(new Event('input')); }));
  }).observe($('#dlg'), { attributes: true, attributeFilter: ['open'], childList: true, subtree: true });
}

/* =================== τρόποι επιλογής =================== */
let extend = 0;
function selectSentenceAt(e) {
  const p = editor.view.posAtCoords({ left: e.clientX, top: e.clientY })?.pos; if (p == null) return; const $p = editor.state.doc.resolve(p); if (!$p.parent.isTextblock) return;
  const t = $p.parent.textContent; const o = $p.parentOffset;
  let a = t.slice(0, o).search(/[^.!;?…]*$/); while (t[a] === ' ') a++; const m = t.slice(o).match(/^[^.!;?…]*[.!;?…]?\s*/); const b = o + (m ? m[0].length : 0);
  editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, $p.start() + a, $p.start() + b)).setMeta(multiKey, { ranges: [] }));
}
function selectionModes() {
  // Ctrl+κλικ: πρόταση · Ctrl+σύρσιμο: πρόσθετη περιοχή · Alt+σύρσιμο: επιλογή στήλης
  attachMouse(editor.view, { onCtrlClick: (e) => selectSentenceAt(e) });
  editor.view.dom.addEventListener('mousedown', (e) => {
    if (e.button !== 0) return;
    // κλικ στο αριστερό περιθώριο: επιλογή γραμμής / παραγράφου (διπλό) / εγγράφου (τριπλό)
    const rr = editor.view.dom.getBoundingClientRect(); const ml = (window.__doc?.state?.page && (+getComputedStyle(editor.view.dom).paddingLeft.replace('px', '') || 96)) || 96;
    if (e.clientX > rr.left + 6 && e.clientX < rr.left + ml - 10 && !e.target.closest('img, table, .hd-tri, [data-resize-container]')) {
      const p = editor.view.posAtCoords({ left: rr.left + ml + 4, top: e.clientY })?.pos; if (p == null) return; e.preventDefault();
      if (e.detail >= 3) { editor.commands.selectAll(); return; }
      const $p = editor.state.doc.resolve(p); if (!$p.parent.isTextblock) return;
      if (e.detail === 2) { editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, $p.start(), $p.end()))); return; }
      const c = editor.view.coordsAtPos(p); let a = p; let b = p;
      while (a > $p.start() && Math.abs(editor.view.coordsAtPos(a - 1).top - c.top) < 3) a--;
      while (b < $p.end() && Math.abs(editor.view.coordsAtPos(b + 1).top - c.top) < 3) b++;
      editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, e.shiftKey ? editor.state.selection.anchor : a, b)));
    }
  }, true);
  // F8: επέκταση επιλογής (λέξη → πρόταση → παράγραφος → έγγραφο), Shift+F8 σμίκρυνση, Esc τέλος
  const levels = (pos) => { const $p = editor.state.doc.resolve(pos); const t = $p.parent.textContent; const o = $p.parentOffset; const s = $p.start();
    const wa = t.slice(0, o).match(/[\p{L}\p{N}]*$/u)[0].length; const wb = t.slice(o).match(/^[\p{L}\p{N}]*\s*/u)[0].length; let sa = t.slice(0, o).search(/[^.!;?…]*$/); while (t[sa] === ' ') sa++; const sm = t.slice(o).match(/^[^.!;?…]*[.!;?…]?\s*/);
    return [[pos, pos], [s + o - wa, s + o + wb], [s + sa, s + o + (sm ? sm[0].length : 0)], [s, $p.end()], [0, editor.state.doc.content.size]]; };
  let anchor = null;
  document.addEventListener('keydown', (e) => {
    if (!editor.isFocused && !extend) return;
    if (e.key === 'F8' && !e.ctrlKey && !e.altKey) {
      e.preventDefault(); if (!extend) anchor = editor.state.selection.head;
      const L = levels(anchor); extend = Math.max(0, Math.min(4, extend + (e.shiftKey ? -1 : 1)));
      const [a, b] = L[extend]; editor.view.dispatch(editor.state.tr.setSelection(extend === 4 ? editor.state.selection.constructor.atStart ? TextSelection.create(editor.state.doc, 1, editor.state.doc.content.size - 1) : TextSelection.create(editor.state.doc, a, b) : TextSelection.create(editor.state.doc, Math.max(1, a), Math.max(1, b))));
      $('#stExt') || $('#stPages')?.insertAdjacentHTML('afterend', '<span class="st-item" id="stExt">Επέκταση επιλογής</span>'); $('#stExt').hidden = false; return;
    }
    if (extend && e.key === 'Escape') { extend = 0; $('#stExt') && ($('#stExt').hidden = true); return; }
    if (extend && /^Arrow/.test(e.key) && !e.shiftKey) { e.preventDefault(); const sel = editor.state.selection; const dir = e.key === 'ArrowRight' || e.key === 'ArrowDown' ? 1 : -1; const head = Math.max(1, Math.min(editor.state.doc.content.size - 1, sel.head + dir)); editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, sel.anchor, head))); }
  }, true);
}

/* =================== σημάδια μορφοποίησης =================== */
const MARKS = { tabs: 'Χαρακτήρες στηλοθέτη', spaces: 'Κενά', paras: 'Σημάδια παραγράφου', hidden: 'Κρυφό κείμενο', hyphens: 'Προαιρετικά ενωτικά', anchors: 'Άγκυρες αντικειμένων' };
function marksOptions() {
  const disp = $('[data-opt-page="display"]'); if (!disp) return;
  const first = disp.querySelector('#optMarks')?.closest('.setting');
  first?.insertAdjacentHTML('beforebegin', Object.entries(MARKS).map(([k, l]) => `<div class="setting"><div><b>${l}</b></div><label class="switch"><input type="checkbox" data-mko="${k}" ${store.get('marks.' + k, false) ? 'checked' : ''}><span></span></label></div>`).join(''));
  const apply = () => { for (const k of Object.keys(MARKS)) document.body.classList.toggle('mk-' + k, !!store.get('marks.' + k, false)); };
  $$('[data-mko]').forEach((c) => c.addEventListener('change', () => { store.set('marks.' + c.dataset.mko, c.checked); apply(); }));
  apply();
}

/* =================== AI: επανεγγραφή με εκδοχές =================== */
async function rewriteVersions() {
  const { from, to, empty } = editor.state.selection; if (empty) return toast('Επίλεξε το κείμενο που θέλεις να ξαναγραφτεί.');
  const text = editor.state.doc.textBetween(from, to, '\n'); const tone = await dialog('Επανεγγραφή με το Claude', '<label>Ύφος</label><select id="rwTone"><option value="">Όπως είναι</option><option value="πιο επίσημο">Πιο επίσημο</option><option value="πιο φιλικό">Πιο φιλικό</option><option value="πιο σύντομο">Πιο σύντομο</option><option value="πιο αναλυτικό">Πιο αναλυτικό</option><option value="πιο πειστικό">Πιο πειστικό</option></select>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Επανεγγραφή', value: 'ok', primary: true }]);
  if (tone !== 'ok') return; const tn = $('#rwTone').value; toast('Το Claude γράφει εκδοχές…');
  try {
    const { callClaude } = await import('./claude.js');
    const out = await callClaude('Ξαναγράφεις κείμενο στην ίδια γλώσσα. Επέστρεψε ΜΟΝΟ JSON: {"versions":["…","…","…"]} με 3 διαφορετικές εκδοχές.', [{ role: 'user', content: `${tn ? 'Ύφος: ' + tn + '\n' : ''}Κείμενο:\n${text}` }], 3000);
    const v = JSON.parse(out.slice(out.indexOf('{'), out.lastIndexOf('}') + 1)).versions || [];
    let i = 0;
    const r = await dialog('Επανεγγραφή', `<div class="rw-box"><div class="rw-nav"><button type="button" class="pill sm" id="rwPrev">‹</button><span id="rwN"></span><button type="button" class="pill sm" id="rwNext">›</button></div><div class="rw-text" id="rwT"></div></div>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή από κάτω', value: 'below' }, { label: 'Αντικατάσταση', value: 'ok', primary: true }], (d) => {
      const draw = () => { d.querySelector('#rwT').textContent = v[i] || ''; d.querySelector('#rwN').textContent = `${i + 1} από ${v.length}`; d._v = v[i]; };
      d.querySelector('#rwPrev').onclick = () => { i = (i + v.length - 1) % v.length; draw(); }; d.querySelector('#rwNext').onclick = () => { i = (i + 1) % v.length; draw(); }; draw();
    });
    const chosen = $('#dlg')._v; if (!chosen) return;
    const html = chosen.split(/\n+/).map((l) => `<p>${escHtml(l)}</p>`).join('');
    if (r === 'ok') editor.chain().focus().insertContentAt({ from, to }, chosen.includes('\n') ? html : chosen).run();
    if (r === 'below') { const end = editor.state.doc.resolve(to).after(1); editor.chain().focus().insertContentAt(end, html).run(); }
  } catch (e) { toast(escHtml(e.message || String(e)), null, true); }
}

/* =================== Θησαυρός =================== */
async function thesaurusPane(word) {
  closeMenus(); let p = $('#thPane');
  if (!p) { p = document.createElement('aside'); p.id = 'thPane'; p.className = 'side th-pane'; p.hidden = true; $('.workspace').appendChild(p); p.innerHTML = '<div class="side-h">Θησαυρός <button class="btn sm" data-th="close">×</button></div><div class="th-body"><div class="ms-row"><input type="search" id="thQ" style="flex:1"><button class="pill sm" data-th="go">🔍</button></div><div id="thRes"></div></div>'; p.addEventListener('click', onTh); $('#thQ').addEventListener('keydown', (e) => { if (e.key === 'Enter') lookup($('#thQ').value); }); }
  p.hidden = false;
  if (!word) { const { from, to, empty } = editor.state.selection; if (!empty) word = editor.state.doc.textBetween(from, to, ' '); else { const w = wordAtCursor(); word = w ? editor.state.doc.textBetween(w.from, w.to) : ''; } }
  $('#thQ').value = word || ''; if (word) lookup(word);
}
const thCache = new Map();
async function lookup(w) {
  w = w.trim(); if (!w) return; const box = $('#thRes'); box.innerHTML = '<p class="muted small">Αναζήτηση…</p>';
  try {
    let data = thCache.get(w);
    if (!data) { const { callClaude } = await import('./claude.js'); const out = await callClaude('Είσαι θησαυρός λέξεων. Για τη λέξη δώσε έννοιες με συνώνυμα και αντώνυμα στην ίδια γλώσσα, στην ίδια γραμματική μορφή. Επέστρεψε ΜΟΝΟ JSON: {"senses":[{"sense":"…","pos":"ουσ./ρήμα/επίθ.","synonyms":["…"],"antonyms":["…"]}]}', [{ role: 'user', content: w }], 1500); data = JSON.parse(out.slice(out.indexOf('{'), out.lastIndexOf('}') + 1)); thCache.set(w, data); }
    box.innerHTML = (data.senses || []).map((s) => `<details open><summary><b>${escHtml(s.sense)}</b> <span class="muted small">${escHtml(s.pos || '')}</span></summary>${(s.synonyms || []).map((x) => `<div class="th-w" data-w="${escHtml(x)}">${escHtml(x)}</div>`).join('')}${s.antonyms?.length ? `<div class="muted small" style="margin-top:4px">Αντώνυμα</div>${s.antonyms.map((x) => `<div class="th-w ant" data-w="${escHtml(x)}">${escHtml(x)}</div>`).join('')}` : ''}</details>`).join('') || '<p class="muted small">Δεν βρέθηκαν αποτελέσματα.</p>';
  } catch (e) { box.innerHTML = `<p class="err small">${escHtml(e.message || String(e))}</p>`; }
}
function onTh(e) {
  const b = e.target.closest('[data-th]'); if (b?.dataset.th === 'close') { $('#thPane').hidden = true; return; } if (b?.dataset.th === 'go') return lookup($('#thQ').value);
  const w = e.target.closest('.th-w'); if (!w) return;
  if (e.detail === 2) return lookup(w.dataset.w);
  const m = document.createElement('div'); m.className = 'cc-menu'; m.innerHTML = `<button data-a="ins">Εισαγωγή</button><button data-a="copy">Αντιγραφή</button><button data-a="look">Αναζήτηση</button>`; const r = w.getBoundingClientRect(); Object.assign(m.style, { left: r.left + 'px', top: r.bottom + 'px', display: 'flex' }); document.body.appendChild(m);
  m.onmousedown = (ev) => { const a = ev.target.closest('[data-a]')?.dataset.a; m.remove(); if (a === 'ins') { const { empty } = editor.state.selection; if (empty) { const ww = wordAtCursor(); if (ww) return editor.chain().focus().insertContentAt(ww, w.dataset.w).run(); } editor.chain().focus().insertContent(w.dataset.w).run(); } if (a === 'copy') navigator.clipboard?.writeText(w.dataset.w); if (a === 'look') lookup(w.dataset.w); };
  setTimeout(() => document.addEventListener('mousedown', function c2(ev) { if (!m.contains(ev.target)) { m.remove(); document.removeEventListener('mousedown', c2); } }), 0);
}

/* =================== μορφοποιημένες αυτόματες διορθώσεις =================== */
function richAutoCorrect() {
  acCfg.rich = store.get('acRich', {});
  editor.view.dom.addEventListener('keydown', (e) => {
    if (!/^[ .,;!?:)]$/.test(e.key) && e.key !== 'Enter') return; const keys = Object.keys(acCfg.rich); if (!keys.length) return;
    const $p = editor.state.selection.$from; if (!$p.parent.isTextblock) return; const before = $p.parent.textBetween(0, $p.parentOffset, undefined, '￼'); const m = before.match(/(\S+)$/); if (!m || !acCfg.rich[m[1]]) return;
    e.preventDefault(); const from = editor.state.selection.from - m[1].length;
    editor.chain().focus().insertContentAt({ from, to: editor.state.selection.from }, acCfg.rich[m[1]]).run();
    if (e.key === 'Enter') editor.commands.splitBlock(); else editor.view.dispatch(editor.state.tr.setStoredMarks([]).insertText(e.key));
  }, true);
  commands.addRichAutoCorrect = async () => {
    const { from, to, empty } = editor.state.selection; if (empty) return toast('Επίλεξε πρώτα το μορφοποιημένο κείμενο.');
    const div = document.createElement('div'); div.appendChild(editor.view.serializeForClipboard(editor.state.selection.content()).dom); let root = div.firstElementChild; while (root && root.tagName === 'DIV' && root.children.length === 1 && !root.attributes.length) root = root.firstElementChild; if (root?.tagName === 'DIV') root = root.firstElementChild?.tagName === 'P' && root.children.length === 1 ? root.firstElementChild : root; let html = root?.tagName === 'P' ? root.innerHTML : (root?.parentElement || div).innerHTML;
    const r = await dialog('Αυτόματη διόρθωση με μορφοποίηση', `<label>Αντικατάσταση της λέξης</label><input type="text" id="arK"><label>Με (μορφοποιημένο κείμενο)</label><div class="preview" style="display:block;text-align:left">${html}</div>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Προσθήκη', value: 'ok', primary: true }]);
    const k = $('#arK')?.value.trim(); if (r !== 'ok' || !k) return; acCfg.rich[k] = html; store.set('acRich', acCfg.rich); toast(`Το «${escHtml(k)}» θα αντικαθίσταται με το μορφοποιημένο κείμενο.`); void from; void to;
  };
}

/* =================== παράθυρο Ορθογραφίας (F7) =================== */
async function spellingPane() {
  closeMenus(); let p = $('#spPane');
  if (!p) { p = document.createElement('aside'); p.id = 'spPane'; p.className = 'side sp-pane'; $('.workspace').appendChild(p); }
  p.hidden = false; p.innerHTML = '<div class="side-h">Επιμελητής — Ορθογραφία <button class="btn sm" data-spp="close">×</button></div><div class="sp-body"><p class="muted small">Έλεγχος…</p></div>';
  const ignoreAll = new Set(store.get('ignoreAll', [])); const ignored = new Set(); const dict = new Set(store.get('customDict', []).map((x) => x.toLowerCase()));
  const words = []; editor.state.doc.descendants((n, pos) => { if (n.isText && !n.marks.some((m) => m.type.name === 'textStyle' && m.attrs.noProof)) for (const m of n.text.matchAll(/[\p{L}][\p{L}'’-]*/gu)) words.push({ w: m[0], from: pos + m.index, to: pos + m.index + m[0].length }); return true; });
  const cache = new Map(); const desktop = P.isDesktop; let inv = null; if (desktop) inv = (await import('@tauri-apps/api/core')).invoke;
  const check = async (w) => { if (w.length < 2 || /\d/.test(w) || (store.get('spellIgnoreCaps', true) && w === w.toUpperCase())) return null; if (cache.has(w)) return cache.get(w); let res = null; if (inv) { try { const [ok, list] = await inv('spell_check', { word: w, lang: /[Ͱ-Ͽἀ-῿]/.test(w) ? 'el-GR' : 'en-US' }); res = ok ? null : list; } catch { res = null; } } cache.set(w, res); return res; };
  const issues = []; let prev = null;
  for (const it of words) { if (prev && prev.w.toLowerCase() === it.w.toLowerCase() && editor.state.doc.textBetween(prev.to, it.from) .trim() === '') issues.push({ ...it, kind: 'dup', sugg: ['(διαγραφή επανάληψης)'] }); prev = it; }
  if (desktop) for (const it of words) { const lw = it.w.toLowerCase(); if (ignoreAll.has(lw) || dict.has(lw)) continue; const s = await check(it.w); if (s) issues.push({ ...it, kind: 'spell', sugg: s.slice(0, 6) }); }
  issues.sort((a, b) => a.from - b.from);
  let i = 0;
  const show = () => {
    while (i < issues.length && (ignored.has(issues[i].from) || ignoreAll.has(issues[i].w.toLowerCase()) && issues[i].kind === 'spell')) i++;
    const body = p.querySelector('.sp-body'); const it = issues[i];
    if (!it) { body.innerHTML = `<p>✓ Ο έλεγχος ολοκληρώθηκε.</p>${!desktop ? '<p class="muted small">Ο πλήρης ορθογραφικός έλεγχος χρησιμοποιεί τα λεξικά των Windows (εφαρμογή υπολογιστή). Εδώ ελέγχθηκαν μόνο επαναλήψεις λέξεων.</p>' : ''}`; return; }
    editor.chain().setTextSelection({ from: it.from, to: it.to }).scrollIntoView().run();
    const ctx = editor.state.doc.textBetween(Math.max(0, it.from - 40), Math.min(editor.state.doc.content.size, it.to + 40), ' ');
    body.innerHTML = `<div class="sp-kind">${it.kind === 'dup' ? 'Επανάληψη λέξης' : 'Ορθογραφία'}</div><div class="sp-ctx">${escHtml(ctx).replace(escHtml(it.w), `<mark>${escHtml(it.w)}</mark>`)}</div>
      <div class="sp-sugg">${it.sugg.length ? it.sugg.map((s, k) => `<button class="pill sm ${k ? '' : 'primary'}" data-sg="${escHtml(s)}">${escHtml(s)}</button>`).join('') : '<span class="muted small">(καμία πρόταση)</span>'}</div>
      <div class="ms-row"><button class="pill sm" data-spp="ignore">Παράβλεψη μία φορά</button>${it.kind === 'spell' ? '<button class="pill sm" data-spp="ignoreAll">Παράβλεψη όλων</button><button class="pill sm" data-spp="add">Προσθήκη στο λεξικό</button>' : ''}${it.sugg.length && it.kind === 'spell' ? '<button class="pill sm" data-spp="changeAll">Αλλαγή όλων</button>' : ''}</div><div class="muted small">${i + 1} από ${issues.length}</div>`;
  };
  p.onclick = async (e) => {
    const b = e.target.closest('[data-spp],[data-sg]'); if (!b) return; const it = issues[i];
    if (b.dataset.spp === 'close') { p.hidden = true; return; }
    if (b.dataset.sg) { const delta = it.kind === 'dup' ? 0 : b.dataset.sg.length - it.w.length; if (it.kind === 'dup') { const from = editor.state.doc.textBetween(0, it.from).length; void from; editor.chain().focus().deleteRange({ from: it.from - 1 > 0 && editor.state.doc.textBetween(it.from - 1, it.from) === ' ' ? it.from - 1 : it.from, to: it.to }).run(); } else editor.chain().focus().insertContentAt({ from: it.from, to: it.to }, b.dataset.sg).run(); const d2 = it.kind === 'dup' ? -(it.to - it.from + 1) : delta; issues.slice(i + 1).forEach((x) => { x.from += d2; x.to += d2; }); i++; }
    if (b.dataset.spp === 'ignore') { ignored.add(it.from); i++; }
    if (b.dataset.spp === 'ignoreAll') { ignoreAll.add(it.w.toLowerCase()); store.set('ignoreAll', [...ignoreAll]); i++; }
    if (b.dataset.spp === 'add') { store.set('customDict', [...new Set([...store.get('customDict', []), it.w])]); dict.add(it.w.toLowerCase()); try { await inv?.('spell_add', { word: it.w, lang: /[Ͱ-Ͽ]/.test(it.w) ? 'el-GR' : 'en-US' }); } catch { /* */ } ignoreAll.add(it.w.toLowerCase()); i++; }
    if (b.dataset.spp === 'changeAll') { const to = it.sugg[0]; const same = issues.filter((x, k) => k >= i && x.w === it.w).reverse(); const tr = editor.state.tr; for (const x of same) tr.insertText(to, x.from, x.to); editor.view.dispatch(tr); const d2 = to.length - it.w.length; let shift = 0; issues.forEach((x, k) => { if (k < i) return; x.from += shift; x.to += shift; if (x.w === it.w) { shift += d2; x.to += d2; ignored.add(x.from); } }); i++; }
    show();
  };
  show();
}

/* =================== υπαγόρευση =================== */
const VOICE_CMDS = [[/^(νέα γραμμή|new line)$/i, () => editor.commands.setHardBreak()], [/^(νέα παράγραφος|new paragraph)$/i, () => editor.commands.splitBlock()], [/^(τελεία|period)$/i, () => editor.commands.insertContent('.')], [/^(κόμμα|comma)$/i, () => editor.commands.insertContent(',')], [/^(ερωτηματικό|question mark)$/i, () => editor.commands.insertContent(';')], [/^(άνω τελεία)$/i, () => editor.commands.insertContent('·')], [/^(θαυμαστικό|exclamation mark)$/i, () => editor.commands.insertContent('!')], [/^(έντονα|bold)$/i, () => editor.commands.toggleBold()], [/^(πλάγια|italic)$/i, () => editor.commands.toggleItalic()], [/^(υπογράμμιση|underline)$/i, () => editor.commands.toggleUnderline()], [/^(αναίρεση|undo)$/i, () => editor.commands.undo()], [/^(διαγραφή|delete that)$/i, () => editor.commands.deleteSelection()], [/^(σχόλιο|add comment) (.+)$/i, (m) => { const { addComment } = window.__docComments || {}; void addComment; commands.addComment?.(); setTimeout(() => { const t = $('#cText'); if (t) t.value = m[2]; }, 200); }], [/^(διακοπή υπαγόρευσης|stop dictation)$/i, () => stopDictation()]];
let rec = null;
function stopDictation() { rec?.stop(); rec = null; $$('[data-cmd="dictateApp"]').forEach((b) => b.classList.remove('on')); $('#dictBar')?.remove(); }
async function dictateApp() {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (rec) return stopDictation();
  if (!SR) { toast('Η αναγνώριση ομιλίας δεν είναι διαθέσιμη εδώ· ανοίγει η υπαγόρευση των Windows (Win+H).'); return commands.dictate?.(); }
  const lang = store.get('dictLang', 'el-GR'); rec = new SR(); rec.lang = lang; rec.continuous = true; rec.interimResults = true;
  document.body.insertAdjacentHTML('beforeend', `<div id="dictBar" class="ra-bar"><span>🎤 Ακούω…</span><select id="dictLang"><option value="el-GR">Ελληνικά</option><option value="en-US">English</option><option value="de-DE">Deutsch</option><option value="fr-FR">Français</option></select><label class="tg small"><input type="checkbox" id="dictPunct" ${store.get('dictPunct', true) ? 'checked' : ''}> Αυτόματη στίξη</label><label class="tg small"><input type="checkbox" id="dictFilter" ${store.get('dictFilter', true) ? 'checked' : ''}> Φίλτρο ευαίσθητων φράσεων</label><button data-d="stop">⏹</button><span id="dictInterim" class="muted small"></span></div>`);
  $('#dictLang').value = lang; $('#dictLang').onchange = (e) => { store.set('dictLang', e.target.value); stopDictation(); dictateApp(); };
  $('#dictPunct').onchange = (e) => store.set('dictPunct', e.target.checked); $('#dictFilter').onchange = (e) => store.set('dictFilter', e.target.checked);
  $('#dictBar [data-d="stop"]').onclick = stopDictation;
  rec.onresult = (ev) => {
    let interim = '';
    for (let k = ev.resultIndex; k < ev.results.length; k++) {
      const r = ev.results[k]; const t = r[0].transcript.trim(); if (!r.isFinal) { interim += t; continue; }
      const cmd = VOICE_CMDS.find(([re]) => re.test(t)); if (cmd) { cmd[1](t.match(cmd[0])); continue; }
      let txt = t; if (store.get('dictFilter', true)) txt = txt.replace(/\b(γαμ\w*|μαλάκ\w*|fuck\w*|shit)\b/gi, '***');
      if (store.get('dictPunct', true)) { txt = txt.charAt(0).toLocaleUpperCase() + txt.slice(1); if (!/[.!;?]$/.test(txt)) txt += '.'; }
      const $p = editor.state.selection.$from; const need = $p.parentOffset > 0 && !/\s$/.test($p.parent.textBetween(0, $p.parentOffset)); editor.chain().focus().insertContent((need ? ' ' : '') + txt).run();
    }
    $('#dictInterim') && ($('#dictInterim').textContent = interim);
  };
  rec.onerror = (ev) => { toast('Υπαγόρευση: ' + escHtml(ev.error || 'σφάλμα'), null, true); stopDictation(); };
  rec.onend = () => { if (rec) { try { rec.start(); } catch { /* */ } } };
  rec.start(); $$('[data-cmd="dictateApp"]').forEach((b) => b.classList.add('on'));
}

/* =================== ορόσημα =================== */
function landmarks() {
  const set = (sel, attrs) => { const el = $(sel); if (el) for (const [k, v] of Object.entries(attrs)) if (!el.hasAttribute(k)) el.setAttribute(k, v); };
  set('.titlebar, header', { role: 'banner' }); set('.tabs', { 'aria-label': 'Καρτέλες κορδέλας' }); set('.ribbon', { role: 'toolbar', 'aria-label': 'Κορδέλα' });
  set('#canvas', { role: 'main', 'aria-label': 'Περιοχή εγγράφου' }); set('.statusbar', { role: 'status', 'aria-label': 'Γραμμή κατάστασης' });
  editor.view.dom.setAttribute('aria-label', 'Έγγραφο'); editor.view.dom.setAttribute('role', 'textbox'); editor.view.dom.setAttribute('aria-multiline', 'true');
  for (const a of $$('aside.side')) { a.setAttribute('role', 'complementary'); if (!a.getAttribute('aria-label')) a.setAttribute('aria-label', a.querySelector('.side-h')?.textContent.trim().split('\n')[0] || 'Παράθυρο'); }
  // οι αιωρούμενες εικόνες ανακοινώνονται στη σειρά ανάγνωσης με το εναλλακτικό τους κείμενο
  editor.on('update', () => { for (const img of editor.view.dom.querySelectorAll('img')) { if (!img.hasAttribute('alt')) img.setAttribute('alt', img.closest('[data-decorative]') ? '' : 'Εικόνα χωρίς περιγραφή'); } });
}

export function init() {
  styleOptions(); pictureExtras(); equationGalleries(); selectionModes(); marksOptions(); richAutoCorrect(); landmarks();
  Object.assign(commands, { splitCell: splitCells, rewriteVersions, thesaurus: () => thesaurusPane(), thesaurusPane: () => thesaurusPane(), spell: spellingPane, spellingPane, dictateApp });
  $('.claude-chips')?.insertAdjacentHTML('afterbegin', '<button data-cmd="rewriteVersions">Επανεγγραφή (εκδοχές)</button>');

  document.addEventListener('keydown', (e) => { if (e.key === 'F7' && e.shiftKey && !e.ctrlKey) { e.preventDefault(); thesaurusPane(); } }, true);
  window.addEventListener('keydown', (e) => { if (e.key === 'F7' && !e.shiftKey && !e.ctrlKey && !e.altKey) { e.preventDefault(); e.stopImmediatePropagation(); spellingPane(); } }, true);
  $('[data-opt-page="proofing"]')?.insertAdjacentHTML('beforeend', `<div class="setting"><div><b>Παράβλεψη λέξεων με ΚΕΦΑΛΑΙΑ</b></div><label class="switch"><input type="checkbox" id="spIgnCaps" ${store.get('spellIgnoreCaps', true) ? 'checked' : ''}><span></span></label></div><div class="setting"><div><b>Αυτόματη διόρθωση με μορφοποίηση</b><small>Επίλεξε μορφοποιημένο κείμενο και πρόσθεσέ το ως καταχώριση.</small></div><button class="pill sm" data-cmd="addRichAutoCorrect">Προσθήκη από την επιλογή…</button></div>`);
  $('#spIgnCaps')?.addEventListener('change', (e) => store.set('spellIgnoreCaps', e.target.checked));
}
