// Τακτοποίηση αντικειμένων (Διάταξη / Μορφοποίηση εικόνας): αναδίπλωση κειμένου, ελεύθερη θέση με σύρσιμο, μεταφορά μπροστά/πίσω,
// στοίχιση και κατανομή, περιστροφή/αναστροφή, παράθυρο επιλογής (εμφάνιση/απόκρυψη/μετονομασία/σειρά), διάλογος Διάταξης.
import { $, $$, commands, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast, toggleMenu } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { pageDims } from './page.js';

const cm = (px) => +(px / (96 / 2.54)).toFixed(2);
const px = (c) => Math.round((+c || 0) * (96 / 2.54));
function selImage() { const n = editor.state.selection.node; return n?.type.name === 'image' ? { n, pos: editor.state.selection.from } : null; }
function setImg(attrs, pos = null) {
  const s = pos != null ? { n: editor.state.doc.nodeAt(pos), pos } : selImage(); if (!s) { toast('Επίλεξε πρώτα μια εικόνα ή ένα σχήμα.'); return false; }
  editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(s.pos, undefined, { ...s.n.attrs, ...attrs }); return true; }).setNodeSelection(s.pos).run();
  return true;
}
const WRAPS = [['', 'Σε γραμμή με το κείμενο'], ['square', 'Τετράγωνο'], ['tight', 'Σφιχτό'], ['through', 'Διαμπερές'], ['topbottom', 'Πάνω και κάτω'], ['behind', 'Πίσω από το κείμενο'], ['front', 'Μπροστά από το κείμενο']];
function objects() { const out = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'image') out.push({ n, pos }); return true; }); return out; }

function wrap(w) {
  const s = selImage(); if (!s) return toast('Επίλεξε πρώτα μια εικόνα ή ένα σχήμα.');
  const patch = { wrap: w || null };
  if ((w === 'behind' || w === 'front') && !s.n.attrs.posX && !s.n.attrs.posY) { patch.posX = 0; patch.posY = -20; }
  if ((w === 'square' || w === 'tight' || w === 'through') && s.n.attrs.align === 'center') patch.align = null;
  setImg(patch);
}
function order(kind) {
  const s = selImage(); if (!s) return toast('Επίλεξε πρώτα μια εικόνα ή ένα σχήμα.');
  const zs = objects().map((o) => o.n.attrs.z || 0); const z = s.n.attrs.z || 0;
  const patch = { front: { z: Math.max(0, ...zs) + 1 }, forward: { z: z + 1 }, back: { z: Math.min(0, ...zs) - 1 }, backward: { z: z - 1 }, frontText: { wrap: 'front' }, behindText: { wrap: 'behind' } }[kind];
  setImg(patch);
}
function align(kind) {
  const s = selImage(); if (!s) return toast('Επίλεξε πρώτα μια εικόνα ή ένα σχήμα.');
  const free = s.n.attrs.wrap === 'behind' || s.n.attrs.wrap === 'front';
  const d = pageDims(); const cw = d.w - d.ml - d.mr; const w = +s.n.attrs.width || 200; const h = +s.n.attrs.height || w * 0.75;
  if (['left', 'center', 'right'].includes(kind)) {
    if (free) setImg({ posX: kind === 'left' ? 0 : kind === 'center' ? Math.round((cw - w) / 2) : Math.round(cw - w) });
    else setImg({ align: kind === 'left' ? null : kind });
  } else if (free) {
    const ph = d.h - d.mt - d.mb; const el = editor.view.nodeDOM(s.pos); const top = el?.getBoundingClientRect?.().top ?? 0; const pageTop = editor.view.dom.getBoundingClientRect().top; const k = state.zoom / 100;
    const yInPage = (((top - pageTop) / k) % (d.h + 28)) - d.mt; // θέση της άγκυρας μέσα στο περιεχόμενο της σελίδας
    const target = kind === 'top' ? 0 : kind === 'middle' ? (ph - h) / 2 : ph - h;
    setImg({ posY: Math.round(target - yInPage + (s.n.attrs.posY || 0)) });
  } else toast('Η κατακόρυφη στοίχιση ισχύει για αντικείμενα «Μπροστά από/Πίσω από το κείμενο».');
}
function distribute(axis) {
  const list = objects().filter((o) => o.n.attrs.wrap === 'behind' || o.n.attrs.wrap === 'front');
  if (list.length < 3) return toast('Η κατανομή χρειάζεται τουλάχιστον τρία αντικείμενα «Μπροστά από/Πίσω από το κείμενο».');
  const key = axis === 'h' ? 'posX' : 'posY'; const sorted = [...list].sort((a, b) => (a.n.attrs[key] || 0) - (b.n.attrs[key] || 0));
  const a = sorted[0].n.attrs[key] || 0; const b = sorted[sorted.length - 1].n.attrs[key] || 0; const step = (b - a) / (sorted.length - 1);
  const tr = editor.state.tr; sorted.forEach((o, i) => tr.setNodeMarkup(o.pos, undefined, { ...o.n.attrs, [key]: Math.round(a + i * step) })); editor.view.dispatch(tr);
}
function rotate(kind) {
  const s = selImage(); if (!s) return toast('Επίλεξε πρώτα μια εικόνα ή ένα σχήμα.');
  const r = s.n.attrs.rotate || 0;
  if (kind === 'right') setImg({ rotate: (r + 90) % 360 }); else if (kind === 'left') setImg({ rotate: (r + 270) % 360 });
  else if (kind === 'flipH') setImg({ flipH: !s.n.attrs.flipH }); else if (kind === 'flipV') setImg({ flipV: !s.n.attrs.flipV });
  else if (kind === 'more') layoutDialog('size');
}

/* ---------- Διάλογος Διάταξης ---------- */
async function layoutDialog(tab = 'pos') {
  closeMenus();
  const s = selImage(); if (!s) return toast('Επίλεξε πρώτα μια εικόνα ή ένα σχήμα.');
  const a = s.n.attrs; const d = pageDims(); const cw = d.w - d.ml - d.mr;
  const w0 = +a.width || 200; const h0 = +a.height || Math.round(w0 * 0.75);
  const r = await dialog('Διάταξη', `<div class="tabs-row"><button type="button" data-lt="pos" class="${tab === 'pos' ? 'on' : ''}">Θέση</button><button type="button" data-lt="wrap" class="${tab === 'wrap' ? 'on' : ''}">Αναδίπλωση κειμένου</button><button type="button" data-lt="size" class="${tab === 'size' ? 'on' : ''}">Μέγεθος</button></div>
    <div data-lp="pos" ${tab === 'pos' ? '' : 'hidden'}><div class="grid2"><div><label>Οριζόντια — απόλυτη θέση (cm), σχετικά με το περιθώριο</label><input type="number" id="lyX" step="0.1" value="${cm(a.posX || 0)}"></div>
      <div><label>Ή στοίχιση</label><select id="lyAlignH"><option value="">(χειροκίνητα)</option><option value="left">Αριστερά</option><option value="center">Στο κέντρο</option><option value="right">Δεξιά</option></select></div>
      <div><label>Κατακόρυφα — απόλυτη θέση (cm), κάτω από την παράγραφο</label><input type="number" id="lyY" step="0.1" value="${cm(a.posY || 0)}"></div><div></div></div>
      <label class="tg"><input type="checkbox" id="lyLock" ${a.lockAnchor ? 'checked' : ''}> Κλείδωμα άγκυρας</label> <label class="tg"><input type="checkbox" id="lyMove" checked disabled> Μετακίνηση αντικειμένου με το κείμενο</label>
      <p class="muted small">Η απόλυτη θέση ισχύει για τα αντικείμενα «Πίσω από/Μπροστά από το κείμενο». Μπορείς και να τα σύρεις με το ποντίκι.</p></div>
    <div data-lp="wrap" ${tab === 'wrap' ? '' : 'hidden'}><label>Στυλ αναδίπλωσης</label><select id="lyWrap">${WRAPS.map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select>
      <div class="grid2"><div><label>Αναδίπλωση κειμένου</label><select id="lySide"><option value="">Δεξιά από το αντικείμενο</option><option value="right">Αριστερά από το αντικείμενο</option></select></div><div><label>Απόσταση από το κείμενο (cm)</label><input type="number" id="lyDist" step="0.05" min="0" value="${cm(a.dist ?? 12)}"></div></div></div>
    <div data-lp="size" ${tab === 'size' ? '' : 'hidden'}><div class="grid2"><div><label>Ύψος (cm)</label><input type="number" id="lyH" step="0.1" value="${cm(h0)}"></div><div><label>Πλάτος (cm)</label><input type="number" id="lyW" step="0.1" value="${cm(w0)}"></div>
      <div><label>Κλίμακα ύψους (%)</label><input type="number" id="lySH" value="100"></div><div><label>Κλίμακα πλάτους (%)</label><input type="number" id="lySW" value="100"></div>
      <div><label>Σχετικά με το πλάτος του περιθωρίου (%)</label><input type="number" id="lyRel" placeholder="π.χ. 50"></div><div><label>Περιστροφή (°)</label><input type="number" id="lyRot" step="1" value="${a.rotate || 0}"></div></div>
      <label class="tg"><input type="checkbox" id="lyAspect" checked> Κλείδωμα αναλογίας διαστάσεων</label> <label class="tg"><input type="checkbox" id="lyFH" ${a.flipH ? 'checked' : ''}> Οριζόντια αναστροφή</label> <label class="tg"><input type="checkbox" id="lyFV" ${a.flipV ? 'checked' : ''}> Κατακόρυφη αναστροφή</label></div>`,
  [{ label: 'Επαναφορά', value: 'reset' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (dl) => {
    dl.querySelector('#lyWrap').value = a.wrap || ''; dl.querySelector('#lySide').value = a.align === 'right' ? 'right' : '';
    dl.querySelectorAll('[data-lt]').forEach((b) => b.addEventListener('click', () => { dl.querySelectorAll('[data-lt]').forEach((x) => x.classList.toggle('on', x === b)); dl.querySelectorAll('[data-lp]').forEach((p) => { p.hidden = p.dataset.lp !== b.dataset.lt; }); }));
    const W = dl.querySelector('#lyW'); const H = dl.querySelector('#lyH'); const asp = dl.querySelector('#lyAspect'); const ratio = h0 / w0;
    W.addEventListener('input', () => { if (asp.checked) H.value = (+W.value * ratio).toFixed(2); });
    H.addEventListener('input', () => { if (asp.checked) W.value = (+H.value / ratio).toFixed(2); });
    dl.querySelector('#lySW').addEventListener('input', (e) => { W.value = (cm(w0) * +e.target.value / 100).toFixed(2); if (asp.checked) { H.value = (cm(h0) * +e.target.value / 100).toFixed(2); dl.querySelector('#lySH').value = e.target.value; } });
    dl.querySelector('#lySH').addEventListener('input', (e) => { H.value = (cm(h0) * +e.target.value / 100).toFixed(2); if (asp.checked) { W.value = (cm(w0) * +e.target.value / 100).toFixed(2); dl.querySelector('#lySW').value = e.target.value; } });
    dl.querySelector('#lyRel').addEventListener('input', (e) => { const w = cw * +e.target.value / 100; W.value = cm(w).toFixed(2); if (asp.checked) H.value = cm(w * ratio).toFixed(2); });
  });
  if (r === 'reset') return setImg({ rotate: 0, flipH: false, flipV: false, width: null, height: null, posX: 0, posY: 0 });
  if (r !== 'ok') return;
  const wrapV = $('#lyWrap').value || null; const ah = $('#lyAlignH').value;
  const patch = { wrap: wrapV, posX: px($('#lyX').value), posY: px($('#lyY').value), lockAnchor: $('#lyLock').checked, dist: px($('#lyDist').value), width: Math.max(10, px($('#lyW').value)), height: Math.max(10, px($('#lyH').value)), rotate: ((+$('#lyRot').value % 360) + 360) % 360, flipH: $('#lyFH').checked, flipV: $('#lyFV').checked };
  if (wrapV === 'square' || wrapV === 'tight' || wrapV === 'through') patch.align = $('#lySide').value || null;
  setImg(patch);
  if (ah) align(ah);
}

/* ---------- Παράθυρο επιλογής ---------- */
function selectionPane() {
  let p = $('#selPane');
  if (!p) {
    p = document.createElement('aside'); p.id = 'selPane'; p.className = 'side sel-pane'; p.hidden = true;
    p.innerHTML = '<div class="side-h">Επιλογή <button class="btn sm" data-sp="close"><i data-lucide="x"></i></button></div><div class="ms-row" style="padding:0 12px 8px"><button class="pill sm" data-sp="showAll">Εμφάνιση όλων</button><button class="pill sm" data-sp="hideAll">Απόκρυψη όλων</button><button class="btn sm" data-sp="up" title="Μεταφορά προς τα εμπρός"><i data-lucide="chevron-up"></i></button><button class="btn sm" data-sp="down" title="Μεταφορά προς τα πίσω"><i data-lucide="chevron-down"></i></button></div><div class="sp-list" id="selList"></div>';
    $('.workspace').appendChild(p); icons();
    p.addEventListener('click', (e) => {
      const b = e.target.closest('[data-sp]'); const row = e.target.closest('[data-sp-pos]');
      if (b) {
        const k = b.dataset.sp;
        if (k === 'close') { p.hidden = true; return; }
        if (k === 'showAll' || k === 'hideAll') { const tr = editor.state.tr; objects().forEach((o) => tr.setNodeMarkup(o.pos, undefined, { ...o.n.attrs, hidden: k === 'hideAll' })); editor.view.dispatch(tr); }
        if (k === 'up') order('forward'); if (k === 'down') order('backward');
        if (k === 'eye') { const pos = +b.closest('[data-sp-pos]').dataset.spPos; const n = editor.state.doc.nodeAt(pos); setImg({ hidden: !n.attrs.hidden }, pos); }
        renderSel(); return;
      }
      if (row) { editor.chain().focus().setNodeSelection(+row.dataset.spPos).scrollIntoView().run(); renderSel(); }
    });
    p.addEventListener('dblclick', (e) => {
      const row = e.target.closest('[data-sp-pos]'); if (!row) return; const pos = +row.dataset.spPos; const n = editor.state.doc.nodeAt(pos);
      const name = prompt('Όνομα αντικειμένου:', n.attrs.objName || n.attrs.alt || ''); if (name != null) { setImg({ objName: name.trim() || null }, pos); renderSel(); }
    });
    editor.on('update', () => { if (!p.hidden) renderSel(); }); editor.on('selectionUpdate', () => { if (!p.hidden) renderSel(); });
  }
  p.hidden = !p.hidden; if (!p.hidden) renderSel();
}
function renderSel() {
  const list = objects().sort((a, b) => (b.n.attrs.z || 0) - (a.n.attrs.z || 0)); const cur = editor.state.selection.from;
  $('#selList').innerHTML = list.length ? list.map((o, i) => `<div class="sp-row ${o.pos === cur && editor.state.selection.node ? 'on' : ''}" data-sp-pos="${o.pos}" title="Διπλό κλικ για μετονομασία"><span>${escHtml(o.n.attrs.objName || o.n.attrs.alt || (o.n.attrs.smartart ? 'SmartArt ' : /svg/.test(o.n.attrs.src || '') ? 'Σχήμα ' : 'Εικόνα ') + (i + 1))}</span><button data-sp="eye" title="${o.n.attrs.hidden ? 'Εμφάνιση' : 'Απόκρυψη'}">${o.n.attrs.hidden ? '◌' : '👁'}</button></div>`).join('') : '<p class="muted small" style="padding:0 6px">Δεν υπάρχουν αντικείμενα σε αυτή τη σελίδα.</p>';
}

/* ---------- Σύρσιμο αντικειμένων «Μπροστά/Πίσω από το κείμενο» ---------- */
function initDrag() {
  let drag = null;
  editor.view.dom.addEventListener('mousedown', (e) => {
    const img = e.target.closest('img[data-wrap="behind"], img[data-wrap="front"]'); if (!img || e.button !== 0) return;
    if (e.target.closest('[data-resize-handle]')) return;
    const pos = editor.view.posAtDOM(img.closest('[data-resize-container]') || img, 0); const n = editor.state.doc.nodeAt(pos)?.type.name === 'image' ? editor.state.doc.nodeAt(pos) : null;
    const realPos = n ? pos : pos - 1; const node = editor.state.doc.nodeAt(realPos); if (node?.type.name !== 'image') return;
    if (node.attrs.lockAnchor && e.altKey) return;
    e.preventDefault(); editor.commands.setNodeSelection(realPos);
    drag = { pos: realPos, x: e.clientX, y: e.clientY, x0: node.attrs.posX || 0, y0: node.attrs.posY || 0, img };
  }, true);
  window.addEventListener('mousemove', (e) => { if (!drag) return; const k = state.zoom / 100; drag.img.style.translate = `${drag.x0 + (e.clientX - drag.x) / k}px ${drag.y0 + (e.clientY - drag.y) / k}px`; });
  window.addEventListener('mouseup', (e) => {
    if (!drag) return; const d = drag; drag = null; const k = state.zoom / 100;
    const dx = (e.clientX - d.x) / k; const dy = (e.clientY - d.y) / k; if (Math.abs(dx) < 2 && Math.abs(dy) < 2) return;
    setImg({ posX: Math.round(d.x0 + dx), posY: Math.round(d.y0 + dy) }, d.pos);
  });
}

function arrangeGroup(sfx) {
  const m = (id, items) => `<div class="menu list-menu" id="${id}${sfx}">${items}</div>`;
  return `<div class="group arrange-group"><div class="row">
    <div class="dropdown"><button class="btn big" data-cmd="wrapMenu${sfx}"><i data-lucide="wrap-text"></i><span>Αναδίπλωση κειμένου</span></button>${m('wrapMenu', WRAPS.map(([k, l]) => `<button data-wrap-set="${k}">${l}</button>`).join('') + '<div class="menu-sep"></div><button data-cmd="layoutWrap">Περισσότερες επιλογές διάταξης…</button>')}</div>
    <div class="col">
      <div class="dropdown"><button class="btn lbl" data-cmd="fwdMenu${sfx}"><i data-lucide="bring-to-front"></i><span>Μεταφορά μπροστά</span><i data-lucide="chevron-down" class="mini"></i></button>${m('fwdMenu', '<button data-order="forward">Μεταφορά προς τα εμπρός</button><button data-order="front">Μεταφορά σε πρώτο πλάνο</button><button data-order="frontText">Μεταφορά μπροστά από το κείμενο</button>')}</div>
      <div class="dropdown"><button class="btn lbl" data-cmd="backMenu${sfx}"><i data-lucide="send-to-back"></i><span>Μεταφορά πίσω</span><i data-lucide="chevron-down" class="mini"></i></button>${m('backMenu', '<button data-order="backward">Μεταφορά προς τα πίσω</button><button data-order="back">Μεταφορά στο παρασκήνιο</button><button data-order="behindText">Μεταφορά πίσω από το κείμενο</button>')}</div>
      <button class="btn lbl" data-cmd="selectionPane"><i data-lucide="layers"></i><span>Παράθυρο επιλογής</span></button>
    </div><div class="col">
      <div class="dropdown"><button class="btn lbl" data-cmd="alignMenu${sfx}"><i data-lucide="align-horizontal-distribute-center"></i><span>Στοίχιση</span><i data-lucide="chevron-down" class="mini"></i></button>${m('alignMenu', '<button data-objalign="left">Στοίχιση αριστερά</button><button data-objalign="center">Στοίχιση στο κέντρο</button><button data-objalign="right">Στοίχιση δεξιά</button><div class="menu-sep"></div><button data-objalign="top">Στοίχιση επάνω</button><button data-objalign="middle">Στοίχιση στη μέση</button><button data-objalign="bottom">Στοίχιση κάτω</button><div class="menu-sep"></div><button data-objalign="distH">Οριζόντια κατανομή</button><button data-objalign="distV">Κατακόρυφη κατανομή</button>')}</div>
      <div class="dropdown"><button class="btn lbl" data-cmd="rotMenu${sfx}"><i data-lucide="rotate-cw"></i><span>Περιστροφή</span><i data-lucide="chevron-down" class="mini"></i></button>${m('rotMenu', '<button data-rot="right">Περιστροφή δεξιά 90°</button><button data-rot="left">Περιστροφή αριστερά 90°</button><button data-rot="flipV">Κατακόρυφη αναστροφή</button><button data-rot="flipH">Οριζόντια αναστροφή</button><div class="menu-sep"></div><button data-rot="more">Περισσότερες επιλογές περιστροφής…</button>')}</div>
      <button class="btn lbl" data-cmd="layoutDialog"><i data-lucide="layout-template"></i><span>Διάταξη…</span></button>
    </div></div><label>Τακτοποίηση</label></div>`;
}

export function init() {
  // ομάδα Τακτοποίηση στη Διάταξη (αντικαθιστά την απλή στοίχιση εικόνας) και στη Μορφοποίηση εικόνας
  const layoutImgGroup = [...$$('[data-panel="layout"] .group')].find((g) => g.querySelector('[data-cmd="imgAlignLeft"]'));
  if (layoutImgGroup) layoutImgGroup.outerHTML = arrangeGroup('L');
  $('[data-panel="picture"] .group:nth-of-type(2)')?.insertAdjacentHTML('afterend', arrangeGroup('P'));
  icons();
  const menusCmd = {}; for (const sfx of ['L', 'P']) for (const k of ['wrapMenu', 'fwdMenu', 'backMenu', 'alignMenu', 'rotMenu']) menusCmd[k + sfx] = () => toggleMenu('#' + k + sfx);
  document.addEventListener('click', (e) => {
    const t = e.target.closest('[data-wrap-set],[data-order],[data-objalign],[data-rot]'); if (!t) return;
    closeMenus();
    if (t.dataset.wrapSet != null) wrap(t.dataset.wrapSet);
    else if (t.dataset.order) order(t.dataset.order);
    else if (t.dataset.objalign) { const v = t.dataset.objalign; if (v === 'distH') distribute('h'); else if (v === 'distV') distribute('v'); else align(v); }
    else if (t.dataset.rot) rotate(t.dataset.rot);
  });
  initDrag();
  Object.assign(commands, menusCmd, {
    layoutDialog: () => layoutDialog('pos'), layoutWrap: () => layoutDialog('wrap'), selectionPane,
    rotateRight: () => rotate('right'), rotateLeft: () => rotate('left'), flipH: () => rotate('flipH'), flipV: () => rotate('flipV'),
    groupObjects: () => toast('Η ομαδοποίηση αντικειμένων δεν υποστηρίζεται ακόμη.'),
  });
}
