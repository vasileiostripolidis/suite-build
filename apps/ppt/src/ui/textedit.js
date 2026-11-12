// Επεξεργασία κειμένου πάνω στη διαφάνεια: ένα contenteditable με την ίδια μορφή, πάνω από το σχήμα.
// Το περιεχόμενο μετατρέπεται συνεχώς σε παραγράφους/τμήματα του μοντέλου (αναίρεση ανά λέξεις).
import { S, $, emit, slide, commands } from './state.js';
import { resolveColor, resolveFont, textDefaults, levelDefaults, emptyPara } from '../core/model.js';
import { layoutText, bulletOf, numText } from '../core/text.js';
import { neededHeight, tableGeom } from '../core/render.js';

let ed = null; // { s, cell:'r,c'|null, root, body, def, scale }
export const editingId = () => ed?.s.id ?? null;
export const editorEl = () => ed?.body || null;
export const isEditing = () => !!ed;
const SENT = { color: '#010203', hl: '#030201', font: 'zz-sentinel-font' };

function cellOf(s, cell) { const [r, c] = cell.split(',').map(Number); return s.table.rows[r].cells[c]; }
function cellDef(s, cell) { const [r] = cell.split(',').map(Number); const header = s.table.style?.firstRow !== false && r === 0; return { sz: 18, font: 'minor', color: header ? 'bg1' : 'tx1', algn: 'l', b: header, bullets: false }; }
const textOf = () => (ed.cell ? cellOf(ed.s, ed.cell).text : ed.s.text);

/* ---------- μοντέλο → DOM ---------- */
function runSpan(r, def, para) {
  const sp = document.createElement('span'); sp.textContent = r.t;
  if (r.sz != null) { sp.dataset.sz = r.sz; sp.style.fontSize = `calc(var(--fs) * ${r.sz})`; }
  if (r.color) { sp.dataset.color = r.color; sp.style.color = resolveColor(r.color, S.pres.theme); }
  if (r.font) { sp.dataset.font = r.font; sp.style.fontFamily = `"${resolveFont(r.font, S.pres.theme)}"`; }
  if (r.hl) { sp.dataset.hl = r.hl; sp.style.backgroundColor = resolveColor(r.hl, S.pres.theme); }
  if (r.link) { sp.dataset.link = r.link; sp.style.textDecoration = 'underline'; }
  if (r.b != null) sp.style.fontWeight = r.b ? 'bold' : 'normal';
  if (r.i) sp.style.fontStyle = 'italic';
  const deco = [r.u && 'underline', r.s && 'line-through'].filter(Boolean).join(' '); if (deco) sp.style.textDecorationLine = deco;
  if (r.sup) sp.style.verticalAlign = r.sup > 0 ? 'super' : 'sub';
  void def; void para; return sp;
}
function styleP(p, para, def, index) {
  const ld = levelDefaults(def, para.lvl || 0); const bul = bulletOf(para, def);
  const marL = para.marL ?? ld.marL; const indent = para.indent ?? ld.indent; const lnSpc = (para.lnSpc ?? def.lnSpc ?? 100) / 100;
  const sz = para.runs?.find((r) => r.sz)?.sz ?? para.end?.sz ?? ld.sz;
  p.style.fontSize = `calc(var(--fs) * ${ld.sz})`;
  p.style.textAlign = { l: 'left', ctr: 'center', r: 'right', just: 'justify' }[para.algn || def.algn || 'l'];
  p.style.paddingLeft = `calc(var(--z) * ${bul ? marL : Math.max(0, marL)})`;
  p.style.textIndent = bul ? '0' : `calc(var(--z) * ${indent})`;
  p.style.lineHeight = String(1.2 * lnSpc);
  p.style.marginTop = index ? `calc(var(--fs) * ${para.spcBef ?? (def.bullets ? 10 : 0)})` : '0';
  p.style.marginBottom = `calc(var(--fs) * ${para.spcAft ?? 0})`;
  if (bul) {
    p.style.setProperty('--bx', `calc(var(--z) * ${marL + indent})`);
    p.style.setProperty('--bs', `calc(var(--fs) * ${sz * ((bul.size || 100) / 100)})`);
    if (bul.color) p.style.setProperty('--bc', resolveColor(bul.color, S.pres.theme)); else p.style.removeProperty('--bc');
    if (bul.font) p.style.setProperty('--bf', `"${bul.font}"`); else p.style.removeProperty('--bf');
  } else delete p.dataset.bul;
}
function buildDom(text, def) {
  const frag = document.createDocumentFragment();
  (text.paras?.length ? text.paras : [emptyPara()]).forEach((para, i) => {
    const p = document.createElement('p'); const { runs, ...rest } = para; p.dataset.para = JSON.stringify(rest);
    for (const r of runs) { if (r.br) p.appendChild(document.createElement('br')); else if (r.t) p.appendChild(runSpan(r, def, para)); }
    if (!p.childNodes.length) { p.appendChild(document.createElement('br')); const r0 = runs[0]; if (r0 && (r0.sz || r0.color || r0.b != null)) p.dataset.empty = JSON.stringify({ ...r0, t: undefined }); }
    styleP(p, para, def, i); frag.appendChild(p);
  });
  return frag;
}
function refreshBullets() {
  if (!ed) return; const def = ed.def; const counters = [];
  [...ed.body.children].forEach((p, i) => {
    const para = paraAttrs(p); const bul = bulletOf(para, def); const lvl = para.lvl || 0;
    counters.length = lvl + 1; if (bul?.num) counters[lvl] = counters[lvl] ? counters[lvl] + 1 : bul.start || 1; else counters[lvl] = 0;
    styleP(p, { ...para, runs: [] }, def, i);
    if (bul) p.dataset.bul = bul.num ? numText(bul.num, counters[lvl]) : bul.char || '•';
  });
}
const paraAttrs = (p) => { try { return JSON.parse(p.dataset.para || '{}'); } catch { return {}; } };

/* ---------- DOM → μοντέλο ---------- */
const rgbHex = (c) => { const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c || ''); return m ? '#' + [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('') : null; };
function styleFor(node, p) {
  const chain = []; for (let el = node.parentElement; el && el !== p; el = el.parentElement) chain.unshift(el);
  const st = {};
  for (const el of chain) {
    const t = el.tagName; const cs = el.style;
    if (t === 'B' || t === 'STRONG') st.b = true; if (t === 'I' || t === 'EM') st.i = true; if (t === 'U') st.u = true; if (t === 'S' || t === 'STRIKE') st.s = true;
    if (t === 'SUP') st.sup = 30; if (t === 'SUB') st.sup = -25;
    if (cs.fontWeight) st.b = cs.fontWeight === 'bold' || +cs.fontWeight >= 600;
    if (cs.fontStyle) st.i = cs.fontStyle === 'italic';
    const deco = cs.textDecorationLine || cs.textDecoration; if (deco) { st.u = /underline/.test(deco); st.s = /line-through/.test(deco); }
    if (cs.verticalAlign) st.sup = cs.verticalAlign === 'super' ? 30 : cs.verticalAlign === 'sub' ? -25 : 0;
    if (el.dataset.sz) st.sz = +el.dataset.sz; else if (cs.fontSize && /px$/.test(cs.fontSize)) st.sz = Math.round((parseFloat(cs.fontSize) / (S.zoom * ed.scale)) * 2) / 2;
    if (el.dataset.color) st.color = el.dataset.color; else if (cs.color) st.color = rgbHex(cs.color) || st.color;
    if (el.dataset.font) st.font = el.dataset.font; else if (cs.fontFamily) st.font = cs.fontFamily.split(',')[0].replace(/["']/g, '').trim();
    if (el.dataset.hl) st.hl = el.dataset.hl; else if (cs.backgroundColor && cs.backgroundColor !== 'transparent') st.hl = rgbHex(cs.backgroundColor) || st.hl;
    if (el.dataset.link) st.link = el.dataset.link;
    if (t === 'FONT') { if (el.color) st.color = el.color; if (el.face) st.font = el.face; }
  }
  for (const k of Object.keys(st)) if (st[k] === false || st[k] === 0 && k === 'sup') delete st[k];
  if (st.b === false) delete st.b;
  return st;
}
const same = (a, b) => { const ka = Object.keys(a); const kb = Object.keys(b); return ka.length === kb.length && ka.every((k) => a[k] === b[k]); };
/** Το contenteditable μπορεί να αφήσει κείμενο ή <div> εκτός παραγράφων: όλα μπαίνουν σε <p>. */
function normalize() {
  const body = ed.body; let cur = null; const tmpl = body.querySelector(':scope > p');
  for (const n of [...body.childNodes]) {
    if (n.nodeType === 1 && n.tagName === 'P') { cur = null; continue; }
    if (n.nodeType === 1 && n.tagName === 'DIV') { const p = document.createElement('p'); for (const a of n.attributes) p.setAttribute(a.name, a.value); p.append(...n.childNodes); n.replaceWith(p); cur = null; continue; }
    if (n.nodeType === 3 && !n.data.length) { n.remove(); continue; }
    if (!cur) { cur = document.createElement('p'); if (tmpl) { cur.dataset.para = tmpl.dataset.para || '{}'; if (tmpl.dataset.empty) cur.dataset.empty = tmpl.dataset.empty; } n.before(cur); }
    cur.appendChild(n);
  }
  if (!body.children.length) { const p = document.createElement('p'); p.dataset.para = '{}'; p.appendChild(document.createElement('br')); body.appendChild(p); }
}
function readDom() {
  normalize();
  const paras = [];
  for (const p of ed.body.children) {
    const attrs = paraAttrs(p); const runs = [];
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    let n; const all = [];
    while ((n = walker.nextNode())) { if (n.nodeType === 3) { if (n.data) all.push(n); } else if (n.tagName === 'BR') all.push(n); }
    all.forEach((node, i) => {
      if (node.nodeType !== 3) { if (i < all.length - 1) runs.push({ br: true, t: '' }); return; }
      const st = styleFor(node, p); const t = node.data.replace(/ /g, ' ');
      const last = runs.at(-1); if (last && !last.br && same(Object.fromEntries(Object.entries(last).filter(([k]) => k !== 't')), st)) last.t += t; else runs.push({ t, ...st });
    });
    if (!runs.length) { let e = {}; try { e = JSON.parse(p.dataset.empty || '{}'); } catch { /* */ } delete e.t; runs.push({ t: '', ...e }); }
    paras.push({ ...attrs, runs });
  }
  return paras.length ? paras : [emptyPara()];
}

/* ---------- συγχρονισμός ---------- */
let syncT = 0;
function sync(final = false) {
  if (!ed) return;
  clearTimeout(syncT);
  const run = () => {
    if (!ed) return;
    normalize(); refreshBullets();
    const paras = readDom(); const s = ed.s; const cell = ed.cell;
    const cur = cell ? cellOf(s, cell).text?.paras : s.text?.paras;
    if (JSON.stringify(cur) === JSON.stringify(paras)) return;
    S.hist.change('Πληκτρολόγηση', () => {
      const sh = slide().shapes.find((x) => x.id === s.id) || s;
      if (cell) { const c = cellOf(sh, cell); c.text = { ...(c.text || {}), paras }; } else sh.text = { ...sh.text, paras };
      if (!cell && sh.text.autofit === 'shape') { const ctx = document.createElement('canvas').getContext('2d'); sh.h = neededHeight(ctx, S.pres, slide(), sh); }
      ed.s = sh;
    }, { key: `type:${s.id}:${cell || ''}` });
    place();
  };
  if (final) run(); else syncT = setTimeout(run, 120);
}

/** Θέση και κλίμακα του επεξεργαστή πάνω στο σχήμα. */
function place() {
  if (!ed) return; const z = S.zoom; const s = ed.s; let x = s.x; let y = s.y; let w = s.w; let h = s.h; let rot = s.rot || 0; let text = textOf() || { paras: [emptyPara()] };
  if (ed.cell) { const { xs, ys } = tableGeom(s); const [r, c] = ed.cell.split(',').map(Number); const cl = cellOf(s, ed.cell); x = s.x + xs[c]; y = s.y + ys[r]; w = xs[Math.min(xs.length - 1, c + (cl.gridSpan || 1))] - xs[c]; h = ys[Math.min(ys.length - 1, r + (cl.rowSpan || 1))] - ys[r]; rot = 0; text = { inset: [7.2, 3.6, 7.2, 3.6], anchor: cl.anchor || 't', ...text }; }
  const ctx = document.createElement('canvas').getContext('2d');
  const lay = layoutText(ctx, { inset: [7.2, 3.6, 7.2, 3.6], ...text }, ed.def, S.pres.theme, w, h);
  ed.scale = lay.scale || 1;
  const [l, t, r, b] = text.inset || [7.2, 3.6, 7.2, 3.6];
  const root = ed.root;
  Object.assign(root.style, { left: 40 + x * z + 'px', top: 40 + y * z + 'px', width: w * z + 'px', height: Math.max(h, 0) * z + 'px', transform: rot ? `rotate(${rot}deg)` : '', padding: `${t * z}px ${r * z}px ${b * z}px ${l * z}px` });
  root.style.setProperty('--z', z + 'px'); root.style.setProperty('--fs', z * ed.scale + 'px');
  root.className = `text-editor a-${text.anchor || 't'}${text.wrap === false ? ' nowrap' : ''}`;
  ed.body.style.color = resolveColor(ed.def.color || 'tx1', S.pres.theme); ed.body.style.fontFamily = `"${resolveFont(ed.def.font || 'minor', S.pres.theme)}", Carlito, Calibri, sans-serif`; ed.body.style.fontWeight = ed.def.b ? 'bold' : 'normal';
  emit('editing');
}

/* ---------- έναρξη / τέλος ---------- */
export function startEdit(s, { at, placeCaret, cell, selectAll } = {}) {
  if (!s) return; if (ed) endEdit(true);
  if (!cell && !s.text) { S.hist.change('Κείμενο', () => { s.text = { paras: [emptyPara()], anchor: 'ctr', inset: [7.2, 3.6, 7.2, 3.6], wrap: true, autofit: 'none' }; }); }
  const def = cell ? cellDef(s, cell) : textDefaults(S.pres, slide(), s);
  const root = document.createElement('div'); const body = document.createElement('div'); body.className = 'ed'; body.contentEditable = 'true'; body.spellcheck = S.spell !== false; body.lang = 'el';
  root.appendChild(body); $('#overlay').appendChild(root);
  ed = { s, cell: cell || null, root, body, def, scale: 1 };
  S.editing = { id: s.id, cell: cell || null };
  const text = cell ? (cellOf(s, cell).text ||= { paras: [emptyPara()] }) : s.text;
  body.appendChild(buildDom(text, def)); refreshBullets(); place();
  try { document.execCommand('defaultParagraphSeparator', false, 'p'); document.execCommand('styleWithCSS', false, true); } catch { /* */ }
  body.addEventListener('input', () => sync());
  body.addEventListener('keydown', onKey);
  body.addEventListener('paste', onPaste);
  body.addEventListener('blur', () => setTimeout(() => { if (ed && ed.body === body && !body.contains(document.activeElement) && !document.activeElement?.closest?.('.ribbon, .menu, dialog')) endEdit(true); }, 0));
  document.addEventListener('selectionchange', onSel);
  body.focus();
  const sel = getSelection(); let range = null;
  if (at && document.caretRangeFromPoint) { range = document.caretRangeFromPoint(at.clientX, at.clientY); if (range && !body.contains(range.startContainer)) range = null; }
  if (!range || selectAll) { range = document.createRange(); const ps = body.children; if (selectAll && ps.length) { range.setStart(ps[0], 0); range.setEnd(ps[ps.length - 1], ps[ps.length - 1].childNodes.length); } else { range.selectNodeContents(ps[ps.length - 1] || body); range.collapse(placeCaret === 'start' ? true : false); if (placeCaret === 'start') { range.selectNodeContents(ps[0] || body); range.collapse(true); } } }
  sel.removeAllRanges(); sel.addRange(range);
  emit('selection'); commands.refreshStage?.();
}
export function endEdit(commit = true) {
  if (!ed) return; const e = ed;
  if (commit) sync(true);
  document.removeEventListener('selectionchange', onSel);
  ed = null; S.editing = null; e.root.remove();
  // κενό πλαίσιο κειμένου που δεν είναι σύμβολο κράτησης θέσης: διαγράφεται (όπως στο PowerPoint)
  const s = slide()?.shapes.find((x) => x.id === e.s.id);
  if (s && !e.cell && s.textbox && !s.ph && !(s.text?.paras || []).some((p) => p.runs.some((r) => r.t))) {
    S.hist.change('Διαγραφή', () => { const sl = slide(); sl.shapes = sl.shapes.filter((x) => x.id !== s.id); S.sel = []; });
  }
  emit('selection'); commands.refreshStage?.();
}
let savedRange = null;
function onSel() { const s = getSelection(); if (ed && s.rangeCount && ed.body.contains(s.anchorNode)) { savedRange = s.getRangeAt(0).cloneRange(); emit('textSelection'); } }
/** Επαναφορά της επιλογής κειμένου (μετά από κλικ σε λίστα της κορδέλας). */
export function restoreRange() { if (!ed) return; ed.body.focus(); if (savedRange) { const s = getSelection(); s.removeAllRanges(); s.addRange(savedRange); } }

function onKey(e) {
  if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); endEdit(true); return; }
  if (e.key === 'Tab') { e.preventDefault(); e.stopPropagation(); if (ed.cell) { commands.nextCell?.(e.shiftKey); return; } changeLevel(e.shiftKey ? -1 : 1); return; }
  if ((e.ctrlKey || e.metaKey) && !e.altKey) {
    const k = e.key.toLowerCase();
    if (k === 'z' || k === 'y') { e.preventDefault(); sync(true); e.stopPropagation(); commands[k === 'z' ? 'undo' : 'redo'](); return; }
    if (k === 'a') { e.preventDefault(); e.stopPropagation(); const r = document.createRange(); r.selectNodeContents(ed.body); const s = getSelection(); s.removeAllRanges(); s.addRange(r); return; }
    if (k === 'b' || k === 'i' || k === 'u') { e.preventDefault(); e.stopPropagation(); applyText(k === 'b' ? 'bold' : k === 'i' ? 'italic' : 'underline'); return; }
    if (k === 'e' || k === 'l' || k === 'r' || k === 'j') { e.preventDefault(); e.stopPropagation(); setParaProp({ algn: { e: 'ctr', l: 'l', r: 'r', j: 'just' }[k] }); return; }
    if (e.key === ']' || e.key === '[') { e.preventDefault(); e.stopPropagation(); commands[e.key === ']' ? 'fontGrow' : 'fontShrink'](); return; }
  }
  e.stopPropagation();
}
function onPaste(e) {
  const dt = e.clipboardData; if (!dt) return;
  const img = [...dt.items].find((i) => i.type.startsWith('image/')); if (img) { e.preventDefault(); commands.pasteImage?.(img.getAsFile()); return; }
  e.preventDefault(); const t = dt.getData('text/plain'); if (t) document.execCommand('insertText', false, t.replace(/\r\n?/g, '\n'));
}

/* ---------- εντολές μορφοποίησης κατά την επεξεργασία ---------- */
/** Παράγραφοι που καλύπτει η επιλογή. */
export function selectedParas() {
  if (!ed) return []; const s = getSelection(); if (!s.rangeCount) return [ed.body.firstElementChild];
  const r = s.getRangeAt(0); const ps = [...ed.body.children].filter((p) => r.intersectsNode(p));
  return ps.length ? ps : [ed.body.firstElementChild];
}
export function setParaProp(patch) {
  if (!ed) return false;
  for (const p of selectedParas()) { const a = { ...paraAttrs(p), ...patch }; for (const k of Object.keys(a)) if (a[k] === undefined) delete a[k]; p.dataset.para = JSON.stringify(a); }
  refreshBullets(); sync(true); return true;
}
export function paraState() { if (!ed) return null; return paraAttrs(selectedParas()[0] || ed.body.firstElementChild); }
function changeLevel(d) { for (const p of selectedParas()) { const a = paraAttrs(p); a.lvl = Math.max(0, Math.min(8, (a.lvl || 0) + d)) || undefined; p.dataset.para = JSON.stringify(a); } refreshBullets(); sync(true); }
export const indentText = (d) => (ed ? (changeLevel(d), true) : false);
/** Μορφή χαρακτήρων στην επιλογή: bold/italic/underline/strike/sup/sub/color/hl/size/font/clear. */
export function applyText(cmd, value) {
  if (!ed) return false;
  { const cs = getSelection(); if (!cs.rangeCount || !ed.body.contains(cs.anchorNode)) restoreRange(); }
  const sel = getSelection(); const collapsed = !sel.rangeCount || sel.getRangeAt(0).collapsed;
  if (collapsed) { // χωρίς επιλογή: εφαρμογή στη λέξη (όπως το PowerPoint)
    const r = sel.getRangeAt(0); const n = r.startContainer;
    if (n.nodeType === 3) { const t = n.data; let a = r.startOffset; let b = a; while (a > 0 && /\S/.test(t[a - 1])) a--; while (b < t.length && /\S/.test(t[b])) b++; if (b > a) { const w = document.createRange(); w.setStart(n, a); w.setEnd(n, b); sel.removeAllRanges(); sel.addRange(w); } }
  }
  const ex = (c, v) => document.execCommand(c, false, v);
  switch (cmd) {
    case 'bold': case 'italic': case 'underline': ex(cmd); break;
    case 'strike': ex('strikeThrough'); break;
    case 'superscript': case 'subscript': ex(cmd); break;
    case 'color': ex('foreColor', SENT.color); retag('color', SENT.color, value, (el) => { el.dataset.color = value; el.style.color = resolveColor(value, S.pres.theme); }); break;
    case 'hl': ex('hiliteColor', value ? SENT.hl : 'transparent'); if (value) retag('backgroundColor', SENT.hl, value, (el) => { el.dataset.hl = value; el.style.backgroundColor = resolveColor(value, S.pres.theme); }); break;
    case 'font': ex('fontName', SENT.font); retagFont(value); break;
    case 'size': case 'sizeBy': sizeSelection(cmd === 'sizeBy' ? null : value, cmd === 'sizeBy' ? value : 0); break;
    case 'clear': ex('removeFormat'); for (const el of ed.body.querySelectorAll('span')) { delete el.dataset.sz; delete el.dataset.color; delete el.dataset.font; delete el.dataset.hl; el.removeAttribute('style'); } break;
    case 'case': caseSelection(value); break;
    case 'insert': ex('insertText', value); break;
    case 'link': ex('createLink', value); for (const a of ed.body.querySelectorAll('a[href]')) { const sp = document.createElement('span'); sp.dataset.link = a.getAttribute('href'); sp.style.textDecoration = 'underline'; sp.style.color = resolveColor('hlink', S.pres.theme); sp.dataset.color = 'hlink'; sp.append(...a.childNodes); a.replaceWith(sp); } break;
    default: return false;
  }
  sync(true); return true;
}
function retag(prop, sentinel, value, fix) {
  const target = rgbHex(sentinel === SENT.color ? 'rgb(1, 2, 3)' : 'rgb(3, 2, 1)');
  for (const el of ed.body.querySelectorAll('span, font')) {
    const v = el.tagName === 'FONT' ? el.getAttribute('color') : rgbHex(el.style[prop]);
    if (v && v.toLowerCase() === target) { if (el.tagName === 'FONT') { const sp = document.createElement('span'); sp.append(...el.childNodes); el.replaceWith(sp); fix(sp); } else fix(el); }
  }
  void value;
}
function retagFont(value) {
  for (const el of ed.body.querySelectorAll('span, font')) {
    const f = el.tagName === 'FONT' ? el.getAttribute('face') : el.style.fontFamily;
    if (f && f.replace(/["']/g, '') === SENT.font) { let sp = el; if (el.tagName === 'FONT') { sp = document.createElement('span'); sp.append(...el.childNodes); el.replaceWith(sp); } sp.dataset.font = value; sp.style.fontFamily = `"${resolveFont(value, S.pres.theme)}"`; }
  }
}
/** Μέγεθος: σταθερό (pt) ή αύξηση/μείωση κατά βήματα του Office. */
const STEPS = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
export const stepSize = (sz, d) => (d > 0 ? STEPS.find((x) => x > sz) || Math.round(sz * 1.1) : [...STEPS].reverse().find((x) => x < sz) || Math.max(1, Math.round(sz * 0.9)));
function sizeSelection(fixed, delta) {
  // σημάδι με execCommand('fontSize', 7) και μετά αντικατάσταση με ρητό μέγεθος
  const before = new Set(ed.body.querySelectorAll('font[size="7"], span'));
  document.execCommand('styleWithCSS', false, false); document.execCommand('fontSize', false, '7'); document.execCommand('styleWithCSS', false, true);
  for (const f of ed.body.querySelectorAll('font[size="7"]')) {
    const sp = document.createElement('span'); sp.append(...f.childNodes); f.replaceWith(sp);
    let cur = fixed; if (!cur) { const st = sp.firstChild ? styleFor(sp.firstChild.nodeType === 3 ? sp.firstChild : sp, sp.closest('p')) : {}; cur = stepSize(st.sz || pSize(sp.closest('p')), delta); }
    sp.dataset.sz = cur; sp.style.fontSize = `calc(var(--fs) * ${cur})`;
    for (const inner of sp.querySelectorAll('[data-sz]')) { delete inner.dataset.sz; inner.style.fontSize = ''; }
  }
  void before;
}
function pSize(p) { const a = paraAttrs(p); return levelDefaults(ed.def, a.lvl || 0).sz; }
function caseSelection(mode) {
  const s = getSelection(); if (!s.rangeCount) return; const t = s.toString(); if (!t) return;
  const out = mode === 'upper' ? t.toLocaleUpperCase('el') : mode === 'lower' ? t.toLocaleLowerCase('el') : mode === 'title' ? t.toLocaleLowerCase('el').replace(/(^|\s)(\S)/g, (m, a, b) => a + b.toLocaleUpperCase('el')) : mode === 'sentence' ? t.toLocaleLowerCase('el').replace(/(^\s*|[.!;?]\s+)(\S)/g, (m, a, b) => a + b.toLocaleUpperCase('el')) : [...t].map((c) => (c === c.toLocaleUpperCase('el') ? c.toLocaleLowerCase('el') : c.toLocaleUpperCase('el'))).join('');
  document.execCommand('insertText', false, out);
}
/** Μορφή στο σημείο του δρομέα (για την κατάσταση των κουμπιών). */
export function caretStyle() {
  if (!ed) return null; const s = getSelection(); if (!s.rangeCount) return null;
  let n = s.anchorNode; if (!n || !ed.body.contains(n)) return null; if (n.nodeType !== 3) n = n.childNodes[s.anchorOffset - 1] || n.childNodes[s.anchorOffset] || n;
  const p = (n.nodeType === 3 ? n.parentElement : n).closest('p'); if (!p) return null;
  const st = n.nodeType === 3 ? styleFor(n, p) : {}; const para = paraAttrs(p); const ld = levelDefaults(ed.def, para.lvl || 0);
  return { ...st, b: st.b ?? !!ed.def.b, sz: st.sz ?? ld.sz, font: st.font || ed.def.font || 'minor', para };
}
/** Μετά από αλλαγή ζουμ/θέματος. */
export function refreshEditor() { if (ed) place(); }
