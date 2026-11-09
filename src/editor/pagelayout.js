// Μηχανή διάταξης σελίδων στην οθόνη (πάνω από τη σελιδοποίηση):
// • αρίθμηση σελίδων ανά ενότητα (μορφή, έναρξη), {page}/{total}/{section}/{sectionpages}
// • κεφαλίδες/υποσέλιδα ανά ενότητα με «Σύνδεση με προηγούμενο», διαφορετική πρώτη, μονές/ζυγές, κείμενο στο κέντρο, HTML
// • υποσημειώσεις στο κάτω μέρος κάθε σελίδας (με επανεκκίνηση ανά σελίδα/ενότητα)
// • ύψος/πλάτος ανά σελίδα (ενότητες με άλλο προσανατολισμό/μέγεθος), κατοπτρικά περιθώρια
// • «Αλλαγή σελίδας πριν», «Διατήρηση με επόμενη», «Διατήρηση γραμμών μαζί», κατακόρυφη στοίχιση σελίδας
// • άνισες στήλες (π.χ. «Αριστερά»/«Δεξιά») στην οθόνη
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { noteCfg, noteNumber } from './references.js';
import { layoutPageBreaks } from './layout.js';

export const layoutKey = new PluginKey('docPageLayout');
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

/* ---------- εξωτερικές ρυθμίσεις (από το UI) ---------- */
export const layoutCfg = {
  /** () => { w, h, ml, mr, mt, mb, land } της σελίδας του εγγράφου */
  dims: null,
  /** (sect) => { w, h } για μια ενότητα με δικό της μέγεθος/προσανατολισμό */
  sectDims: null,
  /** () => state.page */
  page: null,
};

/* ---------- μορφές αριθμών σελίδας ---------- */
const ROM = (n) => { const t = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let s = ''; for (const [v, r] of t) while (n >= v) { s += r; n -= v; } return s; };
const ALPHA = (n) => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };
const GR = (n) => { const u = ['', 'α', 'β', 'γ', 'δ', 'ε', 'στ', 'ζ', 'η', 'θ']; const d = ['', 'ι', 'κ', 'λ', 'μ', 'ν', 'ξ', 'ο', 'π', 'ϟ']; const h = ['', 'ρ', 'σ', 'τ', 'υ', 'φ', 'χ', 'ψ', 'ω', 'ϡ']; return n > 0 && n < 1000 ? h[Math.floor(n / 100)] + d[Math.floor(n / 10) % 10] + u[n % 10] + 'ʹ' : String(n); };
export function formatPageNumber(n, fmt) {
  switch (fmt) {
    case 'lowerRoman': case 'lower-roman': return ROM(n);
    case 'upperRoman': case 'upper-roman': return ROM(n).toUpperCase();
    case 'lowerLetter': case 'lower-alpha': return ALPHA(n);
    case 'upperLetter': case 'upper-alpha': return ALPHA(n).toUpperCase();
    case 'dash': case 'numberInDash': return `- ${n} -`;
    case 'greek': return GR(n);
    default: return String(n);
  }
}

/* ---------- μέτρηση: σελίδα κάθε σημείου ---------- */
function breakers(view) { return [...view.dom.querySelectorAll('[data-rm-pagination] > .rm-page-break > .breaker')]; }
/** Επιστρέφει τα κάτω όρια (bottom) των διαχωριστικών σελίδων σε συντεταγμένες οθόνης. */
function breakBottoms(view) { return breakers(view).map((b) => b.getBoundingClientRect().bottom); }
export function pageAtY(bottoms, y) { let p = 1; for (const b of bottoms) { if (b <= y + 1) p++; else break; } return p; }
export function pageOfPosView(view, pos, bottoms = breakBottoms(view)) {
  try { const c = view.coordsAtPos(Math.max(0, Math.min(pos, view.state.doc.content.size))); return pageAtY(bottoms, (c.top + c.bottom) / 2); } catch { return 1; }
}
function pagesTotal(view) { return Math.max(1, view.dom.querySelector('[data-rm-pagination]')?.children.length || 1); }

/* ---------- ενότητες ---------- */
function sections(doc) {
  const out = [{ from: 0, sect: null, kind: null, index: 0 }];
  doc.forEach((n, pos) => { if (n.type.name === 'pageBreak' && n.attrs.section) out.push({ from: pos + n.nodeSize, breakPos: pos, sect: n.attrs.sect || {}, kind: n.attrs.section, index: out.length }); });
  return out;
}

/* ---------- κεφαλίδες/υποσέλιδα ---------- */
const isHtml = (t) => /<[a-z][\s\S]*>/i.test(String(t || ''));
function fill(t, vars) {
  const s = String(t || ''); if (!s) return '';
  const base = isHtml(s) ? s : esc(s);
  return base.replace(/\{page\}|&#123;page&#125;/g, vars.page).replace(/\{total\}/g, vars.total).replace(/\{section\}/g, vars.section).replace(/\{sectionpages\}/g, vars.sectionPages).replace(/\{date\}/g, vars.date).replace(/\{title\}/g, esc(vars.title));
}
/** Βρίσκει την κεφαλίδα/υποσέλιδο σε ισχύ για μια ενότητα (ακολουθώντας τη «Σύνδεση με προηγούμενο»). */
function hfFor(secs, si, slot, page) {
  for (let i = si; i >= 0; i--) {
    const hf = i === 0 ? docHF(page) : secs[i].sect?.hf;
    if (hf && hf[slot] !== undefined && hf[slot] !== null) return hf[slot];
    if (i === 0) return null;
  }
  return null;
}
function docHF(page) {
  const su = page.setup || {};
  return { header: page.header, footer: page.footer, headerFirst: su.firstDiff ? (su.headerFirst || { left: '', right: '' }) : undefined, footerFirst: su.firstDiff ? (su.footerFirst || { left: '', right: '' }) : undefined, headerEven: su.oddEven ? (su.headerEven || { left: '', right: '' }) : undefined, footerEven: su.oddEven ? (su.footerEven || { left: '', right: '' }) : undefined };
}
function hfVariant(secs, si, kind, isFirst, isEven, page) {
  const su = page.setup || {}; const sect = si ? secs[si].sect || {} : {};
  const firstDiff = sect.firstDiff ?? su.firstDiff; const oddEven = su.oddEven;
  if (isFirst && firstDiff) { const v = hfFor(secs, si, kind + 'First', page); if (v) return v; return { left: '', right: '' }; }
  if (isEven && oddEven) { const v = hfFor(secs, si, kind + 'Even', page); if (v) return v; return { left: '', right: '' }; }
  return hfFor(secs, si, kind, page) || { left: '', right: '' };
}

/* ---------- υπολογισμός διάταξης ---------- */
let running = false; let lastSig = ''; let passes = 0; let lastTotal = 0;
export function invalidateLayout() { lastSig = ''; passes = 0; }
export function computeLayout(editor) {
  const view = editor.view; const st = editor.storage.PaginationPlus; if (!st || !layoutCfg.page || running) return;
  if (!view.dom.isConnected || document.body.classList.contains('read-mode') || view.dom.closest('.web-layout, .outline-view, .draft-view')) return;
  running = true;
  try {
    const page = layoutCfg.page(); const doc = view.state.doc; const total = pagesTotal(view); const bottoms = breakBottoms(view);
    const secs = sections(doc);
    for (const s of secs) s.startPage = s.index === 0 ? 1 : s.kind === 'continuous' ? pageOfPosView(view, Math.min(doc.content.size, s.from + 1), bottoms) : pageOfPosView(view, s.breakPos, bottoms) + 1;
    // ενότητα κάθε σελίδας
    const secOf = []; for (let p = 1; p <= total + 1; p++) { let si = 0; for (const s of secs) if (s.startPage <= p) si = s.index; secOf[p] = si; }
    // αριθμοί σελίδων
    const pn = page.pageNum || {}; const nums = []; const fmts = []; const secFmt = [];
    secs.forEach((s, i) => { secFmt[i] = i === 0 ? (pn.fmt || null) : (s.sect?.pgFmt !== undefined ? s.sect.pgFmt || null : secFmt[i - 1]); });
    for (let p = 1; p <= total + 1; p++) {
      const si = secOf[p]; let starting = null; for (const s of secs) if (s.index > 0 && s.startPage === p) starting = s;
      nums[p] = p === 1 ? Math.max(0, pn.start ?? 1) : nums[p - 1] + 1;
      if (starting && starting.sect?.pgStart != null) nums[p] = starting.sect.pgStart;
      fmts[p] = secFmt[si];
    }
    // υποσημειώσεις ανά σελίδα
    const cfg = noteCfg(); const fnByPage = {}; const pageMode = (cfg.fnPos || 'page') === 'page';
    document.body.classList.toggle('fn-page', pageMode);
    if (pageMode) {
      let k = cfg.fnStart || 1; let lastPage = 0; let lastSec = 0;
      doc.descendants((n, pos) => {
        if (n.type.name !== 'footnote' || n.attrs.kind === 'en') return;
        const p = pageOfPosView(view, pos, bottoms); const si = secOf[p] || 0;
        if (cfg.restart === 'page' && p !== lastPage) k = cfg.fnStart || 1;
        if (cfg.restart === 'section' && si !== lastSec) k = cfg.fnStart || 1;
        lastPage = p; lastSec = si;
        const num = n.attrs.mark || noteNumber(k++, cfg.fnFmt);
        (fnByPage[p] ||= []).push(`<div class="pg-fn-item" data-fn-pos="${pos}"><sup>${esc(num)}</sup> ${esc(n.attrs.text)}</div>`);
        // ο αριθμός της παραπομπής στο κείμενο ακολουθεί την ίδια αρίθμηση
        const dom = view.nodeDOM(pos); if (dom && dom.dataset) dom.dataset.num = num;
      });
    }
    // κεφαλίδες/υποσέλιδα για κάθε σελίδα
    const customHeader = {}; const customFooter = {}; const date = new Date().toLocaleDateString('el-GR'); const title = (page.props?.title) || '';
    const sepCls = 'sep-' + (cfg.separator || 'short');
    const secPages = (si) => { let c = 0; for (let p = 1; p <= total; p++) if (secOf[p] === si) c++; return c; };
    for (let p = 1; p <= total + 1; p++) {
      const si = secOf[p]; const isFirst = p === secs[si].startPage; const isEven = nums[p] % 2 === 0;
      const vars = { page: esc(formatPageNumber(nums[p], fmts[p])), total: String(total), section: String(si + 1), sectionPages: String(secPages(si)), date, title };
      const h = hfVariant(secs, si, 'header', isFirst, isEven, page); const f = hfVariant(secs, si, 'footer', isFirst, isEven, page);
      customHeader[p] = { headerLeft: fill(h.left, vars), headerRight: fill(h.right, vars), headerCenter: fill(h.center, vars) };
      const fn = fnByPage[p]; const cont = '';
      customFooter[p] = { footerLeft: fill(f.left, vars), footerRight: fill(f.right, vars), footerCenter: fill(f.center, vars), footerTop: fn ? `<div class="pg-fns ${sepCls}" style="font-size:${cfg.textSize || 9}pt"><hr>${fn.join('')}${cont}</div>` : '' };
    }
    // διαστάσεις ανά σελίδα
    const D = layoutCfg.dims(); const dimsOf = (si) => (si && layoutCfg.sectDims ? layoutCfg.sectDims(secs[si].sect) : null) || { w: D.w, h: D.h };
    const heights = []; const widths = []; for (let p = 1; p <= total + 1; p++) { const d = dimsOf(secOf[p]); heights[p] = d.h; widths[p] = d.w; }
    const varying = heights.some((h, i) => i && h !== D.h) || widths.some((w, i) => i && w !== D.w);
    const sig = JSON.stringify([customHeader, customFooter, varying ? heights : 0, varying ? widths : 0]);
    st.pageHeightOf = varying ? (p) => heights[p] || D.h : null;
    st.pageWidthOf = varying ? (p) => widths[p] || D.w : null;
    st.headerLeft = ''; st.headerRight = ''; st.footerLeft = ''; st.footerRight = '';
    layoutState.secOf = secOf; layoutState.secs = secs; layoutState.widths = widths; layoutState.nums = nums; layoutState.fmts = fmts; layoutState.total = total;
    if (sig !== lastSig && passes < 6) {
      lastSig = sig; passes++;
      st.customHeader = customHeader; st.customFooter = customFooter; st.layoutVersion = (st.layoutVersion || 0) + 1;
      view.dispatch(view.state.tr.setMeta('paginationRefresh', true).setMeta('addToHistory', false).setMeta('preventTrack', true));
      schedule(editor, 60, true);
    } else passes = 0;
    applyGeometry(editor, D, secOf, widths);
    // κατοπτρικά περιθώρια: μετατόπιση του κειμένου στις ζυγές σελίδες (χωρίς αλλαγή της ροής)
    const su = page.setup || {}; const dx = (su.multi === 'mirror' || su.multi === 'book') ? D.mr - D.ml : 0; const shifts = [];
    if (dx) doc.forEach((n, pos) => { const p = pageOfPosView(view, pos + 1, bottoms); if (nums[p] % 2 === 0 || (p % 2 === 0 && nums[p] == null)) shifts.push(pos); });
    const sk = JSON.stringify([dx, shifts]);
    if (sk !== layoutState.shiftKey) { layoutState.shiftKey = sk; layoutState.shift = { dx, at: new Set(shifts) }; view.dispatch(view.state.tr.setMeta('pageLayoutRebuild', true).setMeta('addToHistory', false).setMeta('preventTrack', true)); }
    layoutState.maxW = Math.max(D.w, ...widths.filter(Boolean));
    layoutSpacers(editor);
    widowControl(editor);
  } finally { running = false; }
}
export const layoutState = { widow: [], widowKey: '[]', widowPasses: 0, secOf: [], secs: [], widths: [], nums: [], fmts: [], total: 1, shift: null, shiftKey: '', maxW: 0, colStyles: {}, colKey: '' };

/* ---------- γεωμετρία: κατοπτρικά, πλάτος ενοτήτων, φύλλα ---------- */
function applyGeometry(editor, D, secOf, widths) {
  const view = editor.view; const page = layoutCfg.page(); const su = page.setup || {};
  let style = document.getElementById('docLayoutStyle'); if (!style) { style = document.createElement('style'); style.id = 'docLayoutStyle'; document.head.appendChild(style); }
  let css = '';
  // κατοπτρικά περιθώρια / βιβλιοδεσία εξωτερικά: στις ζυγές σελίδες το κείμενο μετατοπίζεται
  const mirror = su.multi === 'mirror' || su.multi === 'book'; const dx = mirror ? (D.mr - D.ml) : 0;
  if (dx) {
    for (let p = 2; p <= widths.length; p += 2) css += `.ProseMirror .rm-page-header-${p} .rm-page-header-content, .ProseMirror .rm-page-footer-${p} .rm-page-footer-content { transform: translateX(${dx}px); }\n`;
  }
  style.textContent = css;
  // φύλλα σελίδων με διαφορετικό πλάτος (επέκταση δεξιά ή μάσκα)
  const host = view.dom; const par = host.parentElement; let layer = par?.querySelector(':scope > .doc-sheets');
  const needs = widths.some((w, i) => i && w && w !== D.w);
  if (!needs) { layer?.remove(); return; }
  if (!layer) { layer = document.createElement('div'); layer.className = 'doc-sheets'; par.insertBefore(layer, host); }
  layer.style.left = host.offsetLeft + 'px'; layer.style.top = host.offsetTop + 'px'; layer.style.width = host.offsetWidth + 'px'; layer.style.height = host.offsetHeight + 'px';
  const hr = host.getBoundingClientRect(); const scale = hr.width / (host.offsetWidth || 1) || 1; let html = ''; let top = 0;
  const brs = breakers(view);
  for (let p = 1; p <= brs.length; p++) {
    const br = brs[p - 1]; const fr = br.querySelector('.rm-page-footer')?.getBoundingClientRect(); const bottom = fr ? (fr.bottom - hr.top) / scale : host.offsetHeight;
    const w = widths[p] || D.w;
    if (w > D.w) html += `<div class="sheet-ext" style="top:${top}px;height:${Math.max(0, bottom - top)}px;left:${D.w}px;width:${w - D.w}px"></div>`;
    if (w < D.w) html += `<div class="sheet-mask" style="top:${top}px;height:${Math.max(0, bottom - top)}px;left:${w}px;width:${D.w - w}px"></div>`;
    const g = br.querySelector('.rm-pagination-gap')?.getBoundingClientRect(); top = g && g.height ? (g.bottom - hr.top) / scale : bottom;
  }
  if (layer.innerHTML !== html) layer.innerHTML = html;
}

/* ---------- διαστήματα: αλλαγή σελίδας πριν / διατήρηση με επόμενη / κατακόρυφη στοίχιση ---------- */
function nextBreakTop(view, y) { for (const b of breakers(view)) { const r = b.getBoundingClientRect(); if (r.top >= y - 0.5) return r; } return null; }
function layoutSpacers(editor) {
  const view = editor.view; const spacers = [...view.dom.querySelectorAll('.pl-spacer')]; if (!spacers.length) return;
  const hr = view.dom.getBoundingClientRect(); const scale = hr.width / (view.dom.offsetWidth || 1) || 1;
  for (const sp of spacers) {
    const before = parseFloat(sp.style.height || '0'); sp.style.height = '0px';
    const block = sp.nextElementSibling; if (!block) continue;
    const top = sp.getBoundingClientRect().top; const kind = sp.dataset.kind; let h = 0;
    const brk = nextBreakTop(view, top);
    if (brk) {
      const toBreak = (brk.top - top) / scale;
      // ήδη στην κορυφή σελίδας; (ακριβώς μετά από διαχωριστικό ή στην πρώτη σελίδα χωρίς τίποτα πάνω)
      const prevBr = [...breakers(view)].reverse().find((b) => b.getBoundingClientRect().bottom <= top + 1);
      const atTop = prevBr ? (top - prevBr.getBoundingClientRect().bottom) / scale < 4 : (top - hr.top) / scale < 120 && !block.previousElementSibling?.matches?.('p, h1, h2, h3, h4, h5, h6, ul, ol, table, .tableWrapper');
      if (kind === 'before' && !atTop) h = toBreak + 0.5;
      if ((kind === 'keep' || kind === 'lines') && !atTop) {
        const br = block.getBoundingClientRect();
        let need = br.height / scale;
        if (kind === 'keep') { const nx = block.nextElementSibling; if (nx && !nx.classList.contains('pl-spacer')) { const lh = parseFloat(getComputedStyle(nx).lineHeight) || 20; need += Math.min(nx.getBoundingClientRect().height / scale, lh) + (parseFloat(getComputedStyle(nx).marginTop) || 0); } }
        if (need > toBreak && need < (brk.top - hr.top) / scale) h = toBreak + 0.5;
      }
      if (kind === 'valign') {
        const centerOrBottom = sp.dataset.v; // υπολογίζεται από το ύψος του περιεχομένου μέχρι το επόμενο διαχωριστικό
        let last = block; let n = block; while (n && n.getBoundingClientRect().bottom <= brk.top + 1) { last = n; n = n.nextElementSibling; if (n?.classList.contains('pl-spacer') || n?.dataset?.rmPagination) break; }
        const used = (last.getBoundingClientRect().bottom - top) / scale; const free = Math.max(0, toBreak - used - 2);
        h = centerOrBottom === 'bottom' ? free : free / 2;
      }
    }
    sp.style.height = h + 'px';
    if (Math.abs(before - h) > 1) { /* η σελιδοποίηση θα ξαναμετρήσει μόνη της */ }
  }
}

/* ---------- έλεγχος χήρων/ορφανών γραμμών (όπως το Word, ενεργός από προεπιλογή) ---------- */
function linesOf(el) {
  const r = document.createRange(); r.selectNodeContents(el); const out = [];
  for (const x of r.getClientRects()) { if (x.width < 0.5 || x.height < 2) continue; const l = out.find((o) => Math.abs(o.top - x.top) < 3); if (l) { l.bottom = Math.max(l.bottom, x.bottom); l.left = Math.min(l.left, x.left); } else out.push({ top: x.top, bottom: x.bottom, left: x.left, h: x.height }); }
  return out.sort((a, b) => a.top - b.top);
}
function widowControl(editor) {
  const view = editor.view; const hr = view.dom.getBoundingClientRect(); const scale = hr.width / (view.dom.offsetWidth || 1) || 1;
  const brs = breakers(view).map((b) => b.getBoundingClientRect()); if (!brs.length) { if (layoutState.widow.length) { layoutState.widow = []; layoutState.widowKey = '[]'; view.dispatch(view.state.tr.setMeta('pageLayoutRebuild', true).setMeta('addToHistory', false).setMeta('preventTrack', true)); } return; }
  const nextBr = (y) => brs.find((b) => b.top >= y - 0.5);
  // 1) ύψη των υπαρχόντων διαστημάτων, με τη σειρά
  for (const sp of view.dom.querySelectorAll('.pl-widow')) {
    let top;
    if (sp.dataset.kind === 'wid') { sp.style.display = 'none'; try { top = view.coordsAtPos(+sp.dataset.pos).top; } catch { top = 0; } sp.style.display = 'inline-block'; }
    else { sp.style.height = '0px'; top = sp.getBoundingClientRect().top; }
    const b = nextBr(top);
    const lh = parseFloat(getComputedStyle(sp.parentElement).lineHeight) || 20;
    const gap = b ? (b.top - top) / scale : Infinity;
    sp.dataset.ok = gap < lh * (sp.dataset.kind === 'orph' ? 2.2 : 1.6) ? '1' : '';
    sp.style.height = sp.dataset.ok ? gap + 0.5 + 'px' : '0px';
  }
  // 2) έλεγχος κάθε παραγράφου πρώτου επιπέδου
  const want = [];
  for (const el of view.dom.children) {
    if (!/^(P|H[1-6])$/.test(el.tagName) || el.hasAttribute('data-no-widow') || el.hasAttribute('data-keep-lines')) continue;
    let pos; try { pos = view.posAtDOM(el, 0) - 1; } catch { continue; } if (pos < 0) continue;
    const prevSp = el.previousElementSibling?.classList.contains('pl-widow') ? el.previousElementSibling : null;
    const inSp = el.querySelector('.pl-widow');
    if (prevSp?.dataset.ok) { want.push({ pos, kind: 'orph' }); continue; }
    if (inSp?.dataset.ok) { const lines = linesOf(el); const spr = inSp.getBoundingClientRect(); const after2 = lines.filter((l) => l.top >= spr.bottom - 1).length; if (after2 === 2) { want.push({ pos: +inSp.dataset.pos, kind: 'wid' }); continue; } }
    const lines = linesOf(el); if (lines.length < 2) continue;
    const b = nextBr(lines[0].top); if (!b) continue;
    const a = lines.filter((l) => l.bottom <= b.top + 1).length; const rest = lines.length - a;
    if (a < 1 || rest < 1) continue;
    if (a === 1) { want.push({ pos, kind: 'orph' }); continue; }
    if (rest === 1 && lines.length >= 3) {
      const L = lines[a - 1]; const hit = view.posAtCoords({ left: L.left + 1, top: (L.top + L.bottom) / 2 });
      if (hit && hit.pos > pos + 1) want.push({ pos: hit.pos, kind: 'wid' });
    }
  }
  const key = JSON.stringify(want);
  if (key !== layoutState.widowKey && layoutState.widowPasses < 8) {
    layoutState.widowPasses++; layoutState.widow = want; layoutState.widowKey = key;
    view.dispatch(view.state.tr.setMeta('pageLayoutRebuild', true).setMeta('addToHistory', false).setMeta('preventTrack', true));
    schedule(editor, 40, true);
  } else if (key === layoutState.widowKey) layoutState.widowPasses = 0;
}

/* ---------- προγραμματισμός ---------- */
let timer = null;
export function schedule(editor, ms = 140, internal = false) { if (!internal) { passes = 0; layoutState.widowPasses = 0; } clearTimeout(timer); timer = setTimeout(() => requestAnimationFrame(() => computeLayout(editor)), ms); }

/* ---------- άνισες στήλες ---------- */
export function unequalColumns(view) {
  const styles = {};
  view.state.doc.descendants((node, pos) => {
    if (node.type.name !== 'columns') return true;
    const ws = (node.attrs.colWidths || []).map(Number).filter((x) => x > 0); if (ws.length < 2) return false;
    const el = view.nodeDOM(pos); if (!el) return false;
    const n = ws.length; const sum = ws.reduce((a, b) => a + b, 0); const W = el.clientWidth; const gap = parseFloat(getComputedStyle(el).columnGap) || 0;
    const colW = (W - gap * (n - 1)) / n; const want = ws.map((w) => (w / sum) * (W - gap * (n - 1)));
    let off = 0; const starts = want.map((w) => { const st = off; off += w + gap; return st; });
    const left0 = el.getBoundingClientRect().left; const sc = el.getBoundingClientRect().width / (el.offsetWidth || 1) || 1;
    node.forEach((ch, o) => {
      const cp = pos + 1 + o; const dom = view.nodeDOM(cp); if (!dom?.getBoundingClientRect) return;
      const applied = parseFloat(dom.style.marginLeft) || 0; // από προηγούμενη διακόσμηση
      const x = (dom.getBoundingClientRect().left - left0) / sc - applied;
      const ci = Math.max(0, Math.min(n - 1, Math.round(x / (colW + gap))));
      styles[cp] = `margin-left:${(starts[ci] - ci * (colW + gap)).toFixed(1)}px;width:${want[ci].toFixed(1)}px`;
    });
    return false;
  });
  const key = JSON.stringify(styles);
  if (key !== layoutState.colKey) { layoutState.colKey = key; layoutState.colStyles = styles; view.dispatch(view.state.tr.setMeta('pageLayoutRebuild', true).setMeta('addToHistory', false).setMeta('preventTrack', true)); }
}

export const PageLayout = Extension.create({
  name: 'pageLayout',
  addProseMirrorPlugins() {
    const editor = this.editor;
    const build = (doc) => {
      const decos = []; const page = layoutCfg.page?.() || {}; const su = page.setup || {}; let k = 0; let prevSect = null;
      doc.forEach((n, pos, i) => {
        const a = n.attrs || {};
        const kind = a.pageBreakBefore ? 'before' : a.keepNext ? 'keep' : a.keepLines ? 'lines' : null;
        if (kind) decos.push(Decoration.widget(pos, () => { const d = document.createElement('div'); d.className = 'pl-spacer'; d.dataset.kind = kind; d.contentEditable = 'false'; return d; }, { side: -1, key: 'pl-' + kind + '-' + (k++), ignoreSelection: true }));
        const va = i === 0 ? su.vAlign : (prevSect && prevSect.vAlign) || null; prevSect = null;
        if (n.type.name === 'pageBreak' && n.attrs.section) { const v = (n.attrs.sect || {}).vAlign ?? su.vAlign; prevSect = v && n.attrs.section !== 'continuous' ? { vAlign: v } : null; return; }
        if (va && va !== 'top') decos.push(Decoration.widget(pos, () => { const d = document.createElement('div'); d.className = 'pl-spacer'; d.dataset.kind = 'valign'; d.dataset.v = va; d.contentEditable = 'false'; return d; }, { side: -1, key: 'pl-valign-' + va + '-' + i, ignoreSelection: true }));
      });
      // ενότητες με διαφορετικό πλάτος σελίδας: το κείμενο απλώνεται/στενεύει
      const D = layoutCfg.dims?.(); if (D && layoutCfg.sectDims) {
        let cur = null;
        doc.forEach((n, pos) => {
          if (n.type.name === 'pageBreak' && n.attrs.section) { const d = layoutCfg.sectDims(n.attrs.sect || {}); cur = d && d.w !== D.w ? d.w - D.w : null; return; }
          if (cur) decos.push(Decoration.node(pos, pos + n.nodeSize, { style: `margin-right:${-cur}px`, class: 'sect-wide' }));
        });
      }
      for (const w of layoutState.widow || []) {
        if (w.pos < 0 || w.pos > doc.content.size) continue;
        decos.push(Decoration.widget(w.pos, () => { const d = document.createElement(w.kind === 'orph' ? 'div' : 'span'); d.className = 'pl-widow'; d.dataset.kind = w.kind; d.dataset.pos = w.pos; d.contentEditable = 'false'; d.style.cssText = w.kind === 'orph' ? 'display:block;height:0' : 'display:inline-block;width:100%;height:0;vertical-align:top;text-indent:0'; return d; }, { side: -1, key: 'plw-' + w.kind + '-' + w.pos, ignoreSelection: true }));
      }
      for (const [cp, st] of Object.entries(layoutState.colStyles || {})) { const n = doc.nodeAt(+cp); if (n) decos.push(Decoration.node(+cp, +cp + n.nodeSize, { style: st })); }
      const sh = layoutState.shift; if (sh?.dx) doc.forEach((n, pos) => { if (sh.at.has(pos)) decos.push(Decoration.node(pos, pos + n.nodeSize, { style: `transform:translateX(${sh.dx}px)` })); });
      return DecorationSet.create(doc, decos);
    };
    return [new Plugin({
      key: layoutKey,
      state: {
        init: (_, s) => build(s.doc),
        apply: (tr, old, _o, s) => (tr.docChanged || tr.getMeta('pageLayoutRebuild') ? build(s.doc) : old.map(tr.mapping, tr.doc)),
      },
      props: { decorations(s) { return layoutKey.getState(s); } },
      view: () => ({
        update: (view, prev) => {
          const t = pagesTotal(view); if (prev.doc !== view.state.doc || t !== lastTotal) { lastTotal = t; schedule(editor); if (prev.doc !== view.state.doc) layoutPageBreaks(editor); }
          if (view.dom.querySelector('[data-widths]') || layoutState.colKey) requestAnimationFrame(() => unequalColumns(view));
        },
      }),
    })];
  },
  onCreate() { schedule(this.editor, 300); window.addEventListener('resize', () => schedule(this.editor)); },
});

/* ---------- εκτύπωση όπως στην οθόνη ---------- */
/** Φτιάχνει, για την εκτύπωση, ένα αντίγραφο ανά σελίδα της οθόνης (μόνο τα μπλοκ της σελίδας) και ενεργοποιεί
 *  την εκτύπωση «όπως στην οθόνη». Επιστρέφει συνάρτηση επαναφοράς. */
export function printWysiwyg(editor) {
  const D = layoutCfg.dims?.(); if (!D) return null;
  const view = editor.view; const ed = view.dom; const er = ed.getBoundingClientRect(); const scale = er.width / (ed.offsetWidth || 1) || 1;
  const Y = (y) => (y - er.top) / scale;
  const brs = breakers(view); const pages = [];
  for (let p = 1; p <= brs.length; p++) {
    const br = brs[p - 1]; const prev = brs[p - 2];
    const top = p === 1 ? 0 : Y(prev.querySelector('.rm-pagination-gap').getBoundingClientRect().bottom);
    const fb = br.querySelector('.rm-page-footer')?.getBoundingClientRect(); const bottom = fb ? Y(fb.bottom) : ed.offsetHeight;
    pages.push({ top, bottom, w: layoutState.widths?.[p] || D.w, h: (bottom - top) });
  }
  // θέσεις των μπλοκ πρώτου επιπέδου
  const blocks = [...ed.children].filter((c) => !c.matches('[data-rm-pagination], .rm-first-page-header, .ProseMirror-widget.footnotes ~ *'));
  const boxes = blocks.map((c) => { const r = c.getBoundingClientRect(); const cs = getComputedStyle(c); return { el: c, top: Y(r.top), bottom: Y(r.bottom), mt: parseFloat(cs.marginTop) || 0 }; });
  const padTop = parseFloat(getComputedStyle(ed).paddingTop) || 0;
  const host = document.createElement('div'); host.id = 'printPages';
  const sizes = new Map(); const mmOf = (px) => (px * 25.4) / 96;
  // ακριβές μέγεθος χαρτιού (από twips) για τις σελίδες με το μέγεθος του εγγράφου
  const paper = (w, h) => { if (Math.abs(w - D.w) < 1 && Math.abs(h - D.h) < 1 && D.wTw) { const a = (D.land ? D.hTw : D.wTw) / 56.6929; const b = (D.land ? D.wTw : D.hTw) / 56.6929; return [a, b]; } return [mmOf(w), mmOf(h)]; };
  pages.forEach((pg, i) => {
    const hPx = (layoutCfg.pageHeightOf?.(i + 1)) || (i === 0 ? pg.bottom : pg.bottom - pg.top);
    const [wm, hm] = paper(pg.w, Math.round(hPx)); const key = `p${Math.round(wm * 10)}x${Math.round(hm * 10)}`; sizes.set(key, [wm, hm]);
    const box = document.createElement('div'); box.className = 'pp'; box.style.cssText = `width:${wm.toFixed(3)}mm;height:${(hm - 0.05).toFixed(3)}mm`;
    const clone = ed.cloneNode(false); clone.removeAttribute('contenteditable'); clone.setAttribute('spellcheck', 'false'); clone.classList.remove('ProseMirror-focused'); clone.style.position = 'absolute'; clone.style.left = '0'; clone.style.top = (-pg.top) + 'px'; clone.style.margin = '0'; clone.style.minHeight = '0';
    // τα αιωρούμενα στοιχεία της σελιδοποίησης (κρατούν τις θέσεις των γραμμών)
    for (const c of ed.children) if (c.matches('[data-rm-pagination], .rm-first-page-header')) clone.appendChild(c.cloneNode(true));
    const keep = boxes.filter((b) => b.bottom > pg.top - 1 && b.top < pg.bottom + 1);
    if (keep.length) {
      const first = keep[0]; const sp = document.createElement('div'); sp.style.height = Math.max(0, first.top - first.mt - padTop) + 'px'; sp.style.margin = '0'; sp.className = 'pp-spacer'; clone.appendChild(sp);
      for (const b of keep) clone.appendChild(b.el.cloneNode(true));
    }
    // οι καμβάδες δεν αντιγράφονται: εικόνα στη θέση τους
    const srcC = keep.flatMap((b) => [...b.el.querySelectorAll('canvas')]); const dstC = [...clone.querySelectorAll('.pp-spacer ~ * canvas')];
    srcC.forEach((c, k) => { const d = dstC[k]; if (!d) return; try { const im = document.createElement('img'); im.src = c.toDataURL(); im.style.cssText = c.style.cssText; im.width = c.width; im.height = c.height; d.replaceWith(im); } catch { /* */ } });
    box.appendChild(clone); const wrap = document.createElement('div'); wrap.className = 'ppw'; wrap.style.page = key; wrap.appendChild(box); host.appendChild(wrap); box._want = keep[0]?.top ?? null;
  });
  document.body.appendChild(host);
  // διόρθωση: η πρώτη γραμμή κάθε αντιγράφου στη θέση που έχει στην οθόνη
  host.style.cssText = 'display:block;position:absolute;left:-100000px;top:0;visibility:hidden';
  for (const box of host.querySelectorAll('.pp')) {
    const sp = box.querySelector('.pp-spacer'); const blk = sp?.nextElementSibling; if (!sp || !blk || box._want == null) continue;
    const cl = box.firstElementChild; const got = blk.getBoundingClientRect().top - cl.getBoundingClientRect().top;
    const d = box._want - got; if (Math.abs(d) > 0.3) sp.style.height = Math.max(0, parseFloat(sp.style.height) + d) + 'px';
  }
  host.style.cssText = '';
  let st = document.getElementById('printWys'); if (!st) { st = document.createElement('style'); st.id = 'printWys'; }
  document.head.appendChild(st);
  const noBoxes = ['top-left-corner', 'top-left', 'top-center', 'top-right', 'top-right-corner', 'bottom-left-corner', 'bottom-left', 'bottom-center', 'bottom-right', 'bottom-right-corner', 'left-top', 'left-middle', 'left-bottom', 'right-top', 'right-middle', 'right-bottom'].map((b) => `@${b} { content: none; }`).join(' ');
  const first = [...sizes.values()][0] || [mmOf(D.w), mmOf(D.h)];
  st.textContent = `@media print { @page { size: ${first[0].toFixed(3)}mm ${first[1].toFixed(3)}mm; margin: 0; ${noBoxes} } @page :left { margin: 0; ${noBoxes} } @page :first { margin: 0; ${noBoxes} } ${[...sizes].map(([k, [w, h]]) => `@page ${k} { size: ${w.toFixed(3)}mm ${h.toFixed(3)}mm; margin: 0; ${noBoxes} }`).join(' ')} }`;
  document.body.classList.add('print-wys');
  return () => { document.body.classList.remove('print-wys'); st.textContent = ''; host.remove(); };
}
