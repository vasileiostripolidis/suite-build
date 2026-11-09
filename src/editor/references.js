// Υποσημειώσεις, παραπομπές, βιβλιογραφία, ευρετήρια, λεζάντες.
import { xslCitation, xslBibliography } from './xslstyles.js';
import { Node } from '@tiptap/core';
import { Plugin } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { esc, debounce } from './util.js';

/* ---------- Ρυθμίσεις σημειώσεων (ορίζονται από το ui) ---------- */
export const noteState = { get: () => ({}) };
export const noteCfg = () => ({ fnFmt: 'decimal', enFmt: 'lower-roman', fnStart: 1, enStart: 1, separator: 'short', ...(noteState.get() || {}) });
const ROM = (n) => { const t = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let s = ''; for (const [v, r] of t) while (n >= v) { s += r; n -= v; } return s; };
const ALPHA = (n) => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };
const SYMS = ['*', '†', '‡', '§'];
export function noteNumber(n, fmt) {
  switch (fmt) {
    case 'lower-roman': return ROM(n); case 'upper-roman': return ROM(n).toUpperCase();
    case 'lower-alpha': return ALPHA(n); case 'upper-alpha': return ALPHA(n).toUpperCase();
    case 'symbol': return SYMS[(n - 1) % 4].repeat(Math.floor((n - 1) / 4) + 1);
    default: return String(n);
  }
}

export const Footnote = Node.create({
  name: 'footnote',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      text: { default: '', parseHTML: (el) => el.getAttribute('data-text') || el.getAttribute('title') || '' },
      kind: { default: 'fn', parseHTML: (el) => el.getAttribute('data-kind') || 'fn' },
      mark: { default: null, parseHTML: (el) => el.getAttribute('data-mark') || null },
    };
  },
  parseHTML() { return [{ tag: 'sup[data-footnote]', priority: 1000 }, { tag: 'sup[data-endnote]', priority: 1000, getAttrs: () => ({ kind: 'en' }) }]; },
  renderHTML({ node }) {
    const a = node.attrs;
    return ['sup', { 'data-footnote': '', class: 'footnote-ref' + (a.kind === 'en' ? ' endnote-ref' : ''), 'data-text': a.text, title: a.text, ...(a.kind === 'en' ? { 'data-kind': 'en' } : {}), ...(a.mark ? { 'data-mark': a.mark } : {}) }];
  },
  addProseMirrorPlugins() {
    // λίστα υποσημειώσεων στο τέλος του εγγράφου
    return [new Plugin({
      props: {
        decorations(state) {
          const fn = []; const en = [];
          state.doc.descendants((n, pos) => { if (n.type.name === 'footnote') (n.attrs.kind === 'en' ? en : fn).push({ t: n.attrs.text, m: n.attrs.mark, pos }); });
          if (!fn.length && !en.length) return null;
          const cfg = noteCfg();
          const list = (arr, kind) => { let k = (kind === 'en' ? cfg.enStart : cfg.fnStart) || 1; return arr.map((x) => { const num = x.m || noteNumber(k++, kind === 'en' ? cfg.enFmt : cfg.fnFmt); return `<div class="fn-item" data-fn-pos="${x.pos}"><sup>${esc(num)}</sup> ${esc(x.t)}</div>`; }).join(''); };
          const key = JSON.stringify([fn, en, cfg]).length + '-' + fn.length + '-' + en.length + JSON.stringify(cfg);
          const w = Decoration.widget(state.doc.content.size, () => {
            const el = document.createElement('div');
            el.className = 'footnotes sep-' + (cfg.separator || 'short');
            el.contentEditable = 'false';
            el.innerHTML = (fn.length ? '<hr>' + list(fn, 'fn') : '') + (en.length ? `<div class="endnotes"><hr><div class="en-title">${esc(cfg.enTitle || 'Σημειώσεις τέλους')}</div>${list(en, 'en')}</div>` : '');
            return el;
          }, { side: 1, key: 'fn-' + key });
          return DecorationSet.create(state.doc, [w]);
        },
      },
    })];
  },
});


/* ---------- Παραπομπή & βιβλιογραφία ---------- */
export const Citation = Node.create({
  name: 'citation',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      author: { default: '', parseHTML: (el) => el.getAttribute('data-author') || '' },
      year: { default: '', parseHTML: (el) => el.getAttribute('data-year') || '' },
      title: { default: '', parseHTML: (el) => el.getAttribute('data-title') || '' },
      publisher: { default: '', parseHTML: (el) => el.getAttribute('data-publisher') || '' },
      placeholder: { default: '', parseHTML: (el) => el.getAttribute('data-placeholder') || '' },
      srcId: { default: null, parseHTML: (el) => el.getAttribute('data-src') || null },
      pages: { default: '', parseHTML: (el) => el.getAttribute('data-pages') || '' },
      noAuthor: { default: false, parseHTML: (el) => el.hasAttribute('data-no-author') },
      noYear: { default: false, parseHTML: (el) => el.hasAttribute('data-no-year') },
      noTitle: { default: false, parseHTML: (el) => el.hasAttribute('data-no-title') },
      more: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-more')); } catch { return null; } } },
    };
  },
  parseHTML() { return [{ tag: 'span[data-citation]' }]; },
  renderHTML({ node }) {
    const a = node.attrs;
    return ['span', { 'data-citation': '', 'data-author': a.author, 'data-year': a.year, 'data-title': a.title, 'data-publisher': a.publisher, 'data-placeholder': a.placeholder, ...(a.srcId ? { 'data-src': a.srcId } : {}), ...(a.pages ? { 'data-pages': a.pages } : {}), ...(a.noAuthor ? { 'data-no-author': '' } : {}), ...(a.noYear ? { 'data-no-year': '' } : {}), ...(a.noTitle ? { 'data-no-title': '' } : {}), ...(a.more ? { 'data-more': JSON.stringify(a.more) } : {}), class: 'citation' }, citationText(a)];
  },
  addNodeView() {
    return ({ node, editor }) => {
      const dom = document.createElement('span'); dom.className = 'citation'; let cur = node;
      const r = () => {
        const srcs = collectSources(editor.state.doc);
        const idx = (a) => srcs.findIndex((x) => x.author === a.author && x.title === a.title && x.year === a.year) + 1;
        dom.textContent = citationText(cur.attrs, idx(cur.attrs), idx);
      };
      r(); const u = () => r(); editor.on('update', u); editor.on('citeStyle', u);
      return { dom, update: (n) => { if (n.type !== cur.type) return false; cur = n; r(); return true; }, destroy: () => { editor.off('update', u); editor.off('citeStyle', u); }, ignoreMutation: () => true };
    };
  },
});
export const citeCfg = { style: 'apa', sources: () => [] };
/** Πλήρη στοιχεία πηγής: από τη λίστα πηγών του εγγράφου (srcId) ή από τα attrs της παραπομπής. */
export const resolveSource = (a) => ({ ...a, ...((a.srcId && citeCfg.sources().find((s) => s.id === a.srcId)) || {}) });
const names = (au) => String(au || '').split(/;|\s+(?:και|and|&)\s+/).map((x) => x.trim()).filter(Boolean);
const surnameOf = (n) => (n.includes(',') ? n.split(',')[0].trim() : n.split(' ').pop());
const surname = (a) => { const ns = names(a.author); if (!ns.length) return a.title || 'Άγνωστος'; return ns.length > 2 ? surnameOf(ns[0]) + ' κ.ά.' : ns.map(surnameOf).join(' & '); };
const NUMERIC = ['ieee', 'gb7714', 'iso690num', 'sist02'];
function oneCite(a0, n) {
  const a = resolveSource(a0);
  if (a.placeholder && !a.author && !a.title) return a.placeholder;
  const au = a.noAuthor ? '' : surname(a); const y = a.noYear ? '' : (a.year || 'χ.χ.'); const pg = a.pages ? (citeCfg.style.startsWith('mla') ? ' ' + a.pages : ', σ. ' + a.pages) : '';
  const t = a.noTitle ? '' : '';
  switch (citeCfg.style) {
    case 'mla': case 'mla8': case 'mla9': return `${au}${pg}`.trim() || a.title;
    case 'ieee': case 'gb7714': case 'iso690num': case 'sist02': return `${n || 1}${a.pages ? ', σ. ' + a.pages : ''}`;
    case 'chicago': case 'harvard': case 'turabian': return `${[au, y].filter(Boolean).join(' ')}${pg}${t}`;
    case 'gost-name': return `${[au, y].filter(Boolean).join(', ')}${pg}`;
    case 'gost-title': return `${a.title || au}, ${y}${pg}`;
    case 'iso690': return `${[au.toLocaleUpperCase('el-GR'), y].filter(Boolean).join(', ')}${pg}`;
    default: return `${[au, y].filter(Boolean).join(', ')}${pg}`;
  }
}
export const citationText = (a, n, idx) => {
  if (a.placeholder && !a.author && !a.title && !a.srcId) return `[${a.placeholder}]`;
  if (String(citeCfg.style).startsWith('xsl:')) { const srcs = [resolveSource(a), ...(a.more || []).map((m) => resolveSource(typeof m === 'string' ? { srcId: m } : m))]; const t = xslCitation(citeCfg.style, srcs, { first: true, last: true, pages: a.pages, noAuthor: a.noAuthor, noYear: a.noYear, noTitle: a.noTitle }); if (t) return t; }
  const parts = [oneCite(a, n), ...((a.more || []).map((m) => oneCite(typeof m === 'string' ? { srcId: m } : m, idx ? idx(resolveSource(typeof m === 'string' ? { srcId: m } : m)) : 0)))];
  return NUMERIC.includes(citeCfg.style) ? `[${parts.join(', ')}]` : `(${parts.join('; ')})`;
};
const TYPE_LABEL = { book: '', article: '', journal: '', web: '[Διαδικτυακό]', conference: '', report: '', thesis: '', film: '[Ταινία]', patent: '', chapter: '' };
export const bibEntry = (a0, n) => {
  const a = resolveSource(a0);
  if (a.placeholder && !a.author && !a.title) return `${a.placeholder} (κράτηση θέσης — συμπλήρωσε την πηγή)`;
  const au = a.author || 'Άγνωστος'; const y = a.year || 'χ.χ.'; const t = a.title || ''; const pb = a.publisher || ''; const city = a.city || '';
  const jr = a.journal ? `${a.journal}${a.volume ? ', ' + a.volume : ''}${a.issue ? '(' + a.issue + ')' : ''}${a.pagesRange ? ', ' + a.pagesRange : ''}` : '';
  const url = a.url ? ` ${a.url}${a.accessed ? ` (πρόσβαση ${a.accessed})` : ''}` : '';
  const ed = a.edition ? ` (${a.edition}η έκδ.)` : '';
  const where = [city, pb].filter(Boolean).join(': ');
  let out;
  switch (citeCfg.style) {
    case 'mla': case 'mla8': case 'mla9': out = `${au}. ${t ? (jr ? `«${t}». ` : `${t}. `) : ''}${jr ? jr + ', ' : ''}${pb ? pb + ', ' : ''}${y}.${url}`; break;
    case 'chicago': case 'turabian': out = `${au}. ${t ? (jr ? `«${t}». ` : `${t}. `) : ''}${jr ? jr + ' ' : ''}${where ? where + ', ' : ''}${y}.${url}`; break;
    case 'harvard': out = `${au} (${y}) ${t ? t + '.' : ''}${ed} ${jr ? jr + '.' : ''} ${where ? where + '.' : ''}${url}`; break;
    case 'ieee': out = `[${n || 1}] ${au}, ${t ? (jr ? `«${t}», ` : `${t}, `) : ''}${jr ? jr + ', ' : ''}${where ? where + ', ' : ''}${y}.${url}`; break;
    case 'gb7714': out = `[${n || 1}] ${au}. ${t}[${a.type === 'article' ? 'J' : a.type === 'web' ? 'EB/OL' : a.type === 'thesis' ? 'D' : a.type === 'conference' ? 'C' : 'M'}]. ${where ? where + ', ' : ''}${jr ? jr + ', ' : ''}${y}.${url}`; break;
    case 'gost-name': case 'gost-title': out = `${au} ${t}${ed}. — ${where ? where + ', ' : ''}${y}.${jr ? ' — ' + jr + '.' : ''}${url}`; break;
    case 'iso690': out = `${au.toLocaleUpperCase('el-GR')}. ${t}.${ed} ${where ? where + ', ' : ''}${y}.${jr ? ' ' + jr + '.' : ''}${url}`; break;
    case 'iso690num': out = `${n || 1}. ${au.toLocaleUpperCase('el-GR')}. ${t}. ${where ? where + ', ' : ''}${y}.${url}`; break;
    case 'sist02': out = `${n || 1}) ${au}. ${t}. ${where ? where + ', ' : ''}${y}, ${jr}${url}`; break;
    case 'apa6': out = `${au} (${y}). ${t}${ed}. ${jr ? jr + '. ' : ''}${where ? where + '.' : ''}${url ? ' Ανακτήθηκε από' + url : ''}`; break;
    default: out = `${au} (${y}). ${t ? t + (TYPE_LABEL[a.type] ? ' ' + TYPE_LABEL[a.type] : '') + '.' : ''}${ed} ${jr ? jr + '.' : ''} ${pb}${pb ? '.' : ''}${url}`;
  }
  return out.replace(/\s+/g, ' ').replace(/\s+([.,])/g, '$1').trim();
};
export function collectSources(doc) {
  const seen = new Map();
  const add = (a0) => {
    const a = resolveSource(a0);
    if (a.placeholder && !a.author && !a.title) { const k = 'ph|' + a.placeholder; if (!seen.has(k)) seen.set(k, a); return; }
    const k = `${a.author}|${a.year}|${a.title}`;
    if (!seen.has(k)) seen.set(k, a);
  };
  doc.descendants((n) => {
    if (n.type.name !== 'citation') return;
    add(n.attrs); (n.attrs.more || []).forEach((m) => add(typeof m === 'string' ? { srcId: m } : m));
  });
  // πηγές της λίστας «Τρέχουσα λίστα» που δεν έχουν αναφερθεί εμφανίζονται κι αυτές (όπως στο Word)
  if (citeCfg.includeUncited) citeCfg.sources().forEach((s) => add({ srcId: s.id }));
  const arr = [...seen.values()];
  return NUMERIC.includes(citeCfg.style) ? arr : arr.sort((a, b) => (a.author || a.placeholder || '').localeCompare(b.author || b.placeholder || '', 'el'));
}

function autoListNode(name, tag, title, build, extraAttrs = {}) {
  return Node.create({
    name,
    group: 'block',
    atom: true,
    selectable: true,
    addAttributes() { return { title: { default: title, parseHTML: (el) => el.getAttribute('data-title') || title }, ...extraAttrs }; },
    parseHTML() { return [{ tag: `div[${tag}]` }]; },
    renderHTML({ node }) { const ex = {}; for (const k of Object.keys(extraAttrs)) if (node.attrs[k] != null) ex['data-' + k] = typeof node.attrs[k] === 'object' ? JSON.stringify(node.attrs[k]) : node.attrs[k]; return ['div', { [tag]: '', 'data-title': node.attrs.title, ...ex, class: 'auto-list' }]; },
    addNodeView() {
      return ({ editor, node }) => {
        const dom = document.createElement('div');
        dom.className = 'auto-list';
        dom.setAttribute(tag, '');
        dom.contentEditable = 'false';
        let cur = node;
        const render = () => { dom.innerHTML = `<div class="toc-title">${esc(cur.attrs.title)}</div>` + build(editor.state.doc, editor, cur); };
        render();
        const u = debounce(render, 250);
        const t = ({ transaction }) => { if (transaction.getMeta('tocRefresh')) setTimeout(render, 150); };
        editor.on('update', u); editor.on('transaction', t); editor.on('citeStyle', u);
        return { dom, update: (n) => { if (n.type.name !== name) return false; cur = n; render(); return true; }, destroy: () => { editor.off('update', u); editor.off('transaction', t); editor.off('citeStyle', u); }, ignoreMutation: () => true };
      };
    },
  });
}
// σελίδα στην οποία βρίσκεται μια θέση του εγγράφου
export function pageOfPos(editor, pos) {
  try {
    const br = [...editor.view.dom.querySelectorAll('[data-rm-pagination] > .rm-page-break > .breaker')];
    const c = editor.view.coordsAtPos(Math.max(0, Math.min(pos, editor.state.doc.content.size))); const y = (c.top + c.bottom) / 2;
    let p = 1; for (const b of br) { if (b.getBoundingClientRect().bottom <= y + 1) p++; else break; }
    return p;
  } catch { return 1; }
}
export const Bibliography = autoListNode('bibliography', 'data-bibliography', 'Βιβλιογραφία', (doc) => {
  const s = collectSources(doc);
  if (s.length && String(citeCfg.style).startsWith('xsl:')) { const h = xslBibliography(citeCfg.style, s.map(resolveSource)); if (h) return `<div class="bib-xsl">${h}</div>`; }
  return s.length ? s.map((a, i) => `<p class="bib">${esc(bibEntry(a, i + 1))}</p>`).join('') : '<div class="toc-empty">Οι πηγές που αναφέρεις με «Εισαγωγή αναφοράς» θα εμφανίζονται εδώ.</div>';
});

/* ---------- Ευρετήριο & πίνακας πηγών ---------- */
export const IndexEntry = Node.create({
  name: 'indexEntry',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() {
    const s = (k, d = null) => ({ default: d, parseHTML: (el) => el.getAttribute('data-' + k) ?? d });
    return {
      term: { default: '', parseHTML: (el) => el.getAttribute('data-term') || '' }, kind: { default: 'index', parseHTML: (el) => el.getAttribute('data-kind') || 'index' },
      sub: s('sub'), see: s('see'), bm: s('bm'), level: { default: null, parseHTML: (el) => (el.getAttribute('data-level') ? +el.getAttribute('data-level') : null) },
      bold: { default: false, parseHTML: (el) => el.hasAttribute('data-bold') }, italic: { default: false, parseHTML: (el) => el.hasAttribute('data-italic') },
      cat: s('cat'), short: s('short'), ixType: { default: null, parseHTML: (el) => el.getAttribute('data-ix-type') || null },
    };
  },
  parseHTML() { return [{ tag: 'span[data-index-entry]' }]; },
  renderHTML({ node }) {
    const a = node.attrs; const o = { 'data-index-entry': '', 'data-term': a.term, 'data-kind': a.kind, class: 'index-entry' };
    for (const k of ['sub', 'see', 'bm', 'cat', 'short']) if (a[k]) o['data-' + k] = a[k]; if (a.ixType) o['data-ix-type'] = a.ixType;
    if (a.level) o['data-level'] = a.level; if (a.bold) o['data-bold'] = ''; if (a.italic) o['data-italic'] = '';
    return ['span', o, `{ ${a.kind === 'tc' ? 'TC' : a.kind === 'authority' ? 'TA' : 'XE'} "${a.term}${a.sub ? ':' + a.sub : ''}"${a.ixType ? ` \\f "${a.ixType}"` : ''} }`];
  },
});
function entriesWithPages(doc, editor, kind, cat = null, ixType = undefined) {
  const map = new Map(); const bms = {};
  doc.descendants((n, pos) => { if (n.type.name === 'bookmark') bms[n.attrs.name] = pos; });
  doc.descendants((n, pos) => {
    if (n.type.name === 'indexEntry' && n.attrs.kind === kind && (!cat || (n.attrs.cat || '') === cat) && (ixType === undefined || (n.attrs.ixType || null) === ixType)) {
      const key = n.attrs.term + (n.attrs.sub ? '\u0001' + n.attrs.sub : '');
      if (!map.has(key)) map.set(key, { term: n.attrs.term, sub: n.attrs.sub, pages: new Map(), see: null });
      const e = map.get(key);
      if (n.attrs.see) { e.see = n.attrs.see; return; }
      const p = pageOfPos(editor, pos); let label = String(p);
      if (n.attrs.bm && bms[n.attrs.bm] != null) { const p2 = pageOfPos(editor, bms[n.attrs.bm]); if (p2 !== p) label = `${Math.min(p, p2)}–${Math.max(p, p2)}`; }
      e.pages.set(label, { bold: n.attrs.bold, italic: n.attrs.italic });
    }
  });
  return [...map.values()].sort((a, b) => a.term.localeCompare(b.term, 'el') || (a.sub || '').localeCompare(b.sub || '', 'el'));
}
export const indexCfg = { get: () => ({}) };
const pageList = (e) => [...e.pages.entries()].sort((a, b) => parseInt(a[0], 10) - parseInt(b[0], 10)).map(([p, f]) => { let x = esc(p); if (f.bold) x = `<b>${x}</b>`; if (f.italic) x = `<i>${x}</i>`; return x; }).join(', ') + (e.see ? `${e.pages.size ? '. ' : ''}<i>Βλέπε</i> ${esc(e.see)}` : '');
export const IndexList = autoListNode('indexList', 'data-index-list', 'Ευρετήριο', (doc, editor, node) => {
  const c = { type: 'indent', cols: 2, right: false, leader: 'dots', headings: true, ...(indexCfg.get() || {}), ...(node?.attrs.cfg || {}) };
  const e = entriesWithPages(doc, editor, 'index', null, node?.attrs.filter || null);
  if (!e.length) return '<div class="toc-empty">Επίλεξε λέξεις και πάτα «Σήμανση καταχώρισης» για να εμφανιστούν εδώ.</div>';
  let last = ''; let lastMain = null; let html = `<div class="index-cols ix-${c.type}${c.right ? ' ix-right ix-lead-' + c.leader : ''}" style="column-count:${c.cols}">`;
  const line = (label, pages, sub) => (c.right ? `<div class="ix${sub ? ' ix-sub' : ''}"><span>${label}</span><span class="dots"></span><span>${pages}</span></div>` : `<div class="ix${sub ? ' ix-sub' : ''}">${label}${pages ? ', ' + pages : ''}</div>`);
  for (const x of e) {
    const L = x.term[0].toLocaleUpperCase('el'); if (L !== last && c.headings) { html += `<div class="ix-letter">${esc(L)}</div>`; last = L; }
    if (!x.sub) { html += line(esc(x.term), pageList(x)); lastMain = x.term; continue; }
    if (lastMain !== x.term) { html += line(esc(x.term), ''); lastMain = x.term; }
    html += c.type === 'runin' ? `<span class="ix-runin">; ${esc(x.sub)}, ${pageList(x)}</span>` : line(esc(x.sub), pageList(x), true);
  }
  return html + '</div>';
}, { filter: { default: null, parseHTML: (el) => el.getAttribute('data-filter') || null }, cfg: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-cfg')); } catch { return null; } } } });
export const TOA_CATS = ['Νομολογία', 'Νόμοι', 'Άλλες πηγές', 'Κανονισμοί', 'Συμβάσεις', 'Σύνταγμα', 'Κατηγορία 7', 'Κατηγορία 8', 'Κατηγορία 9', 'Κατηγορία 10', 'Κατηγορία 11', 'Κατηγορία 12', 'Κατηγορία 13', 'Κατηγορία 14', 'Κατηγορία 15', 'Κατηγορία 16'];
export const toaCfg = { cats: () => TOA_CATS };
/** Πηγές δικαίου με σελίδες: οι σύντομες παραπομπές (\s) ενώνονται με την πλήρη (\l) της ίδιας πηγής. */
export function authorities(doc, editor) {
  const byShort = new Map(); const list = new Map(); const occ = [];
  doc.descendants((n, pos) => { if (n.type.name === 'indexEntry' && n.attrs.kind === 'authority') occ.push({ a: n.attrs, pos }); });
  for (const { a } of occ) if (a.term) { const key = a.term; if (!list.has(key)) list.set(key, { term: a.term, short: a.short || null, cat: a.cat || '1', pages: new Set() }); if (a.short) byShort.set(a.short, key); }
  for (const { a, pos } of occ) {
    const key = a.term || byShort.get(a.short || '') || a.short; if (!key) continue;
    if (!list.has(key)) list.set(key, { term: key, short: a.short, cat: a.cat || '1', pages: new Set() });
    list.get(key).pages.add(pageOfPos(editor, pos));
  }
  return [...list.values()].sort((x, y) => x.term.localeCompare(y.term, 'el'));
}
export const AuthoritiesList = autoListNode('authoritiesList', 'data-authorities', 'Πίνακας πηγών', (doc, editor, node) => {
  const all = authorities(doc, editor); const cat = node?.attrs.cat || null; const passim = node?.attrs.passim !== false; const cats = toaCfg.cats();
  if (!all.length) return '<div class="toc-empty">Επίλεξε μια πηγή (π.χ. νόμο ή απόφαση) και πάτα «Σήμανση πηγής».</div>';
  const pages = (x) => { const ps = [...x.pages].sort((a, b) => a - b); return passim && ps.length >= 5 ? '<i>passim</i>' : ps.join(', '); };
  const block = (c) => { const items = all.filter((x) => String(x.cat) === String(c)); if (!items.length) return ''; return `<div class="toa-cat">${esc(cats[+c - 1] || 'Κατηγορία ' + c)}</div>` + items.map((x) => `<div class="ix toa-row"><span>${esc(x.term)}</span><span class="dots"></span><span>${pages(x)}</span></div>`).join(''); };
  return `<div class="toa ix-right ix-lead-${node?.attrs.leader || 'dots'}">${cat ? block(cat) : cats.map((_, i) => block(i + 1)).join('')}</div>`;
}, { cat: { default: null, parseHTML: (el) => el.getAttribute('data-cat') || null }, passim: { default: true, parseHTML: (el) => el.getAttribute('data-passim') !== 'false' }, leader: { default: 'dots', parseHTML: (el) => el.getAttribute('data-leader') || 'dots' } });

export function listCaptions(doc, kind) {
  const out = []; let n = 0;
  doc.descendants((node) => {
    if (node.type.name === 'paragraph' && node.attrs.caption === kind) { n++; out.push({ n, text: node.textContent }); }
  });
  return out;
}
export const CAPTION_LABEL = { figure: 'Εικόνα', table: 'Πίνακας', equation: 'Εξίσωση' };
export const TableOfFigures = autoListNode('tableOfFigures', 'data-tof', 'Πίνακας εικόνων', (doc, editor, node) => {
  const kind = node?.attrs?.label || 'figure'; const name = CAPTION_LABEL[kind] || kind;
  const c = listCaptions(doc, kind);
  return c.length ? c.map((x) => `<p class="bib">${esc(name)} ${x.n}: ${esc(x.text)}</p>`).join('') : `<div class="toc-empty">Πρόσθεσε λεζάντες «${esc(name)}» για να εμφανιστούν εδώ.</div>`;
}, { label: { default: 'figure', parseHTML: (el) => el.getAttribute('data-label') || 'figure' } });
