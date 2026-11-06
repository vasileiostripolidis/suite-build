// Γραφίδα — περισσότερες δυνατότητες τύπου επεξεργαστή κειμένου:
// εξισώσεις, πλαίσια κειμένου, αρχίγραμμα, σκίαση/περιγράμματα παραγράφου, στυλ υπογράμμισης, εφέ κειμένου,
// παραπομπές & βιβλιογραφία, λεζάντες, σελιδοδείκτες, αλλαγή στήλης, στυλ λιστών.
import { Extension, Mark, Node, mergeAttributes } from '@tiptap/core';
import { Plugin as PMPlugin } from '@tiptap/pm/state';

const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/* ---------- Επιπλέον ιδιότητες χαρακτήρων (μέσα στο textStyle) ---------- */
export const CharFormat = Extension.create({
  name: 'charFormat',
  addGlobalAttributes() {
    return [{
      types: ['textStyle'],
      attributes: {
        letterSpacing: {
          default: null,
          parseHTML: (el) => el.style.letterSpacing || null,
          renderHTML: (a) => (a.letterSpacing ? { style: `letter-spacing:${a.letterSpacing}` } : {}),
        },
        textTransform: {
          default: null,
          parseHTML: (el) => el.style.textTransform || null,
          renderHTML: (a) => (a.textTransform ? { style: `text-transform:${a.textTransform}` } : {}),
        },
        fontVariant: {
          default: null,
          parseHTML: (el) => el.style.fontVariant || el.style.fontVariantCaps || null,
          renderHTML: (a) => (a.fontVariant ? { style: `font-variant:${a.fontVariant}` } : {}),
        },
        textEffect: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-effect'),
          renderHTML: (a) => (a.textEffect ? { 'data-effect': a.textEffect, class: 'fx-' + a.textEffect } : {}),
        },
        underlineStyle: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-underline'),
          renderHTML: (a) => (a.underlineStyle ? { 'data-underline': a.underlineStyle, style: `text-decoration-line:underline;text-decoration-style:${a.underlineStyle === 'thick' ? 'solid' : a.underlineStyle};${a.underlineStyle === 'thick' ? 'text-decoration-thickness:2.5px;' : ''}` } : {}),
        },
        doubleStrike: {
          default: null,
          parseHTML: (el) => (el.getAttribute('data-dstrike') ? true : null),
          renderHTML: (a) => (a.doubleStrike ? { 'data-dstrike': '1', style: 'text-decoration-line:line-through;text-decoration-style:double' } : {}),
        },
        hidden: {
          default: null,
          parseHTML: (el) => (el.getAttribute('data-hidden') ? true : null),
          renderHTML: (a) => (a.hidden ? { 'data-hidden': '1', class: 'hidden-text' } : {}),
        },
      },
    }];
  },
});

/* ---------- Παράγραφος: σκίαση, περιγράμματα, αρχίγραμμα, εσοχή πρώτης γραμμής, δεξιά εσοχή, λεζάντα ---------- */
export const ParagraphExtra = Extension.create({
  name: 'paragraphExtra',
  addGlobalAttributes() {
    return [{
      types: ['paragraph', 'heading'],
      attributes: {
        shading: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-shading'),
          renderHTML: (a) => (a.shading ? { 'data-shading': a.shading, style: `background-color:${a.shading};padding:2pt 4pt` } : {}),
        },
        border: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-border'),
          renderHTML: (a) => (a.border ? { 'data-border': a.border, class: 'pb-' + a.border } : {}),
        },
        dropCap: {
          default: false,
          parseHTML: (el) => el.hasAttribute('data-dropcap'),
          renderHTML: (a) => (a.dropCap ? { 'data-dropcap': '', class: 'drop-cap' } : {}),
        },
        firstLine: {
          default: null,
          parseHTML: (el) => (el.style.textIndent ? parseFloat(el.style.textIndent) : null),
          renderHTML: (a) => (a.firstLine ? { style: `text-indent:${a.firstLine}pt` } : {}),
        },
        indentRight: {
          default: null,
          parseHTML: (el) => (el.style.marginRight ? parseFloat(el.style.marginRight) : null),
          renderHTML: (a) => (a.indentRight ? { style: `margin-right:${a.indentRight}pt` } : {}),
        },
        caption: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-caption'),
          renderHTML: (a) => (a.caption ? { 'data-caption': a.caption, class: 'caption caption-' + a.caption } : {}),
        },
        pstyle: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-pstyle'),
          renderHTML: (a) => (a.pstyle ? { 'data-pstyle': a.pstyle, class: 'ps-' + a.pstyle } : {}),
        },
      },
    }, {
      types: ['orderedList'],
      attributes: {
        numStyle: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-num') || (['a', 'A', 'i', 'I'].includes(el.getAttribute('type')) ? el.getAttribute('type') : null),
          renderHTML: (a) => (a.numStyle ? { 'data-num': a.numStyle } : {}),
        },
      },
    }, {
      types: ['bulletList'],
      attributes: {
        listStyle: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-list-style'),
          renderHTML: (a) => (a.listStyle ? { 'data-list-style': a.listStyle } : {}),
        },
      },
    }];
  },
});

/* ---------- Εξίσωση (LaTeX → MathML, εμφάνιση με τις μαθηματικές γραμματοσειρές του συστήματος) ---------- */
let temml = null;
async function loadTemml() { if (!temml) temml = (await import('temml')).default; return temml; }
export const Equation = Node.create({
  name: 'equation',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() { return { latex: { default: 'x^2', parseHTML: (el) => el.getAttribute('data-latex') || '' } }; },
  parseHTML() { return [{ tag: 'span[data-latex]', priority: 1000 }]; },
  renderHTML({ HTMLAttributes }) { return ['span', { 'data-latex': HTMLAttributes.latex, class: 'equation' }, HTMLAttributes.latex]; },
  addNodeView() {
    return ({ node, editor, getPos }) => {
      const dom = document.createElement('span');
      dom.className = 'equation';
      dom.contentEditable = 'false';
      dom.title = 'Διπλό κλικ για επεξεργασία';
      const render = (latex) => {
        loadTemml().then((t) => {
          try { dom.innerHTML = t.renderToString(latex, { displayMode: false, throwOnError: false }); } catch { dom.textContent = latex; }
        });
      };
      render(node.attrs.latex);
      dom.addEventListener('dblclick', () => editor.emit('editEquation', { pos: getPos(), latex: node.attrs.latex }));
      return {
        dom,
        update(n) { if (n.type.name !== 'equation') return false; render(n.attrs.latex); return true; },
        ignoreMutation: () => true,
      };
    };
  },
});
export function latexToText(latex) {
  // απλή γραμμική μορφή για εξαγωγή
  return String(latex).replace(/\\frac\{([^}]*)\}\{([^}]*)\}/g, '($1)/($2)').replace(/\\sqrt\{([^}]*)\}/g, '√($1)')
    .replace(/\^\{([^}]*)\}/g, '^($1)').replace(/_\{([^}]*)\}/g, '_($1)').replace(/\\(alpha|beta|gamma|delta|pi|sigma|theta|lambda|mu|omega|Omega|Delta|Sigma)/g, (m, g) => ({ alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', pi: 'π', sigma: 'σ', theta: 'θ', lambda: 'λ', mu: 'μ', omega: 'ω', Omega: 'Ω', Delta: 'Δ', Sigma: 'Σ' }[g]))
    .replace(/\\(cdot|times)/g, '·').replace(/\\pm/g, '±').replace(/\\infty/g, '∞').replace(/\\leq/g, '≤').replace(/\\geq/g, '≥').replace(/\\neq/g, '≠').replace(/\\sum/g, '∑').replace(/\\int/g, '∫').replace(/[{}\\]/g, '');
}

/* ---------- Πλαίσιο κειμένου ---------- */
export const TextBox = Node.create({
  name: 'textBox',
  group: 'block',
  content: 'block+',
  defining: true,
  addAttributes() {
    return {
      align: { default: 'full', parseHTML: (el) => el.getAttribute('data-align') || 'full' },
      style: { default: 'plain', parseHTML: (el) => el.getAttribute('data-box-style') || 'plain' },
    };
  },
  parseHTML() { return [{ tag: 'div[data-textbox]' }]; },
  renderHTML({ HTMLAttributes: a }) {
    return ['div', { 'data-textbox': '', 'data-align': a.align, 'data-box-style': a.style, class: `text-box tb-${a.align} tbs-${a.style}` }, 0];
  },
});

/* ---------- Αλλαγή στήλης ---------- */
export const ColumnBreak = Node.create({
  name: 'columnBreak',
  group: 'block',
  atom: true,
  parseHTML() { return [{ tag: 'div[data-column-break]' }]; },
  renderHTML() { return ['div', { 'data-column-break': '', class: 'column-break' }]; },
});

/* ---------- Σελιδοδείκτης ---------- */
export const Bookmark = Node.create({
  name: 'bookmark',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() { return { name: { default: '', parseHTML: (el) => el.getAttribute('data-bookmark') || el.id } }; },
  parseHTML() { return [{ tag: 'span[data-bookmark]' }]; },
  renderHTML({ HTMLAttributes }) { return ['span', { 'data-bookmark': HTMLAttributes.name, id: 'bm-' + HTMLAttributes.name, class: 'bookmark', title: 'Σελιδοδείκτης: ' + HTMLAttributes.name }]; },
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
    };
  },
  parseHTML() { return [{ tag: 'span[data-citation]' }]; },
  renderHTML({ HTMLAttributes: a }) {
    return ['span', { 'data-citation': '', 'data-author': a.author, 'data-year': a.year, 'data-title': a.title, 'data-publisher': a.publisher, 'data-placeholder': a.placeholder, class: 'citation' }, citationText(a)];
  },
  addNodeView() {
    return ({ node, editor, getPos }) => {
      const dom = document.createElement('span'); dom.className = 'citation';
      const r = () => {
        const srcs = collectSources(editor.state.doc);
        const n = srcs.findIndex((x) => x.author === node.attrs.author && x.title === node.attrs.title && x.year === node.attrs.year) + 1;
        dom.textContent = citationText(node.attrs, n);
      };
      r(); const u = () => r(); editor.on('update', u); editor.on('citeStyle', u);
      return { dom, destroy: () => { editor.off('update', u); editor.off('citeStyle', u); }, ignoreMutation: () => true };
    };
  },
});
export const citeCfg = { style: 'apa' };
const surname = (a) => (a.author || '').split(/[,;]/)[0].trim().split(' ').pop() || 'Άγνωστος';
export const citationText = (a, n) => {
  if (a.placeholder) return `[${a.placeholder}]`;
  switch (citeCfg.style) {
    case 'mla': return `(${surname(a)})`;
    case 'ieee': return `[${n || 1}]`;
    case 'chicago': case 'harvard': return `(${surname(a)} ${a.year || 'χ.χ.'})`;
    default: return `(${surname(a)}, ${a.year || 'χ.χ.'})`;
  }
};
export const bibEntry = (a, n) => {
  if (a.placeholder) return `${a.placeholder} (κράτηση θέσης — συμπλήρωσε την πηγή)`;
  const au = a.author || 'Άγνωστος'; const y = a.year || 'χ.χ.'; const t = a.title || ''; const pb = a.publisher || '';
  switch (citeCfg.style) {
    case 'mla': return `${au}. ${t ? `«${t}».` : ''} ${pb}${pb ? ', ' : ''}${y}.`.replace(/\s+/g, ' ').trim();
    case 'chicago': return `${au}. ${y}. ${t ? t + '.' : ''} ${pb}${pb ? '.' : ''}`.replace(/\s+/g, ' ').trim();
    case 'harvard': return `${au} (${y}) ${t ? t + '.' : ''} ${pb}${pb ? '.' : ''}`.replace(/\s+/g, ' ').trim();
    case 'ieee': return `[${n || 1}] ${au}, ${t ? `«${t}»,` : ''} ${pb}${pb ? ', ' : ''}${y}.`.replace(/\s+/g, ' ').trim();
    default: return `${au} (${y}). ${t ? t + '.' : ''} ${pb}`.replace(/\s+/g, ' ').trim();
  }
};
export function collectSources(doc) {
  const seen = new Map();
  doc.descendants((n) => {
    if (n.type.name !== 'citation') return;
    if (n.attrs.placeholder && !n.attrs.author) { const k = 'ph|' + n.attrs.placeholder; if (!seen.has(k)) seen.set(k, n.attrs); return; }
    const k = `${n.attrs.author}|${n.attrs.year}|${n.attrs.title}`;
    if (!seen.has(k)) seen.set(k, n.attrs);
  });
  const arr = [...seen.values()];
  return citeCfg.style === 'ieee' ? arr : arr.sort((a, b) => (a.author || a.placeholder || '').localeCompare(b.author || b.placeholder || '', 'el'));
}

function autoListNode(name, tag, title, build) {
  return Node.create({
    name,
    group: 'block',
    atom: true,
    selectable: true,
    addAttributes() { return { title: { default: title, parseHTML: (el) => el.getAttribute('data-title') || title } }; },
    parseHTML() { return [{ tag: `div[${tag}]` }]; },
    renderHTML({ HTMLAttributes }) { return ['div', { [tag]: '', 'data-title': HTMLAttributes.title, class: 'auto-list' }]; },
    addNodeView() {
      return ({ editor, node }) => {
        const dom = document.createElement('div');
        dom.className = 'auto-list';
        dom.setAttribute(tag, '');
        dom.contentEditable = 'false';
        let cur = node;
        const render = () => { dom.innerHTML = `<div class="toc-title">${esc(cur.attrs.title)}</div>` + build(editor.state.doc, editor); };
        render();
        const u = () => render();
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
    const st = editor.storage.PaginationPlus || {};
    const stride = (st.pageHeight || 1123) + (st.pageGap ?? 28);
    const root = editor.view.dom; const rr = root.getBoundingClientRect();
    const scale = rr.height / (root.offsetHeight || 1) || 1;
    const c = editor.view.coordsAtPos(pos);
    return Math.floor(((c.top - rr.top) / scale) / stride) + 1;
  } catch { return 1; }
}
export const Bibliography = autoListNode('bibliography', 'data-bibliography', 'Βιβλιογραφία', (doc) => {
  const s = collectSources(doc);
  return s.length ? s.map((a, i) => `<p class="bib">${esc(bibEntry(a, i + 1))}</p>`).join('') : '<div class="toc-empty">Οι πηγές που αναφέρεις με «Εισαγωγή αναφοράς» θα εμφανίζονται εδώ.</div>';
});

/* ---------- Ευρετήριο & πίνακας πηγών ---------- */
export const IndexEntry = Node.create({
  name: 'indexEntry',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() { return { term: { default: '', parseHTML: (el) => el.getAttribute('data-term') || '' }, kind: { default: 'index', parseHTML: (el) => el.getAttribute('data-kind') || 'index' } }; },
  parseHTML() { return [{ tag: 'span[data-index-entry]' }]; },
  renderHTML({ HTMLAttributes: a }) { return ['span', { 'data-index-entry': '', 'data-term': a.term, 'data-kind': a.kind, class: 'index-entry' }, `"${a.term}"`]; },
});
function entriesWithPages(doc, editor, kind) {
  const map = new Map();
  doc.descendants((n, pos) => {
    if (n.type.name === 'indexEntry' && n.attrs.kind === kind) {
      const p = pageOfPos(editor, pos);
      if (!map.has(n.attrs.term)) map.set(n.attrs.term, new Set());
      map.get(n.attrs.term).add(p);
    }
  });
  return [...map.entries()].sort((a, b) => a[0].localeCompare(b[0], 'el'));
}
export const IndexList = autoListNode('indexList', 'data-index-list', 'Ευρετήριο', (doc, editor) => {
  const e = entriesWithPages(doc, editor, 'index');
  if (!e.length) return '<div class="toc-empty">Επίλεξε λέξεις και πάτα «Σήμανση καταχώρισης» για να εμφανιστούν εδώ.</div>';
  let last = ''; let html = '<div class="index-cols">';
  for (const [t, pages] of e) { const L = t[0].toLocaleUpperCase('el'); if (L !== last) { html += `<div class="ix-letter">${esc(L)}</div>`; last = L; } html += `<div class="ix">${esc(t)}, ${[...pages].sort((a, b) => a - b).join(', ')}</div>`; }
  return html + '</div>';
});
export const AuthoritiesList = autoListNode('authoritiesList', 'data-authorities', 'Πίνακας πηγών', (doc, editor) => {
  const e = entriesWithPages(doc, editor, 'authority');
  return e.length ? e.map(([t, p]) => `<p class="bib">${esc(t)} ……… ${[...p].join(', ')}</p>`).join('') : '<div class="toc-empty">Επίλεξε μια πηγή (π.χ. νόμο ή απόφαση) και πάτα «Σήμανση πηγής».</div>';
});

/* ---------- Πεδία εγγράφου (ζωντανές τιμές) ---------- */
export const fieldCtx = { values: () => ({}) };
export const DocField = Node.create({
  name: 'docField',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() { return { kind: { default: 'date', parseHTML: (el) => el.getAttribute('data-field') || 'date' } }; },
  parseHTML() { return [{ tag: 'span[data-field]' }]; },
  renderHTML({ HTMLAttributes }) { return ['span', { 'data-field': HTMLAttributes.kind, class: 'doc-field' }, String(fieldCtx.values()[HTMLAttributes.kind] ?? '')]; },
  addNodeView() {
    return ({ node, editor }) => {
      const dom = document.createElement('span'); dom.className = 'doc-field'; dom.title = 'Πεδίο';
      const r = () => { dom.textContent = String(fieldCtx.values()[node.attrs.kind] ?? ''); };
      r(); const u = () => setTimeout(r, 200); editor.on('update', u);
      return { dom, destroy: () => editor.off('update', u), ignoreMutation: () => true };
    };
  },
});

/* ---------- Πεδία συγχώνευσης αλληλογραφίας ---------- */
export const mergeCtx = { preview: false, record: null };
export const MergeField = Node.create({
  name: 'mergeField',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() { return { name: { default: '', parseHTML: (el) => el.getAttribute('data-merge') || '' } }; },
  parseHTML() { return [{ tag: 'span[data-merge]' }]; },
  renderHTML({ HTMLAttributes }) { return ['span', { 'data-merge': HTMLAttributes.name, class: 'merge-field' }, `«${HTMLAttributes.name}»`]; },
  addNodeView() {
    return ({ node, editor }) => {
      const dom = document.createElement('span'); dom.className = 'merge-field';
      const r = () => { dom.textContent = mergeCtx.preview && mergeCtx.record ? String(mergeCtx.record[node.attrs.name] ?? '') : `«${node.attrs.name}»`; };
      r(); const u = () => r(); editor.on('mergePreview', u);
      return { dom, destroy: () => editor.off('mergePreview', u), ignoreMutation: () => true };
    };
  },
});

/* ---------- Αυτόματη διόρθωση ---------- */
export const acCfg = { caps: true, quotes: true, symbols: true, list: {}, lang: () => 'el' };
export const AutoCorrect = Extension.create({
  name: 'autoCorrect',
  addProseMirrorPlugins() {
    return [new PMPlugin({
      props: {
        handleTextInput(view, from, to, text) {
          const { state } = view;
          const $f = state.doc.resolve(from);
          if (!$f.parent.isTextblock || $f.parent.type.spec.code) return false;
          const before = $f.parent.textBetween(Math.max(0, $f.parentOffset - 40), $f.parentOffset, '\uFFFC', '\uFFFC');
          const marks = state.storedMarks || $f.marks();
          const rep = (len, str) => { const tr = state.tr.replaceWith(from - len, to, state.schema.text(str, marks)); view.dispatch(tr); return true; };
          if (acCfg.symbols) {
            const t = before + text;
            const sym = [[/\(c\)$/i, '©'], [/\(r\)$/i, '®'], [/\(tm\)$/i, '™'], [/\.\.\.$/, '…'], [/->$/, '→'], [/<-$/, '←'], [/=>$/, '⇒'], [/---$/, '—'], [/(^|\s)--\s$/, '$1– ']];
            for (const [re, out] of sym) {
              const m = t.match(re);
              if (m) { const o = out.includes('$1') ? out.replace('$1', m[1]) : out; return rep(m[0].length - text.length, o); }
            }
          }
          if (acCfg.quotes && (text === '"' )) {
            const prev = before.slice(-1);
            const open = !prev || /[\s(\[{«“]/.test(prev);
            const gr = acCfg.lang() === 'el';
            return rep(0, open ? (gr ? '«' : '“') : (gr ? '»' : '”'));
          }
          if (/^[\s.,;!?:)]$/.test(text) && Object.keys(acCfg.list).length) {
            const m = before.match(/(\S+)$/);
            if (m && acCfg.list[m[1]] != null) return rep(m[1].length, acCfg.list[m[1]] + text);
          }
          if (acCfg.caps && /^\p{Ll}$/u.test(text)) {
            const atStart = $f.parentOffset === 0 || /(^|[.!;?]\s+)$/.test(before) && before.trim().length > 0 && !/\b(π\.χ|κ\.λπ|δηλ|κ\.ά|e\.g|i\.e|etc)\.\s+$/i.test(before);
            if (atStart && ($f.parentOffset === 0 || /[.!;?]\s+$/.test(before))) return rep(0, text.toLocaleUpperCase(acCfg.lang() === 'el' ? 'el-GR' : 'en'));
          }
          return false;
        },
      },
    })];
  },
});
export function listCaptions(doc, kind) {
  const out = []; let n = 0;
  doc.descendants((node) => {
    if (node.type.name === 'paragraph' && node.attrs.caption === kind) { n++; out.push({ n, text: node.textContent }); }
  });
  return out;
}
export const CAPTION_LABEL = { figure: 'Εικόνα', table: 'Πίνακας', equation: 'Εξίσωση' };
export const TableOfFigures = autoListNode('tableOfFigures', 'data-tof', 'Πίνακας εικόνων', (doc) => {
  const c = listCaptions(doc, 'figure');
  return c.length ? c.map((x) => `<p class="bib">Εικόνα ${x.n}: ${esc(x.text)}</p>`).join('') : '<div class="toc-empty">Πρόσθεσε λεζάντες σε εικόνες για να εμφανιστούν εδώ.</div>';
});

/* ---------- Εικόνα με αλλαγή μεγέθους, στοίχιση, περίγραμμα ---------- */
export function imageExtension(Image) {
  return Image.extend({
    addAttributes() {
      return {
        ...this.parent?.(),
        align: { default: null, parseHTML: (el) => el.getAttribute('data-align'), renderHTML: (a) => (a.align ? { 'data-align': a.align } : {}) },
        frame: { default: null, parseHTML: (el) => el.getAttribute('data-frame'), renderHTML: (a) => (a.frame ? { 'data-frame': a.frame } : {}) },
        smartart: { default: null, parseHTML: (el) => el.getAttribute('data-smartart'), renderHTML: (a) => (a.smartart ? { 'data-smartart': a.smartart } : {}) },
      };
    },
  }).configure({ allowBase64: true, inline: false, resize: { enabled: true, minWidth: 30, minHeight: 30, alwaysPreserveAspectRatio: true } });
}

/* ---------- Σύγκριση εγγράφων (διαφορές λέξεων) ---------- */
export function diffWords(a, b) {
  const A = a.split(/(\s+)/).filter((x) => x !== ''); const B = b.split(/(\s+)/).filter((x) => x !== '');
  const n = A.length; const m = B.length;
  if (n * m > 4e6) return [{ t: 'del', s: a }, { t: 'ins', s: b }];
  const dp = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = A[i] === B[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
  const out = []; let i = 0; let j = 0;
  const push = (t, s) => { const l = out[out.length - 1]; if (l && l.t === t) l.s += s; else out.push({ t, s }); };
  while (i < n && j < m) {
    if (A[i] === B[j]) { push('eq', A[i]); i++; j++; } else if (dp[i + 1][j] >= dp[i][j + 1]) push('del', A[i++]); else push('ins', B[j++]);
  }
  while (i < n) push('del', A[i++]);
  while (j < m) push('ins', B[j++]);
  return out;
}

/* ---------- Γραφήματα & σχήματα ως εικόνες SVG ---------- */
export function chartSvg(type, labels, values, title) {
  const W = 560; const H = 340; const pad = 46;
  const colors = ['#1f6feb', '#f59e0b', '#10b981', '#ef4444', '#3b82f6', '#ec4899', '#14b8a6', '#8b5cf6'];
  const max = Math.max(1, ...values);
  let body = '';
  if (type === 'pie') {
    const total = values.reduce((a, b) => a + b, 0) || 1; let ang = -Math.PI / 2; const cx = 190; const cy = 185; const r = 120;
    values.forEach((v, i) => {
      const a2 = ang + (v / total) * Math.PI * 2;
      const large = a2 - ang > Math.PI ? 1 : 0;
      body += `<path d="M${cx},${cy} L${cx + r * Math.cos(ang)},${cy + r * Math.sin(ang)} A${r},${r} 0 ${large} 1 ${cx + r * Math.cos(a2)},${cy + r * Math.sin(a2)} Z" fill="${colors[i % 8]}" stroke="#fff" stroke-width="2"/>`;
      body += `<rect x="350" y="${80 + i * 24}" width="14" height="14" rx="3" fill="${colors[i % 8]}"/><text x="372" y="${92 + i * 24}" font-size="13">${esc(labels[i])} (${Math.round((v / total) * 100)}%)</text>`;
      ang = a2;
    });
  } else {
    const bw = (W - pad * 2) / values.length;
    for (let k = 0; k <= 4; k++) { const y = H - pad - ((H - pad * 2) * k) / 4; body += `<line x1="${pad}" x2="${W - 10}" y1="${y}" y2="${y}" stroke="#e5e7eb"/><text x="${pad - 6}" y="${y + 4}" font-size="11" text-anchor="end" fill="#6b7280">${Math.round((max * k) / 4)}</text>`; }
    if (type === 'line') {
      const pts = values.map((v, i) => `${pad + bw * i + bw / 2},${H - pad - ((H - pad * 2) * v) / max}`);
      body += `<polyline points="${pts.join(' ')}" fill="none" stroke="${colors[0]}" stroke-width="3" stroke-linejoin="round"/>` + pts.map((p) => `<circle cx="${p.split(',')[0]}" cy="${p.split(',')[1]}" r="4.5" fill="${colors[0]}"/>`).join('');
    } else {
      values.forEach((v, i) => { const h = ((H - pad * 2) * v) / max; body += `<rect x="${pad + bw * i + bw * 0.18}" y="${H - pad - h}" width="${bw * 0.64}" height="${h}" rx="4" fill="${colors[i % 8]}"/>`; });
    }
    labels.forEach((l, i) => { body += `<text x="${pad + bw * i + bw / 2}" y="${H - pad + 18}" font-size="12" text-anchor="middle" fill="#374151">${esc(l)}</text>`; });
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Segoe UI, Arial, sans-serif"><rect width="100%" height="100%" fill="#fff"/><text x="${W / 2}" y="26" font-size="16" font-weight="600" text-anchor="middle" fill="#111827">${esc(title || '')}</text>${body}</svg>`;
}
export const SHAPES = {
  rect: (c) => `<rect x="6" y="6" width="188" height="108" rx="4" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  rounded: (c) => `<rect x="6" y="6" width="188" height="108" rx="22" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  ellipse: (c) => `<ellipse cx="100" cy="60" rx="94" ry="54" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  triangle: (c) => `<polygon points="100,6 194,114 6,114" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  arrow: (c) => `<polygon points="6,40 130,40 130,10 194,60 130,110 130,80 6,80" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  star: (c) => `<polygon points="100,6 124,44 168,48 134,76 146,114 100,94 54,114 66,76 32,48 76,44" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  callout: (c) => `<path d="M10 8 H190 V86 H70 L40 114 L46 86 H10 Z" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  line: () => '<line x1="6" y1="60" x2="194" y2="60" stroke="#1f2937" stroke-width="3"/>',
};
export const shapeSvg = (kind, color) => `<svg xmlns="http://www.w3.org/2000/svg" width="200" height="120" viewBox="0 0 200 120">${SHAPES[kind](color)}</svg>`;
export const svgToDataUrl = (svg) => 'data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(svg)));


/* ---------- SmartArt (διαγράμματα από λίστα) ---------- */
export const SMARTART = { process: 'Διαδικασία', cycle: 'Κύκλος', hierarchy: 'Ιεραρχία', list: 'Λίστα', pyramid: 'Πυραμίδα', venn: 'Σχέση (Venn)', timeline: 'Χρονολόγιο', matrix: 'Πίνακας 2×2' };
function wrapText(t, max) { const w = String(t).split(/\s+/); const lines = []; let cur = ''; for (const x of w) { if ((cur + ' ' + x).trim().length > max && cur) { lines.push(cur); cur = x; } else cur = (cur + ' ' + x).trim(); } if (cur) lines.push(cur); return lines.slice(0, 3); }
function txt(x, y, t, max, size = 14, color = '#fff') { const L = wrapText(t, max); return `<text x="${x}" y="${y - ((L.length - 1) * size * 0.6)}" text-anchor="middle" dominant-baseline="middle" font-size="${size}" font-weight="600" fill="${color}">${L.map((l, i) => `<tspan x="${x}" dy="${i ? size * 1.2 : 0}">${esc(l)}</tspan>`).join('')}</text>`; }
export function smartArtSvg(kind, items, color = '#1f6feb') {
  items = items.filter((x) => x.trim()).slice(0, 10);
  if (!items.length) items = ['Στοιχείο'];
  const n = items.length; let W = 640; let H = 260; let body = '';
  const fill = (i) => hsl(color, i, n);
  if (kind === 'process') {
    const bw = Math.min(150, (W - 30 * (n - 1) - 20) / n); W = Math.max(W, n * bw + (n - 1) * 30 + 20);
    items.forEach((t, i) => { const x = 10 + i * (bw + 30); body += `<rect x="${x}" y="80" width="${bw}" height="100" rx="12" fill="${fill(i)}"/>` + txt(x + bw / 2, 130, t, 14, 13); if (i < n - 1) body += `<polygon points="${x + bw + 6},120 ${x + bw + 22},130 ${x + bw + 6},140" fill="#9ca3af"/>`; });
  } else if (kind === 'cycle') {
    H = 380; const cx = W / 2; const cy = 190; const R = 130;
    items.forEach((t, i) => { const a = -Math.PI / 2 + (i * 2 * Math.PI) / n; const x = cx + R * Math.cos(a); const y = cy + R * Math.sin(a); body += `<circle cx="${x}" cy="${y}" r="52" fill="${fill(i)}"/>` + txt(x, y, t, 11, 12); const a2 = a + Math.PI / n; body += `<text x="${cx + (R - 6) * Math.cos(a2)}" y="${cy + (R - 6) * Math.sin(a2)}" font-size="20" fill="#9ca3af" text-anchor="middle" dominant-baseline="middle" transform="rotate(${(a2 * 180) / Math.PI + 90} ${cx + (R - 6) * Math.cos(a2)} ${cy + (R - 6) * Math.sin(a2)})">➜</text>`; });
  } else if (kind === 'hierarchy') {
    H = 280; const top = items[0]; const kids = items.slice(1); const kw = Math.min(140, (W - 20 - 20 * Math.max(kids.length - 1, 0)) / Math.max(kids.length, 1));
    body += `<rect x="${W / 2 - 90}" y="20" width="180" height="70" rx="10" fill="${fill(0)}"/>` + txt(W / 2, 55, top, 18, 14);
    kids.forEach((t, i) => { const x = (W - (kids.length * kw + (kids.length - 1) * 20)) / 2 + i * (kw + 20); body += `<path d="M${W / 2} 90 V130 H${x + kw / 2} V170" fill="none" stroke="#9ca3af" stroke-width="2"/><rect x="${x}" y="170" width="${kw}" height="70" rx="10" fill="${fill(i + 1)}"/>` + txt(x + kw / 2, 205, t, 14, 12); });
  } else if (kind === 'list') {
    H = 20 + n * 56; items.forEach((t, i) => { body += `<rect x="10" y="${10 + i * 56}" width="${W - 20}" height="46" rx="8" fill="${fill(i)}"/><circle cx="38" cy="${33 + i * 56}" r="14" fill="#fff" opacity=".9"/><text x="38" y="${33 + i * 56}" text-anchor="middle" dominant-baseline="middle" font-weight="700" fill="${fill(i)}">${i + 1}</text><text x="66" y="${33 + i * 56}" dominant-baseline="middle" font-size="15" font-weight="600" fill="#fff">${esc(t)}</text>`; });
  } else if (kind === 'pyramid') {
    H = 60 * n + 20; items.forEach((t, i) => { const y = 10 + i * 60; const w1 = ((i) / n) * (W - 120) + 60; const w2 = ((i + 1) / n) * (W - 120) + 60; body += `<polygon points="${W / 2 - w1 / 2},${y} ${W / 2 + w1 / 2},${y} ${W / 2 + w2 / 2},${y + 56} ${W / 2 - w2 / 2},${y + 56}" fill="${fill(i)}"/>` + txt(W / 2, y + 30, t, 24, 13); });
  } else if (kind === 'venn') {
    H = 320; const k = Math.min(n, 4); const pts = [[W / 2 - 70, 140], [W / 2 + 70, 140], [W / 2, 220], [W / 2, 60]];
    items.slice(0, k).forEach((t, i) => { body += `<circle cx="${pts[i][0]}" cy="${pts[i][1]}" r="110" fill="${fill(i)}" opacity=".55"/>`; });
    items.slice(0, k).forEach((t, i) => { const dx = pts[i][0] - W / 2; const dy = pts[i][1] - 150; body += txt(pts[i][0] + dx * 0.6, pts[i][1] + dy * 0.5, t, 12, 13, '#0b1b3a'); });
  } else if (kind === 'timeline') {
    H = 200; body += `<line x1="20" y1="100" x2="${W - 20}" y2="100" stroke="#9ca3af" stroke-width="4" stroke-linecap="round"/>`;
    items.forEach((t, i) => { const x = 40 + (i * (W - 80)) / Math.max(n - 1, 1); const up = i % 2 === 0; body += `<circle cx="${x}" cy="100" r="10" fill="${fill(i)}"/>` + txt(x, up ? 55 : 145, t, 16, 13, '#1f2937'); });
  } else if (kind === 'matrix') {
    H = 360; W = 420; const q = items.concat(['', '', '', '']).slice(0, 4);
    q.forEach((t, i) => { const x = 10 + (i % 2) * 205; const y = 10 + Math.floor(i / 2) * 175; body += `<rect x="${x}" y="${y}" width="195" height="165" rx="10" fill="${fill(i)}"/>` + txt(x + 97, y + 82, t, 16, 14); });
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Segoe UI, Arial, sans-serif">${body}</svg>`;
}
function hsl(hex, i, n) {
  const h = hex.replace('#', ''); let r = parseInt(h.slice(0, 2), 16) / 255; let g = parseInt(h.slice(2, 4), 16) / 255; let b = parseInt(h.slice(4, 6), 16) / 255;
  const mx = Math.max(r, g, b); const mn = Math.min(r, g, b); let hh = 0; let ss = 0; const l = (mx + mn) / 2;
  if (mx !== mn) { const d = mx - mn; ss = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); hh = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; hh /= 6; }
  const L = Math.round((l * 100) + (i / Math.max(n, 1)) * 22);
  return `hsl(${Math.round(hh * 360)}, ${Math.round(ss * 100)}%, ${Math.min(L, 70)}%)`;
}
