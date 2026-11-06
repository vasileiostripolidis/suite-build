// Υποσημειώσεις, παραπομπές, βιβλιογραφία, ευρετήρια, λεζάντες.
import { Node } from '@tiptap/core';
import { Plugin } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { esc, debounce } from './util.js';

export const Footnote = Node.create({
  name: 'footnote',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return { text: { default: '', parseHTML: (el) => el.getAttribute('data-text') || el.getAttribute('title') || '' } };
  },
  parseHTML() { return [{ tag: 'sup[data-footnote]', priority: 1000 }]; },
  renderHTML({ HTMLAttributes }) {
    return ['sup', { 'data-footnote': '', class: 'footnote-ref', 'data-text': HTMLAttributes.text, title: HTMLAttributes.text }];
  },
  addProseMirrorPlugins() {
    // λίστα υποσημειώσεων στο τέλος του εγγράφου
    return [new Plugin({
      props: {
        decorations(state) {
          const notes = [];
          state.doc.descendants((n) => { if (n.type.name === 'footnote') notes.push(n.attrs.text); });
          if (!notes.length) return null;
          const w = Decoration.widget(state.doc.content.size, () => {
            const el = document.createElement('div');
            el.className = 'footnotes';
            el.contentEditable = 'false';
            el.innerHTML = '<hr>' + notes.map((t, i) => `<div><sup>${i + 1}</sup> ${t.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</div>`).join('');
            return el;
          }, { side: 1, key: 'fn-' + notes.join('|').length + '-' + notes.length });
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
