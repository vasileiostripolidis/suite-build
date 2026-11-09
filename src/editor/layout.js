// Αλλαγή σελίδας, στήλες κειμένου και αλλαγή στήλης.
import { Node, mergeAttributes } from '@tiptap/core';

export const Columns = Node.create({
  name: 'columns',
  group: 'block',
  content: 'block+',
  defining: true,
  addAttributes() {
    return { count: { default: 2, parseHTML: (el) => +el.getAttribute('data-columns') || 2 } };
  },
  parseHTML() { return [{ tag: 'div[data-columns]' }]; },
  renderHTML({ HTMLAttributes }) {
    const { count, ...rest } = HTMLAttributes; return ['div', mergeAttributes(rest, { 'data-columns': count, class: 'columns-block', style: `column-count:${count}` }), 0];
  },
});

export function setColumns(editor, count) {
  const { state } = editor;
  const $f = state.selection.$from;
  for (let d = $f.depth; d > 0; d--) {
    const n = $f.node(d);
    if (n.type.name === 'columns') {
      const pos = $f.before(d);
      if (count <= 1) {
        editor.chain().focus().command(({ tr }) => { tr.replaceWith(pos, pos + n.nodeSize, n.content); return true; }).run();
      } else {
        editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { count }); return true; }).run();
      }
      return;
    }
  }
  if (count > 1) editor.chain().focus().wrapIn('columns', { count }).run();
}

export const PageBreak = Node.create({
  name: 'pageBreak',
  group: 'block',
  atom: true,
  selectable: true,
  // section: null (απλή αλλαγή σελίδας) ή αλλαγή ενότητας nextPage | continuous | evenPage | oddPage· sect: ρυθμίσεις της ενότητας που ακολουθεί
  addAttributes() {
    return {
      section: { default: null, parseHTML: (el) => el.getAttribute('data-section') || null },
      sect: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-sect')); } catch { return null; } } },
    };
  },
  parseHTML() { return [{ tag: 'div.page-break' }, { tag: 'div[data-page-break]' }, { tag: 'div[data-section]' }]; },
  renderHTML({ node }) {
    const a = node.attrs; const extra = { ...(a.section ? { 'data-section': a.section } : {}), ...(a.sect ? { 'data-sect': JSON.stringify(a.sect) } : {}) };
    if (a.section === 'continuous') return ['div', { class: 'section-break-cont', ...extra }];
    return ['div', { class: 'page-break', 'data-page-break': '', ...extra }];
  },
  addCommands() {
    return {
      setPageBreak: () => ({ chain }) => chain().insertContent({ type: this.name }).createParagraphNear().run(),
    };
  },
  addKeyboardShortcuts() { return { 'Mod-Enter': () => this.editor.commands.setPageBreak() }; },
});

let layoutQueued = false;
/** Υπολογίζει το ύψος κάθε αλλαγής σελίδας ώστε το επόμενο κείμενο να ξεκινά σε νέα σελίδα. */
export function layoutPageBreaks(editor) {
  if (layoutQueued) return;
  layoutQueued = true;
  requestAnimationFrame(() => {
    layoutQueued = false;
    const root = editor.view.dom;
    const breaks = [...root.querySelectorAll(':scope > div.page-break, :scope div.page-break')];
    if (!breaks.length) return;
    let changed = false;
    const breakers = [...root.querySelectorAll('[data-rm-pagination] .breaker')];
    for (const el of breaks) {
      const before = el.style.height;
      el.style.height = '0px';
      const top = el.getBoundingClientRect().top;
      const next = breakers.find((b) => b.getBoundingClientRect().top >= top - 0.5);
      const h = next ? Math.max(0, next.getBoundingClientRect().top - top) : 0;
      el.style.height = h + 'px';
      if (Math.abs(parseFloat(before || '0') - h) > 1) changed = true;
    }
    // ενημέρωση του αριθμού σελίδων
    if (changed) editor.view.dispatch(editor.state.tr.setMeta('pageBreakLayout', true).setMeta('addToHistory', false));
  });
}

/* ---------- Αλλαγή στήλης ---------- */
export const ColumnBreak = Node.create({
  name: 'columnBreak',
  group: 'block',
  atom: true,
  parseHTML() { return [{ tag: 'div[data-column-break]' }]; },
  renderHTML() { return ['div', { 'data-column-break': '', class: 'column-break' }]; },
});
