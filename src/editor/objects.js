// Εξισώσεις, πλαίσια κειμένου, σελιδοδείκτες, εικόνες.
import { Node } from '@tiptap/core';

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
