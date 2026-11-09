// Κόμβος δευτερεύοντος εγγράφου (βλ. ui/masterdoc.js).
import { Node, mergeAttributes } from '@tiptap/core';
const baseName = (p) => String(p || '').split(/[\\/]/).pop();
export const Subdocument = Node.create({
  name: 'subdocument',
  group: 'block',
  content: 'block+',
  defining: true,
  addAttributes() {
    return {
      path: { default: '', parseHTML: (el) => el.getAttribute('data-path') || '' },
      name: { default: '', parseHTML: (el) => el.getAttribute('data-name') || '' },
      locked: { default: false, parseHTML: (el) => el.hasAttribute('data-locked') },
      collapsed: { default: false, parseHTML: (el) => el.hasAttribute('data-collapsed') },
    };
  },
  parseHTML() { return [{ tag: 'div[data-subdoc]' }]; },
  renderHTML({ node, HTMLAttributes }) { const a = node.attrs; return ['div', mergeAttributes(HTMLAttributes, { 'data-subdoc': '', class: 'subdoc' + (a.collapsed ? ' subdoc-collapsed' : '') + (a.locked ? ' subdoc-locked' : ''), 'data-path': a.path, 'data-name': a.name || baseName(a.path) || 'Νέο δευτερεύον έγγραφο', ...(a.locked ? { 'data-locked': '', contenteditable: 'false' } : {}), ...(a.collapsed ? { 'data-collapsed': '' } : {}) }), 0]; },
});
