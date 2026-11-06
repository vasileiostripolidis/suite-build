// Ζωντανά πεδία εγγράφου και πεδία συγχώνευσης αλληλογραφίας.
import { Node } from '@tiptap/core';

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
      const dom = document.createElement('span'); dom.className = 'doc-field'; dom.title = 'Πεδίο'; dom.setAttribute('data-field', node.attrs.kind);
      const r = () => { dom.textContent = String(fieldCtx.values()[node.attrs.kind] ?? ''); };
      r(); const u = () => setTimeout(r, 200); editor.on('update', u);
      const t = ({ transaction }) => { if (transaction.getMeta('fieldsRefresh')) r(); }; editor.on('transaction', t);
      return { dom, destroy: () => { editor.off('update', u); editor.off('transaction', t); }, ignoreMutation: () => true };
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
