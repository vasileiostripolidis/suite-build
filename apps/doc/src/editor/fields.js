// Ζωντανά πεδία εγγράφου και πεδία συγχώνευσης αλληλογραφίας.
import { Node } from '@tiptap/core';
import { LEGACY_KIND } from './fieldengine.js';

/* ---------- Πεδία εγγράφου (κωδικοί πεδίων τύπου Word) ---------- */
// fieldCtx.values(): παλιές τιμές ανά «kind» (για συμβατότητα). fieldCtx.results: Map θέση → αποτέλεσμα (string ή {html,text})
// που υπολογίζει το ui/fields.js. fieldCtx.showCodes: εμφάνιση κωδικών (Alt+F9), fieldCtx.codeAt: Set θέσεων με κωδικό (Shift+F9).
export const fieldCtx = { values: () => ({}), results: new Map(), showCodes: false, codeAt: new Set(), codeOf: (n) => n.attrs.code || LEGACY_KIND[n.attrs.kind] || String(n.attrs.kind || '').toUpperCase() };
export const DocField = Node.create({
  name: 'docField',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() {
    return {
      kind: { default: 'date', parseHTML: (el) => el.getAttribute('data-field') || 'date' },
      code: { default: null, parseHTML: (el) => el.getAttribute('data-code') || null },
      locked: { default: false, parseHTML: (el) => el.hasAttribute('data-locked') },
      result: { default: null, parseHTML: (el) => el.getAttribute('data-result') ?? el.textContent ?? null },
    };
  },
  parseHTML() { return [{ tag: 'span[data-field]' }]; },
  renderHTML({ node }) {
    const r = node.attrs.result ?? String(fieldCtx.values()[node.attrs.kind] ?? '');
    return ['span', { 'data-field': node.attrs.kind, ...(node.attrs.code ? { 'data-code': node.attrs.code } : {}), ...(node.attrs.locked ? { 'data-locked': '' } : {}), 'data-result': r, class: 'doc-field' }, r];
  },
  addNodeView() {
    return ({ node, editor, getPos }) => {
      const dom = document.createElement('span'); dom.className = 'doc-field'; dom.setAttribute('data-field', node.attrs.kind);
      let cur = node;
      const r = () => {
        const pos = typeof getPos === 'function' ? getPos() : null;
        const code = fieldCtx.codeOf(cur);
        dom.title = '{ ' + code + ' }' + (cur.attrs.locked ? ' (κλειδωμένο)' : '');
        dom.classList.toggle('locked', !!cur.attrs.locked);
        if (fieldCtx.showCodes || fieldCtx.codeAt.has(pos)) { dom.classList.add('code'); dom.textContent = '{ ' + code + ' }'; return; }
        dom.classList.remove('code');
        const v = cur.attrs.locked ? cur.attrs.result : (fieldCtx.results.has(pos) ? fieldCtx.results.get(pos) : cur.attrs.result ?? fieldCtx.values()[cur.attrs.kind]);
        if (v && typeof v === 'object') dom.innerHTML = v.html; else dom.textContent = String(v ?? '');
      };
      r();
      const t = ({ transaction }) => { if (transaction.getMeta('fieldsRefresh')) r(); }; editor.on('transaction', t);
      return { dom, update: (n) => { if (n.type !== cur.type) return false; cur = n; r(); return true; }, destroy: () => editor.off('transaction', t), ignoreMutation: () => true };
    };
  },
});

/* ---------- Πεδία συγχώνευσης αλληλογραφίας ---------- */
export const mergeCtx = { preview: false, record: null, format: (v) => String(v ?? '') };
export const MergeField = Node.create({
  name: 'mergeField',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() {
    return {
      name: { default: '', parseHTML: (el) => el.getAttribute('data-merge') || '' },
      sw: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-sw')); } catch { return null; } } },
    };
  },
  parseHTML() { return [{ tag: 'span[data-merge]' }]; },
  renderHTML({ node }) { return ['span', { 'data-merge': node.attrs.name, ...(node.attrs.sw ? { 'data-sw': JSON.stringify(node.attrs.sw) } : {}), class: 'merge-field' }, `«${node.attrs.name}»`]; },
  addNodeView() {
    return ({ node, editor }) => {
      const dom = document.createElement('span'); dom.className = 'merge-field'; let cur = node;
      const r = () => { dom.textContent = mergeCtx.preview && mergeCtx.record ? mergeCtx.format(mergeCtx.record[cur.attrs.name] ?? '', cur.attrs.sw) : `«${cur.attrs.name}»`; };
      r(); const u = () => r(); editor.on('mergePreview', u);
      return { dom, update: (n) => { if (n.type !== cur.type) return false; cur = n; r(); return true; }, destroy: () => editor.off('mergePreview', u), ignoreMutation: () => true };
    };
  },
});
