// Στοιχεία ελέγχου περιεχομένου (content controls) και πεδία φόρμας παλαιού τύπου.
// Ένας ενσωματωμένος (inline, atom) κόμβος με attr `cc` = { type, title, tag, value, items, fmt, checked, src, lockDel, lockEdit,
// placeholder, color, bind, legacy, shade, def, maxLen }. Οι τύποι: text, rich, checkbox, dropdown, combo, date, picture, gallery.
// Η αλληλεπίδραση γίνεται μέσα στο nodeView, ώστε να δουλεύει και όταν το έγγραφο είναι προστατευμένο για «Συμπλήρωση φορμών».
import { Node, mergeAttributes } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { formatDate } from './fieldengine.js';

export const CC_TYPES = { rich: 'Εμπλουτισμένο κείμενο', text: 'Απλό κείμενο', picture: 'Εικόνα', gallery: 'Συλλογή δομικών στοιχείων', checkbox: 'Πλαίσιο ελέγχου', combo: 'Σύνθετο πλαίσιο', dropdown: 'Αναπτυσσόμενη λίστα', date: 'Επιλογή ημερομηνίας' };
export const ccCtx = { design: false, props: () => ({}), setProp: () => {}, galleries: () => [], insertBlock: null, pickImage: null };

export function ccDisplay(cc) {
  if (cc.type === 'checkbox') return cc.checked ? (cc.on || '☒') : (cc.off || '☐');
  if (cc.bind) { const v = ccCtx.props()[cc.bind]; if (v) return String(v); }
  if (cc.type === 'date' && cc.value) { const d = new Date(cc.value); return isNaN(d) ? cc.value : formatDate(d, cc.fmt || 'd/M/yyyy'); }
  if (cc.type === 'dropdown' || cc.type === 'combo') { const it = (cc.items || []).find((i) => i.v === cc.value); if (it) return it.t; }
  return cc.value || '';
}
const placeholderOf = (cc) => cc.placeholder || ({ checkbox: '', picture: '', date: 'Κάντε κλικ ή πατήστε για να εισαγάγετε ημερομηνία.', dropdown: 'Επιλέξτε ένα στοιχείο.', combo: 'Επιλέξτε ένα στοιχείο.', gallery: 'Επιλέξτε δομικό στοιχείο.' }[cc.type] || 'Κάντε κλικ ή πατήστε εδώ για να εισαγάγετε κείμενο.');

export const ContentControl = Node.create({
  name: 'contentControl', group: 'inline', inline: true, atom: true, selectable: true,
  addAttributes() {
    return { cc: { default: { type: 'text' }, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-cc')); } catch { return { type: 'text' }; } }, renderHTML: (a) => ({ 'data-cc': JSON.stringify(a.cc) }) } };
  },
  parseHTML() { return [{ tag: 'span[data-cc]', priority: 1000 }]; },
  renderHTML({ node, HTMLAttributes }) { return ['span', mergeAttributes(HTMLAttributes, { class: 'cc' }), ccDisplay(node.attrs.cc) || placeholderOf(node.attrs.cc)]; },
  renderText({ node }) { return ccDisplay(node.attrs.cc); },
  addNodeView() {
    return ({ node, editor, getPos }) => {
      let cur = node;
      const dom = document.createElement('span'); dom.contentEditable = 'false';
      const commit = (patch) => { const pos = getPos(); if (typeof pos !== 'number') return; const n = editor.state.doc.nodeAt(pos); if (!n) return; editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { cc: { ...n.attrs.cc, ...patch } }).setMeta('ccEdit', true)); };
      const render = () => {
        const cc = cur.attrs.cc || {}; const shown = ccDisplay(cc); const ph = !shown && cc.type !== 'checkbox' && cc.type !== 'picture';
        dom.className = 'cc cc-' + cc.type + (cc.legacy ? ' cc-legacy' : '') + (cc.legacy && cc.shade !== false ? ' cc-shade' : '') + (ph ? ' cc-ph' : '') + (cc.lockEdit ? ' cc-locked' : '');
        dom.title = cc.title || CC_TYPES[cc.type] || ''; dom.dataset.ccTitle = cc.title || cc.tag || CC_TYPES[cc.type] || '';
        if (cc.color) dom.style.setProperty('--cc-color', cc.color); else dom.style.removeProperty('--cc-color');
        dom.innerHTML = ''; dom.onmousedown = null;
        const ro = cc.lockEdit || !!cc.bind && false;
        if (cc.type === 'checkbox') {
          const b = document.createElement('span'); b.className = 'cc-box'; b.textContent = shown; dom.appendChild(b);
          if (!ro) b.addEventListener('mousedown', (e) => { e.preventDefault(); commit({ checked: !cc.checked }); });
        } else if (cc.type === 'picture') {
          const img = document.createElement('img'); img.className = 'cc-pic';
          img.src = cc.src || 'data:image/svg+xml;utf8,' + encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="120" height="90"><rect width="120" height="90" fill="#eef2f8" stroke="#9aa" stroke-dasharray="4"/><path d="M30 65l20-22 14 14 10-10 16 18z" fill="#9ab"/><circle cx="80" cy="30" r="8" fill="#9ab"/></svg>');
          if (cc.w) img.style.width = cc.w + 'px';
          dom.appendChild(img);
          if (!ro) img.addEventListener('dblclick', async (e) => { e.preventDefault(); const src = await ccCtx.pickImage?.(); if (src) commit({ src }); });
          img.addEventListener('mousedown', (e) => { if (e.detail > 1) e.preventDefault(); });
        } else if (cc.type === 'dropdown' || cc.type === 'combo' || cc.type === 'gallery') {
          const t = document.createElement('span'); t.className = 'cc-val'; t.textContent = shown || placeholderOf(cc); dom.appendChild(t);
          const arr = document.createElement('span'); arr.className = 'cc-arrow'; arr.textContent = '▾'; dom.appendChild(arr);
          if (!ro) dom.onmousedown = (e) => {
            if (e.target.closest('.cc-menu')) return; e.preventDefault();
            const old = document.querySelector('.cc-menu'); if (old) { old.remove(); return; }
            const m = document.createElement('div'); m.className = 'cc-menu';
            const items = cc.type === 'gallery' ? ccCtx.galleries().map((b, i) => ({ t: b.name, v: String(i) })) : (cc.items || []);
            if (cc.type === 'combo') { const inp = document.createElement('input'); inp.placeholder = 'Πληκτρολογήστε…'; inp.value = cc.value && !items.some((i) => i.v === cc.value) ? cc.value : ''; inp.addEventListener('keydown', (ev) => { ev.stopPropagation(); if (ev.key === 'Enter') { ev.preventDefault(); commit({ value: inp.value }); m.remove(); } if (ev.key === 'Escape') m.remove(); }); m.appendChild(inp); setTimeout(() => inp.focus(), 0); }
            for (const it of items) { const b = document.createElement('button'); b.type = 'button'; b.textContent = it.t; b.addEventListener('mousedown', (ev) => { ev.preventDefault(); ev.stopPropagation(); m.remove(); if (cc.type === 'gallery') { const pos = getPos(); ccCtx.insertBlock?.(ccCtx.galleries()[+it.v], pos, cur.nodeSize); } else commit({ value: it.v }); }); m.appendChild(b); }
            if (!items.length && cc.type !== 'combo') m.innerHTML = '<div class="cc-empty">(δεν υπάρχουν στοιχεία)</div>';
            document.body.appendChild(m); const r = dom.getBoundingClientRect(); Object.assign(m.style, { left: r.left + 'px', top: r.bottom + 2 + 'px' });
            const close = (ev) => { if (!m.contains(ev.target)) { m.remove(); document.removeEventListener('mousedown', close, true); } }; setTimeout(() => document.addEventListener('mousedown', close, true), 0);
          };
        } else if (cc.type === 'date') {
          const t = document.createElement('span'); t.className = 'cc-val'; t.textContent = shown || placeholderOf(cc); dom.appendChild(t);
          const inp = document.createElement('input'); inp.type = 'date'; inp.className = 'cc-date'; inp.tabIndex = -1; dom.appendChild(inp);
          if (cc.value) { const d = new Date(cc.value); if (!isNaN(d)) inp.value = d.toISOString().slice(0, 10); }
          if (!ro) { dom.onmousedown = (e) => { if (e.target === inp) return; e.preventDefault(); try { inp.showPicker(); } catch { inp.focus(); } }; inp.addEventListener('change', () => commit({ value: inp.value ? new Date(inp.value + 'T12:00:00').toISOString() : '' })); }
        } else {
          const t = document.createElement('span'); t.className = 'cc-val'; t.textContent = shown || placeholderOf(cc); dom.appendChild(t);
          const open = () => {
            document.querySelector('.cc-edit')?.remove();
            const big = cc.type === 'rich'; const inp = document.createElement(big ? 'textarea' : 'input'); inp.className = 'cc-edit';
            inp.value = cc.bind ? (ccCtx.props()[cc.bind] || '') : (cur.attrs.cc.value || ''); if (cc.maxLen) inp.maxLength = cc.maxLen;
            const r = dom.getBoundingClientRect(); const cs = getComputedStyle(dom);
            Object.assign(inp.style, { left: r.left - 3 + 'px', top: r.top - 3 + 'px', minWidth: Math.max(140, r.width + 20) + 'px', font: cs.font, ...(big ? { height: Math.max(48, r.height + 30) + 'px' } : {}) });
            document.body.appendChild(inp); inp.focus(); inp.select();
            let done = false;
            const finish = (save, next = 0) => { if (done) return; done = true; const v = inp.value; inp.remove(); if (save) { if (cc.bind) ccCtx.setProp(cc.bind, v.trim()); else if (v !== (cur.attrs.cc.value || '')) commit({ value: v }); } if (next) setTimeout(() => focusNextCc(editor, getPos(), next < 0), 0); else editor.view.focus(); };
            inp.addEventListener('keydown', (e) => { e.stopPropagation(); if (e.key === 'Enter' && (!big || e.ctrlKey)) { e.preventDefault(); finish(true); } if (e.key === 'Escape') { e.preventDefault(); finish(false); } if (e.key === 'Tab') { e.preventDefault(); finish(true, e.shiftKey ? -1 : 1); } });
            inp.addEventListener('blur', () => finish(true));
          };
          if (!ro) { dom.onmousedown = (e) => { e.preventDefault(); open(); }; dom.ccOpen = open; }
        }
      };
      render();
      return {
        dom,
        update(n) { if (n.type.name !== 'contentControl') return false; cur = n; if (dom.contains(document.activeElement) && document.activeElement !== dom) return true; render(); return true; },
        stopEvent: (e) => { const t = e.target; return !!(t && t !== dom && (t.isContentEditable || t.tagName === 'INPUT' || t.closest?.('.cc-box,.cc-arrow,.cc-pic,.cc-val'))) && e.type !== 'dragstart'; },
        ignoreMutation: () => true,
      };
    };
  },
  addProseMirrorPlugins() {
    return [new Plugin({
      key: new PluginKey('ccLock'),
      filterTransaction(tr, st) {
        if (!tr.docChanged || tr.getMeta('ccForce') || tr.getMeta('ccEdit')) return true;
        const count = (doc) => { let n = 0; doc.descendants((x) => { if (x.type.name === 'contentControl' && x.attrs.cc?.lockDel) n++; return true; }); return n; };
        const before = count(st.doc); if (!before) return true;
        return count(tr.doc) >= before;
      },
    })];
  },
});

export function focusNextCc(editor, from, back = false) {
  const list = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'contentControl') list.push(pos); return true; });
  if (!list.length) return;
  const i = list.indexOf(from); const next = list[(i + (back ? -1 : 1) + list.length) % list.length];
  const dom = editor.view.nodeDOM(next);
  if (dom?.ccOpen) { dom.scrollIntoView?.({ block: 'nearest' }); dom.ccOpen(); } else { editor.commands.setNodeSelection(next); dom?.scrollIntoView?.({ block: 'nearest' }); }
}

/* ---------- Επαναλαμβανόμενη ενότητα (repeating section) ---------- */
// Περιέκτης με στοιχεία· κάθε στοιχείο έχει παραγράφους/πίνακες και στοιχεία ελέγχου. Το «+» προσθέτει αντίγραφο του
// στοιχείου με κενές τιμές (όπως στο Word). Λειτουργεί και όταν η φόρμα είναι κλειδωμένη για «Συμπλήρωση φορμών».
const clearCcs = (node) => {
  const json = node.toJSON();
  const walk = (n) => { if (n.type === 'contentControl' && n.attrs?.cc) { const cc = { ...n.attrs.cc }; delete cc.value; if (cc.type === 'checkbox') cc.checked = !!cc.defChecked; if (cc.type === 'picture') delete cc.src; n.attrs = { ...n.attrs, cc }; } (n.content || []).forEach(walk); };
  walk(json); return json;
};
export const RepeatItem = Node.create({
  name: 'repeatItem',
  content: 'block+',
  defining: true,
  isolating: true,
  parseHTML() { return [{ tag: 'div[data-repeat-item]' }]; },
  renderHTML({ HTMLAttributes }) { return ['div', mergeAttributes(HTMLAttributes, { 'data-repeat-item': '', class: 'repeat-item' }), 0]; },
  addNodeView() {
    return ({ editor, getPos, node }) => {
      const dom = document.createElement('div'); dom.className = 'repeat-item'; dom.dataset.repeatItem = '';
      const content = document.createElement('div'); content.className = 'repeat-item-body';
      const tools = document.createElement('div'); tools.className = 'repeat-tools'; tools.contentEditable = 'false';
      tools.innerHTML = '<button type="button" class="rp-add" title="Προσθήκη στοιχείου">+</button><button type="button" class="rp-del" title="Διαγραφή στοιχείου">−</button>';
      dom.append(content, tools);
      tools.addEventListener('mousedown', (e) => {
        e.preventDefault(); e.stopPropagation(); const pos = getPos(); const cur = editor.state.doc.nodeAt(pos); if (!cur) return;
        const $p = editor.state.doc.resolve(pos); const section = $p.parent; const sectPos = $p.before();
        if (e.target.closest('.rp-add')) {
          if (section.attrs.noAdd) return;
          const copy = editor.schema.nodeFromJSON(clearCcs(cur)); const tr = editor.state.tr.insert(pos + cur.nodeSize, copy).setMeta('ccForce', true).setMeta('ccEdit', true);
          editor.view.dispatch(tr);
        } else if (e.target.closest('.rp-del')) {
          if (section.childCount <= 1) { editor.view.dispatch(editor.state.tr.replaceWith(pos, pos + cur.nodeSize, editor.schema.nodeFromJSON(clearCcs(cur))).setMeta('ccForce', true).setMeta('ccEdit', true)); return; }
          editor.view.dispatch(editor.state.tr.delete(pos, pos + cur.nodeSize).setMeta('ccForce', true).setMeta('ccEdit', true));
        }
        void sectPos;
      });
      return { dom, contentDOM: content, update: (n) => n.type.name === 'repeatItem', ignoreMutation: (m) => tools.contains(m.target) };
    };
  },
});
export const RepeatSection = Node.create({
  name: 'repeatSection',
  group: 'block',
  content: 'repeatItem+',
  defining: true,
  addAttributes() {
    return {
      title: { default: '', parseHTML: (el) => el.getAttribute('data-title') || '' },
      tag: { default: '', parseHTML: (el) => el.getAttribute('data-tag') || '' },
      noAdd: { default: false, parseHTML: (el) => el.hasAttribute('data-no-add') },
    };
  },
  parseHTML() { return [{ tag: 'div[data-repeat-section]' }]; },
  renderHTML({ node }) { const a = node.attrs; return ['div', { 'data-repeat-section': '', class: 'repeat-section', ...(a.title ? { 'data-title': a.title } : {}), ...(a.tag ? { 'data-tag': a.tag } : {}), ...(a.noAdd ? { 'data-no-add': '' } : {}) }, 0]; },
});
