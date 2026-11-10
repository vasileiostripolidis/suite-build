// Στοιχεία ελέγχου ActiveX (Microsoft Forms 2.0) μέσα στο έγγραφο: πλαίσιο ελέγχου, πλαίσιο κειμένου, κουμπί επιλογής,
// κουμπί εναλλαγής, σύνθετο πλαίσιο, πλαίσιο λίστας, κουμπί εντολής, ετικέτα. Λειτουργούν όπως στο Word
// (και τα συμβάντα τους καλούν τις μακροεντολές VBA, π.χ. CheckBox1_Click), χωρίς να εκτελείται ξένος κώδικας.
import { Node } from '@tiptap/core';
import { himToPx, pxToHim, KIND_NAME } from '../io/activex.js';

const MULTILINE = 1 << 23;
const esc = (t) => String(t ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
export const axRegistry = new Map(); // όνομα (πεζά) → { get ctl(), update(patch), fire(evt) }

function color(v, def) {
  if (v == null) return def;
  if (v & 0x80000000) return def; // χρώμα συστήματος
  const n = v & 0xffffff; return `rgb(${n & 255},${(n >> 8) & 255},${(n >> 16) & 255})`;
}

export const ActiveX = Node.create({
  name: 'activex', group: 'inline', inline: true, atom: true, selectable: true, draggable: true,
  addAttributes() { return { ctl: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-activex')); } catch { return null; } }, renderHTML: () => ({}) } }; },
  parseHTML() { return [{ tag: 'span[data-activex]' }]; },
  renderHTML({ node }) { return ['span', { 'data-activex': JSON.stringify(node.attrs.ctl || {}), class: 'ax-ctl' }, `[${node.attrs.ctl?.name || 'ActiveX'}]`]; },
  addNodeView() {
    return ({ node, getPos, editor }) => {
      let ctl = node.attrs.ctl || { kind: 'unknown', props: {} };
      const dom = document.createElement('span'); dom.className = 'ax-ctl'; dom.contentEditable = 'false';
      const update = (patch, evt) => {
        const pos = getPos(); if (typeof pos !== 'number') return;
        const next = { ...ctl, ...patch, props: { ...ctl.props, ...(patch.props || {}) }, dirty: true };
        editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ctl: next }));
        if (evt) fire(evt);
      };
      const fire = (evt) => window.__grafidaVba?.fireEvent?.(`${ctl.name}_${evt}`);
      const api = { get ctl() { return ctl; }, update: (p) => update(p), fire };
      const render = () => {
        const p = ctl.props || {}; const w = p.width ? himToPx(p.width) : null; const h = p.height ? himToPx(p.height) : null;
        const fg = color(p.foreColor, 'inherit'); const bg = color(p.backColor, '');
        dom.style.width = w ? w + 'px' : ''; dom.style.height = h ? h + 'px' : ''; dom.dataset.kind = ctl.kind; dom.title = `${ctl.name} (${KIND_NAME[ctl.kind] || 'ActiveX'})`;
        const cap = esc(p.caption ?? ''); const val = p.value ?? '';
        switch (ctl.kind) {
          case 'checkbox': case 'option': dom.innerHTML = `<label style="color:${fg};${bg ? 'background:' + bg : ''}"><input type="${ctl.kind === 'checkbox' ? 'checkbox' : 'radio'}" ${val === '1' || val === 'True' ? 'checked' : ''}${val === '' && ctl.kind === 'checkbox' && p.tripleState ? ' data-null' : ''}><span>${cap}</span></label>`; break;
          case 'toggle': dom.innerHTML = `<button type="button" class="ax-btn ${val === '1' ? 'on' : ''}" aria-pressed="${val === '1'}">${cap}</button>`; break;
          case 'button': dom.innerHTML = `<button type="button" class="ax-btn" style="color:${fg};${bg ? 'background:' + bg : ''}">${cap}</button>`; break;
          case 'label': dom.innerHTML = `<span class="ax-label" style="color:${fg};${bg ? 'background:' + bg : ''}">${cap}</span>`; break;
          case 'textbox': dom.innerHTML = (p.bits & MULTILINE) ? `<textarea style="color:${fg};${bg ? 'background:' + bg : ''}">${esc(val)}</textarea>` : `<input type="${p.passwordChar ? 'password' : 'text'}" value="${esc(val)}" style="color:${fg};${bg ? 'background:' + bg : ''}">`; break;
          case 'combobox': dom.innerHTML = `<input list="axl-${esc(ctl.name)}" value="${esc(val)}"><datalist id="axl-${esc(ctl.name)}">${(ctl.items || []).map((x) => `<option value="${esc(x)}">`).join('')}</datalist>`; break;
          case 'listbox': dom.innerHTML = `<select size="${Math.max(2, Math.floor((h || 60) / 18))}">${(ctl.items || []).map((x) => `<option ${x === val ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>`; break;
          default: dom.innerHTML = ctl.preview ? `<img src="${esc(ctl.preview)}" alt="${esc(ctl.name)}" style="width:100%;height:100%">` : `<span class="ax-unknown">${esc(ctl.name)}</span>`;
        }
        const input = dom.querySelector('input,textarea,select,button');
        if (!input) return;
        // τα στοιχεία δέχονται κλικ/πληκτρολόγηση χωρίς να τα «τρώει» ο επεξεργαστής
        for (const ev of ['mousedown', 'keydown', 'keypress', 'beforeinput', 'paste', 'click']) input.addEventListener(ev, (e) => e.stopPropagation());
        if (ctl.kind === 'checkbox') input.addEventListener('change', () => update({ props: { value: input.checked ? '1' : '0' } }, 'Click'));
        if (ctl.kind === 'option') input.addEventListener('change', () => {
          // ίδια ομάδα: απενεργοποίηση των υπολοίπων
          const g = ctl.props.groupName || ''; const tr = editor.state.tr; let changed = false;
          editor.state.doc.descendants((n, pos) => { if (n.type.name === 'activex' && n.attrs.ctl?.kind === 'option' && n.attrs.ctl.name !== ctl.name && (n.attrs.ctl.props.groupName || '') === g && n.attrs.ctl.props.value === '1') { tr.setNodeMarkup(pos, undefined, { ctl: { ...n.attrs.ctl, props: { ...n.attrs.ctl.props, value: '0' }, dirty: true } }); changed = true; } });
          if (changed) editor.view.dispatch(tr); update({ props: { value: '1' } }, 'Click');
        });
        if (ctl.kind === 'toggle') input.addEventListener('click', () => update({ props: { value: ctl.props.value === '1' ? '0' : '1' } }, 'Click'));
        if (ctl.kind === 'button') input.addEventListener('click', () => fire('Click'));
        if (ctl.kind === 'textbox' || ctl.kind === 'combobox') { input.addEventListener('change', () => update({ props: { value: input.value } }, 'Change')); }
        if (ctl.kind === 'listbox') input.addEventListener('change', () => update({ props: { value: input.value } }, 'Click'));
      };
      render();
      axRegistry.set(String(ctl.name).toLowerCase(), api);
      return {
        dom,
        update(n) { if (n.type.name !== 'activex') return false; const old = ctl; ctl = n.attrs.ctl || ctl; if (JSON.stringify(old) !== JSON.stringify(ctl)) render(); axRegistry.set(String(ctl.name).toLowerCase(), api); return true; },
        stopEvent: (e) => !!e.target.closest?.('input,textarea,select,button'),
        ignoreMutation: () => true,
        destroy() { if (axRegistry.get(String(ctl.name).toLowerCase()) === api) axRegistry.delete(String(ctl.name).toLowerCase()); },
      };
    };
  },
});

/** Νέο στοιχείο (από Προγραμματιστής → Στοιχεία ελέγχου παλαιού τύπου → ActiveX). */
export function newControl(editor, kind) {
  const names = new Set(); editor.state.doc.descendants((n) => { if (n.type.name === 'activex') names.add(n.attrs.ctl?.name); });
  const base = KIND_NAME[kind]; let i = 1; while (names.has(base + i)) i++;
  const size = { checkbox: [108, 24], option: [108, 24], toggle: [72, 24], button: [72, 24], label: [72, 18], textbox: [144, 24], combobox: [144, 24], listbox: [144, 72] }[kind] || [96, 24];
  const DS = { textbox: 1, listbox: 2, combobox: 3, checkbox: 4, option: 5, toggle: 6 };
  const props = { width: pxToHim(size[0]), height: pxToHim(size[1]), ...(DS[kind] ? { displayStyle: DS[kind], bits: 0x2c80081b >>> 0, mask: [0x80000140 | (1 << 8), kind === 'option' ? 1 : 0] } : { mask: [0, 0] }), ...(['checkbox', 'option', 'toggle', 'button', 'label'].includes(kind) ? { caption: base + i } : {}), ...(['checkbox', 'option', 'toggle'].includes(kind) ? { value: '0' } : {}), ...(kind === 'option' ? { groupName: 'Group1' } : {}) };
  if (DS[kind]) props.mask[0] |= 1; // VariousPropertyBits
  return { type: 'activex', attrs: { ctl: { kind, name: base + i, props, dirty: true, items: [] } } };
}
