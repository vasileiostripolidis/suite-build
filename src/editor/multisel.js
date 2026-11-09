// Πολλαπλή (μη συνεχόμενη) επιλογή και επιλογή στήλης, όπως στο Word.
// Οι επιπλέον περιοχές κρατιούνται στην κατάσταση του plugin (αντιστοιχίζονται σε κάθε αλλαγή) και φαίνονται ως επισήμανση.
// Η μορφοποίηση που εφαρμόζεται στην κύρια επιλογή (σημάδια/χαρακτηριστικά παραγράφου) αντιγράφεται και στις επιπλέον περιοχές·
// Delete/Backspace διαγράφουν όλες τις περιοχές· η αντιγραφή/αποκοπή παίρνει όλες τις περιοχές.
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { AddMarkStep, RemoveMarkStep, ReplaceAroundStep, AttrStep } from '@tiptap/pm/transform';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

export const multiKey = new PluginKey('multiSel');
const norm = (rs) => rs.filter((r) => r.to > r.from).sort((a, b) => a.from - b.from);

export function extraRanges(state) { return multiKey.getState(state)?.ranges || []; }
export function setExtraRanges(view, ranges, mode = 'multi') { view.dispatch(view.state.tr.setMeta(multiKey, { ranges: norm(ranges), mode }).setMeta('addToHistory', false)); }
export function clearExtra(view) { if (extraRanges(view.state).length) setExtraRanges(view, []); }
/** Όλες οι περιοχές (επιπλέον + κύρια), σε σειρά εγγράφου. */
export function allRanges(state) { const s = state.selection; return norm([...extraRanges(state), ...(s.empty ? [] : [{ from: s.from, to: s.to }])]); }

export const MultiSelection = Extension.create({
  name: 'multiSelection',
  addProseMirrorPlugins() {
    let replaying = false;
    return [new Plugin({
      key: multiKey,
      state: {
        init: () => ({ ranges: [], mode: 'multi' }),
        apply(tr, v) {
          const m = tr.getMeta(multiKey); if (m) return { ranges: m.ranges, mode: m.mode || 'multi' };
          if (!v.ranges.length || !tr.docChanged) return v;
          return { ...v, ranges: norm(v.ranges.map((r) => ({ from: tr.mapping.map(r.from, 1), to: tr.mapping.map(r.to, -1) }))) };
        },
      },
      props: {
        decorations(state) {
          const rs = extraRanges(state); if (!rs.length) return null;
          return DecorationSet.create(state.doc, rs.map((r) => Decoration.inline(r.from, r.to, { class: 'multi-sel' })));
        },
        handleKeyDown(view, e) {
          const rs = extraRanges(view.state); if (!rs.length) return false;
          if (e.key === 'Escape') { clearExtra(view); return true; }
          if (e.key === 'Delete' || e.key === 'Backspace') {
            const all = allRanges(view.state); const tr = view.state.tr;
            for (const r of [...all].reverse()) tr.delete(r.from, r.to);
            tr.setMeta(multiKey, { ranges: [] }); view.dispatch(tr); return true;
          }
          // πληκτρολόγηση/βελάκια: η πολλαπλή επιλογή τελειώνει (όπως στο Word αντικαθίσταται μόνο η κύρια)
          if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) { setExtraRanges(view, []); return false; }
          if (/^Arrow|^Home$|^End$|^Page/.test(e.key) && !e.shiftKey) setExtraRanges(view, []);
          return false;
        },
        handleDOMEvents: {
          copy: (view, e) => copyAll(view, e, false),
          cut: (view, e) => copyAll(view, e, true),
        },
      },
      // η μορφοποίηση της κύριας επιλογής εφαρμόζεται και στις επιπλέον περιοχές
      appendTransaction(trs, _old, state) {
        if (replaying) return null; const rs = extraRanges(state); if (!rs.length) return null;
        const marks = []; const attrs = [];
        for (const tr of trs) {
          if (tr.getMeta(multiKey) || tr.getMeta('multiReplay')) continue;
          for (const st of tr.steps) {
            if (st instanceof AddMarkStep) marks.push(['add', st.mark]);
            else if (st instanceof RemoveMarkStep) marks.push(['remove', st.mark]);
            else if (st instanceof AttrStep) attrs.push(st);
            else if (st instanceof ReplaceAroundStep && st.structure && st.slice.content.childCount === 1) { /* setNodeMarkup */ const n = st.slice.content.firstChild; if (n?.isTextblock) attrs.push({ node: n }); }
          }
        }
        if (!marks.length && !attrs.length) return null;
        const tr = state.tr.setMeta('multiReplay', true); replaying = true;
        try {
          for (const r of rs) {
            for (const [kind, mk] of marks) { if (kind === 'add') tr.addMark(r.from, r.to, mk); else tr.removeMark(r.from, r.to, mk.type); }
            if (attrs.length) {
              const last = attrs[attrs.length - 1];
              tr.doc.nodesBetween(r.from, r.to, (n, pos) => {
                if (!n.isTextblock) return true;
                if (last.node) { if (last.node.type === n.type || last.node.type.name === 'heading' || n.type.name === 'paragraph') tr.setNodeMarkup(pos, last.node.type, { ...n.attrs, ...last.node.attrs }); }
                else if (last.attr) tr.setNodeAttribute(pos, last.attr, last.value);
                return false;
              });
            }
          }
        } finally { replaying = false; }
        return tr;
      },
    })];
  },
});

function copyAll(view, e, cut) {
  const all = allRanges(view.state); if (all.length < 2) return false;
  const st = multiKey.getState(view.state); const sep = st.mode === 'column' ? '\n' : '\n';
  const text = all.map((r) => view.state.doc.textBetween(r.from, r.to, '\n')).join(sep);
  const html = all.map((r) => { const d = document.createElement('div'); d.appendChild(view.serializeForClipboard(view.state.doc.slice(r.from, r.to)).dom); return `<p>${d.innerHTML.replace(/^<p[^>]*>|<\/p>$/g, '')}</p>`; }).join('');
  e.clipboardData.setData('text/plain', text); e.clipboardData.setData('text/html', html); e.preventDefault();
  if (cut) { const tr = view.state.tr; for (const r of [...all].reverse()) tr.delete(r.from, r.to); tr.setMeta(multiKey, { ranges: [] }); view.dispatch(tr); }
  return true;
}

/* ---------------- ποντίκι ---------------- */
/** Ctrl+σύρσιμο: προσθήκη περιοχής. Alt+σύρσιμο: επιλογή στήλης. Ctrl+κλικ χωρίς σύρσιμο: πρόταση (callback). */
export function attachMouse(view, { onCtrlClick } = {}) {
  view.dom.addEventListener('mousedown', (e) => {
    if (e.button !== 0) return;
    const ctrl = (e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey; const alt = e.altKey && !e.ctrlKey && !e.metaKey;
    if (!ctrl && !alt) { if (!e.shiftKey && extraRanges(view.state).length) clearExtra(view); return; }
    if (ctrl && e.target.closest('a')) return;
    const start = view.posAtCoords({ left: e.clientX, top: e.clientY }); if (!start) return;
    e.preventDefault(); e.stopImmediatePropagation(); view.focus();
    const keep = view.state.selection.empty ? extraRanges(view.state) : [...extraRanges(view.state), { from: view.state.selection.from, to: view.state.selection.to }];
    const x0 = e.clientX; const y0 = e.clientY; let moved = false;
    const move = (ev) => {
      if (!moved && Math.hypot(ev.clientX - x0, ev.clientY - y0) < 4) return; moved = true;
      if (ctrl) {
        const h = view.posAtCoords({ left: ev.clientX, top: ev.clientY }); if (!h) return;
        const tr = view.state.tr.setSelection(TextSelection.create(view.state.doc, start.pos, h.pos)).setMeta(multiKey, { ranges: norm(keep), mode: 'multi' }); view.dispatch(tr);
      } else {
        const rs = columnRanges(view, x0, y0, ev.clientX, ev.clientY); if (!rs.length) return;
        const main = rs.pop(); const tr = view.state.tr.setSelection(TextSelection.create(view.state.doc, main.from, main.to)).setMeta(multiKey, { ranges: rs, mode: 'column' }); view.dispatch(tr);
      }
    };
    const up = () => {
      document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up);
      if (!moved && ctrl) onCtrlClick?.(e, keep);
    };
    document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
  }, true);
}

/** Περιοχές κειμένου ανά γραμμή μέσα στο ορθογώνιο (x1,y1)-(x2,y2). */
export function columnRanges(view, x1, y1, x2, y2) {
  const L = Math.min(x1, x2); const R = Math.max(x1, x2); const T = Math.min(y1, y2); const B = Math.max(y1, y2);
  const out = []; let y = T; let guard = 0; let lastLineTop = -1;
  while (y <= B && guard++ < 2000) {
    const a = view.posAtCoords({ left: L, top: y }); const b = view.posAtCoords({ left: R, top: y });
    if (a && b) {
      let ca; try { ca = view.coordsAtPos(a.pos); } catch { ca = null; }
      const lt = ca ? Math.round(ca.top) : y;
      if (lt !== lastLineTop) {
        lastLineTop = lt;
        const $a = view.state.doc.resolve(a.pos); const $b = view.state.doc.resolve(b.pos);
        if ($a.parent === $b.parent && $a.parent.isTextblock && b.pos > a.pos) out.push({ from: a.pos, to: b.pos });
      }
      const lh = ca ? Math.max(8, ca.bottom - ca.top) : 14; y += Math.max(4, lh * 0.6);
    } else y += 6;
  }
  // κάθε γραμμή μία φορά
  const seen = new Set(); return out.filter((r) => { const k = r.from + ':' + r.to; if (seen.has(k)) return false; seen.add(k); return true; });
}
