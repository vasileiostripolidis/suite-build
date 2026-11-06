// Παρακολούθηση αλλαγών: σημάνσεις προσθήκης/διαγραφής, αποδοχή & απόρριψη.
import { Extension, Mark } from '@tiptap/core';
import { PluginKey, Plugin, TextSelection } from '@tiptap/pm/state';
import { nowIso } from './util.js';

export const Insertion = Mark.create({
  name: 'insertion',
  inclusive: false,
  excludes: 'deletion',
  addAttributes() {
    return {
      author: { default: '', parseHTML: (el) => el.getAttribute('data-author') || '' },
      date: { default: '', parseHTML: (el) => el.getAttribute('data-date') || '' },
    };
  },
  parseHTML() { return [{ tag: 'ins[data-track]', priority: 1000 }]; },
  renderHTML({ HTMLAttributes: a }) {
    return ['ins', { 'data-track': '', class: 'tc-ins', 'data-author': a.author, 'data-date': a.date, title: `Προσθήκη: ${a.author || ''}` }, 0];
  },
});

export const Deletion = Mark.create({
  name: 'deletion',
  inclusive: false,
  excludes: 'insertion',
  addAttributes() {
    return {
      author: { default: '', parseHTML: (el) => el.getAttribute('data-author') || '' },
      date: { default: '', parseHTML: (el) => el.getAttribute('data-date') || '' },
    };
  },
  parseHTML() { return [{ tag: 'del[data-track]', priority: 1000 }]; },
  renderHTML({ HTMLAttributes: a }) {
    return ['del', { 'data-track': '', class: 'tc-del', 'data-author': a.author, 'data-date': a.date, title: `Διαγραφή: ${a.author || ''}` }, 0];
  },
});

const tcKey = new PluginKey('trackChanges');

export const TrackChanges = Extension.create({
  name: 'trackChanges',
  addStorage() { return { enabled: false, author: 'Χρήστης' }; },

  addProseMirrorPlugins() {
    const ext = this;
    const markAttrs = () => ({ author: ext.storage.author, date: nowIso() });

    // Διαγραφή με παρακολούθηση: το κείμενο που είχε προστεθεί σβήνεται, το υπόλοιπο σημειώνεται ως διαγραμμένο.
    const trackDelete = (state, from, to, tr = state.tr) => {
      const { insertion, deletion } = state.schema.marks;
      const toRemove = [];
      state.doc.nodesBetween(from, to, (node, pos) => {
        if (!node.isText) return;
        const s = Math.max(from, pos); const e = Math.min(to, pos + node.nodeSize);
        if (insertion.isInSet(node.marks)) toRemove.push([s, e]);
        else if (!deletion.isInSet(node.marks)) tr.addMark(s, e, deletion.create(markAttrs()));
      });
      for (const [s, e] of toRemove.reverse()) tr.delete(tr.mapping.map(s), tr.mapping.map(e, -1));
      return tr;
    };

    return [new Plugin({
      key: tcKey,
      props: {
        handleKeyDown(view, event) {
          if (!ext.storage.enabled) return false;
          if (event.key !== 'Backspace' && event.key !== 'Delete') return false;
          const { state } = view;
          const sel = state.selection;
          let from = sel.from; let to = sel.to;
          if (sel.empty) {
            const $p = sel.$from;
            if (!$p.parent.isTextblock) return false;
            const text = $p.parent.textBetween(0, $p.parent.content.size, '￼', '￼');
            const off = $p.parentOffset;
            if (event.key === 'Backspace') {
              if (off === 0) return false; // ένωση παραγράφων: χωρίς παρακολούθηση
              let n = 1;
              if (event.ctrlKey) { const m = text.slice(0, off).match(/(\S+\s*|\s+)$/); n = m ? m[0].length : 1; }
              from = sel.from - n; to = sel.from;
            } else {
              if (off >= $p.parent.content.size) return false;
              let n = 1;
              if (event.ctrlKey) { const m = text.slice(off).match(/^(\s*\S+|\s+)/); n = m ? m[0].length : 1; }
              from = sel.from; to = sel.from + n;
            }
          }
          const tr = trackDelete(state, from, to);
          const target = event.key === 'Backspace' ? tr.mapping.map(from, -1) : tr.mapping.map(to, 1);
          tr.setSelection(TextSelection.create(tr.doc, Math.min(target, tr.doc.content.size)));
          tr.setMeta(tcKey, 'skip');
          view.dispatch(tr.scrollIntoView());
          event.preventDefault();
          return true;
        },
        handleTextInput(view, from, to, text) {
          if (!ext.storage.enabled || from === to) return false;
          const { state } = view;
          const tr = trackDelete(state, from, to);
          const at = tr.mapping.map(to, 1);
          tr.insert(at, state.schema.text(text, [state.schema.marks.insertion.create(markAttrs())]));
          tr.setSelection(TextSelection.create(tr.doc, at + text.length));
          tr.setMeta(tcKey, 'skip');
          view.dispatch(tr);
          return true;
        },
      },
      // Ό,τι προστίθεται (πληκτρολόγηση, επικόλληση) σημειώνεται ως προσθήκη.
      appendTransaction(trs, oldState, newState) {
        if (!ext.storage.enabled) return null;
        const ranges = [];
        trs.forEach((tr, ti) => {
          if (!tr.docChanged || tr.getMeta(tcKey) || tr.getMeta('preventTrack') || tr.getMeta('history$') || tr.getMeta('pageBreakLayout')) return;
          tr.steps.forEach((step, si) => {
            step.getMap().forEach((oldS, oldE, newS, newE) => {
              if (newE <= newS) return;
              let s = newS; let e = newE;
              for (let k = si + 1; k < tr.steps.length; k++) { const m = tr.steps[k].getMap(); s = m.map(s, 1); e = m.map(e, -1); }
              for (let t = ti + 1; t < trs.length; t++) { s = trs[t].mapping.map(s, 1); e = trs[t].mapping.map(e, -1); }
              if (e > s) ranges.push([s, e]);
            });
          });
        });
        if (!ranges.length) return null;
        const tr = newState.tr;
        const { insertion, deletion } = newState.schema.marks;
        for (const [s, e] of ranges) {
          tr.removeMark(s, e, deletion);
          tr.addMark(s, e, insertion.create(markAttrs()));
        }
        tr.setMeta(tcKey, 'skip');
        tr.setMeta('addToHistory', true);
        return tr;
      },
    })];
  },
});

/** Αποδοχή ή απόρριψη αλλαγών σε [from,to] (ή σε όλο το έγγραφο). */
export function resolveChanges(editor, accept, range = null) {
  const { state } = editor;
  const { insertion, deletion } = state.schema.marks;
  const from = range ? range.from : 0;
  const to = range ? range.to : state.doc.content.size;
  const tr = state.tr;
  const del = []; const unmark = [];
  state.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText) return;
    const s = Math.max(from, pos); const e = Math.min(to, pos + node.nodeSize);
    const ins = insertion.isInSet(node.marks); const dl = deletion.isInSet(node.marks);
    if (ins) (accept ? unmark : del).push([s, e, insertion]);
    if (dl) (accept ? del : unmark).push([s, e, deletion]);
  });
  for (const [s, e, m] of unmark) tr.removeMark(s, e, m);
  for (const [s, e] of del.sort((a, b) => b[0] - a[0])) tr.delete(s, e);
  tr.setMeta(tcKey, 'skip');
  editor.view.dispatch(tr);
  return del.length + unmark.length;
}

/** Επιστρέφει τις περιοχές αλλαγών με τη σειρά. */
export function listChanges(doc) {
  const out = [];
  doc.descendants((node, pos) => {
    if (!node.isText) return;
    const m = node.marks.find((x) => x.type.name === 'insertion' || x.type.name === 'deletion');
    if (!m) return;
    const last = out[out.length - 1];
    if (last && last.to === pos && last.type === m.type.name) last.to = pos + node.nodeSize;
    else out.push({ from: pos, to: pos + node.nodeSize, type: m.type.name, author: m.attrs.author, date: m.attrs.date });
  });
  return out;
}
