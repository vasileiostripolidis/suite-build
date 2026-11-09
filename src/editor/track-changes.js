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
      move: { default: null, parseHTML: (el) => el.getAttribute('data-move') || null },
    };
  },
  parseHTML() { return [{ tag: 'ins[data-track]', priority: 1000 }]; },
  renderHTML({ HTMLAttributes: a }) {
    return ['ins', { 'data-track': '', class: 'tc-ins' + (a.move ? ' tc-move' : ''), 'data-author': a.author, 'data-date': a.date, ...(a.move ? { 'data-move': a.move } : {}), title: `${a.move ? 'Μετακίνηση (προς)' : 'Προσθήκη'}: ${a.author || ''}` }, 0];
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
      move: { default: null, parseHTML: (el) => el.getAttribute('data-move') || null },
    };
  },
  parseHTML() { return [{ tag: 'del[data-track]', priority: 1000 }]; },
  renderHTML({ HTMLAttributes: a }) {
    return ['del', { 'data-track': '', class: 'tc-del' + (a.move ? ' tc-move' : ''), 'data-author': a.author, 'data-date': a.date, ...(a.move ? { 'data-move': a.move } : {}), title: `${a.move ? 'Μετακίνηση (από)' : 'Διαγραφή'}: ${a.author || ''}` }, 0];
  },
});

/** Αλλαγή μορφοποίησης με παρακολούθηση: κρατά τι προστέθηκε/αφαιρέθηκε ώστε η απόρριψη να το επαναφέρει. */
export const FormatChange = Mark.create({
  name: 'formatChange',
  inclusive: false,
  excludes: '',
  addAttributes() {
    return {
      author: { default: '', parseHTML: (el) => el.getAttribute('data-author') || '' },
      date: { default: '', parseHTML: (el) => el.getAttribute('data-date') || '' },
      added: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-added')); } catch { return null; } } },
      removed: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-removed')); } catch { return null; } } },
    };
  },
  parseHTML() { return [{ tag: 'span[data-fmt-change]' }]; },
  renderHTML({ mark }) {
    const a = mark.attrs; const d = [...(a.added || []).map((m) => '+' + m.type), ...(a.removed || []).map((m) => '−' + m.type)].join(', ');
    return ['span', { 'data-fmt-change': '', class: 'tc-fmt', 'data-author': a.author, 'data-date': a.date, ...(a.added ? { 'data-added': JSON.stringify(a.added) } : {}), ...(a.removed ? { 'data-removed': JSON.stringify(a.removed) } : {}), title: `Μορφοποίηση (${d}): ${a.author || ''}` }, 0];
  },
});
const TRACK_IGNORE = new Set(['insertion', 'deletion', 'formatChange', 'comment', 'link']);

/** Δομικές αλλαγές: σημάδι παραγράφου (προσθήκη/διαγραφή) και γραμμές πίνακα. */
export const StructureChanges = Extension.create({
  name: 'structureChanges',
  addGlobalAttributes() {
    const attr = (k) => ({ default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-' + k)); } catch { return null; } }, renderHTML: (a) => (a[k === 'tc-para' ? 'tcPara' : 'tcRow'] ? { ['data-' + k]: JSON.stringify(a[k === 'tc-para' ? 'tcPara' : 'tcRow']), class: (k === 'tc-para' ? 'tc-para-' : 'tc-row-') + a[k === 'tc-para' ? 'tcPara' : 'tcRow'].kind } : {}) });
    return [
      { types: ['paragraph', 'heading'], attributes: { tcPara: attr('tc-para') } },
      { types: ['tableRow'], attributes: { tcRow: attr('tc-row') } },
    ];
  },
});
let moveSeq = 1; let lastCut = null;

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
          if (event.key === 'Enter' && !event.shiftKey && !event.ctrlKey && view.state.selection.empty) {
            // νέα παράγραφος με παρακολούθηση: το σημάδι της πρώτης παραγράφου είναι «προσθήκη»
            const { state } = view; const $p = state.selection.$from;
            if ($p.parent.type.name !== 'paragraph' || $p.depth !== 1) return false;
            const before = $p.before(); const tr = state.tr.split($p.pos);
            const first = tr.doc.nodeAt(before); if (first && 'tcPara' in first.attrs) tr.setNodeMarkup(before, undefined, { ...first.attrs, tcPara: { kind: 'ins', ...markAttrs() } });
            const second = tr.doc.nodeAt(before + first.nodeSize); if (second && second.attrs.tcPara) tr.setNodeMarkup(before + first.nodeSize, undefined, { ...second.attrs, tcPara: null });
            tr.setMeta(tcKey, 'skip').scrollIntoView(); view.dispatch(tr); event.preventDefault(); return true;
          }
          if (event.key !== 'Backspace' && event.key !== 'Delete') return false;
          const { state } = view;
          const sel = state.selection;
          let from = sel.from; let to = sel.to;
          if (sel.empty) {
            const $p = sel.$from;
            if (!$p.parent.isTextblock) return false;
            const text = $p.parent.textBetween(0, $p.parent.content.size, '￼', '￼');
            const off = $p.parentOffset;
            if (event.key === 'Backspace' && off === 0) {
              // ένωση παραγράφων με παρακολούθηση: διαγράφεται (σημειώνεται) το σημάδι της προηγούμενης παραγράφου
              const $b = state.doc.resolve($p.before()); const idx = $b.index(); if (idx === 0) return false;
              const prev = $b.parent.child(idx - 1); if (!prev.isTextblock || !('tcPara' in prev.attrs)) return false;
              const prevPos = $p.before() - prev.nodeSize; const tr = state.tr;
              if (prev.attrs.tcPara?.kind === 'ins') { tr.join($p.before()); tr.setMeta(tcKey, 'skip'); view.dispatch(tr); event.preventDefault(); return true; }
              tr.setNodeMarkup(prevPos, undefined, { ...prev.attrs, tcPara: { kind: 'del', ...markAttrs() } });
              tr.setSelection(TextSelection.create(tr.doc, prevPos + prev.nodeSize - 1)).setMeta(tcKey, 'skip');
              view.dispatch(tr); event.preventDefault(); return true;
            }
            if (event.key === 'Delete' && off >= $p.parent.content.size && 'tcPara' in $p.parent.attrs) {
              const $b = state.doc.resolve($p.before()); if ($b.index() >= $b.parent.childCount - 1) return false;
              const tr = state.tr.setNodeMarkup($p.before(), undefined, { ...$p.parent.attrs, tcPara: { kind: 'del', ...markAttrs() } }).setMeta(tcKey, 'skip');
              view.dispatch(tr); event.preventDefault(); return true;
            }
            if (event.key === 'Backspace') {
              if (off === 0) return false;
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
        const ranges = []; const fmt = [];
        for (const tr of trs) {
          if (tr.getMeta(tcKey) || tr.getMeta('preventTrack') || tr.getMeta('history$')) continue;
          for (const step of tr.steps) {
            const j = step.toJSON();
            if ((j.stepType === 'addMark' || j.stepType === 'removeMark') && !TRACK_IGNORE.has(j.mark?.type)) fmt.push({ from: j.from, to: j.to, kind: j.stepType === 'addMark' ? 'added' : 'removed', mark: j.mark });
          }
        }
        trs.forEach((tr, ti) => {
          if (!tr.docChanged || tr.getMeta(tcKey) || tr.getMeta('preventTrack') || tr.getMeta('history$') || tr.getMeta('pageBreakLayout')) return;
          tr.steps.forEach((step, si) => {
            step.getMap().forEach((oldS, oldE, newS, newE) => {
              if (newE <= newS) return;
              let s = newS; let e = newE;
              for (let k = si + 1; k < tr.steps.length; k++) { const m = tr.steps[k].getMap(); s = m.map(s, 1); e = m.map(e, -1); }
              for (let t = ti + 1; t < trs.length; t++) { s = trs[t].mapping.map(s, 1); e = trs[t].mapping.map(e, -1); }
              if (e > s && !(oldS === 0 && oldE === tr.docs[si].content.size)) ranges.push([s, e]);
            });
          });
        });
        // διαγραφές από αποκοπή/σύρσιμο/εντολές: το κείμενο επανέρχεται σημειωμένο ως «διαγραφή»
        const dels = []; let drop = false; let paste = false;
        trs.forEach((tr, ti) => {
          if (!tr.docChanged || tr.getMeta(tcKey) || tr.getMeta('preventTrack') || tr.getMeta('history$') || tr.getMeta('pageBreakLayout')) return;
          const ui = tr.getMeta('uiEvent'); if (ui === 'drop') drop = true; if (ui === 'paste') paste = true;
          tr.steps.forEach((step, si) => {
            if (step.from == null || step.to == null || step.to <= step.from || step.structure) return;
            if (step.from === 0 && step.to === tr.docs[si].content.size) return; // αντικατάσταση όλου του εγγράφου (άνοιγμα/νέο)
            const slice = tr.docs[si].slice(step.from, step.to); if (!slice.content.size) return;
            let txt = ''; slice.content.descendants((n) => { if (n.isText && !n.marks.some((m) => m.type.name === 'deletion')) txt += n.text; });
            let insOnly = true; slice.content.descendants((n) => { if (n.isText && !n.marks.some((m) => m.type.name === 'insertion')) insOnly = false; });
            if (insOnly || !txt) return; // ό,τι είχε προστεθεί απλώς σβήνει
            let at = step.from; for (let k = si; k < tr.steps.length; k++) at = tr.steps[k].getMap().map(at, -1);
            for (let t = ti + 1; t < trs.length; t++) at = trs[t].mapping.map(at, -1);
            dels.push({ at, slice, txt, cut: ui === 'cut' });
          });
        });
        if (!ranges.length && !fmt.length && !dels.length) return null;
        const tr = newState.tr;
        const { insertion, deletion, formatChange } = newState.schema.marks;
        // μετακίνηση: ίδιο κείμενο διαγράφεται και προστίθεται (σύρσιμο ή αποκοπή → επικόλληση)
        let moveId = null;
        const insText = ranges.map(([a, b]) => newState.doc.textBetween(a, b, '\n')).join('');
        if (dels.length && ranges.length && (drop || dels.some((d) => d.txt.trim() === insText.trim()))) moveId = 'm' + Date.now().toString(36) + (moveSeq++);
        if (!moveId && paste && lastCut && Date.now() - lastCut.t < 30 * 60000 && lastCut.txt.trim() && insText.trim() === lastCut.txt.trim()) {
          moveId = lastCut.id;
          newState.doc.descendants((n, pos) => { if (n.isText) { const d = deletion.isInSet(n.marks); if (d && d.attrs.date === lastCut.date && d.attrs.author === ext.storage.author) { tr.removeMark(pos, pos + n.nodeSize, deletion); tr.addMark(pos, pos + n.nodeSize, deletion.create({ ...d.attrs, move: moveId })); } } });
          lastCut = null;
        }
        for (const d of dels.sort((a, b) => b.at - a.at)) {
          const at = tr.mapping.map(d.at, -1); const before = tr.doc.content.size;
          tr.replace(at, at, d.slice); const len = tr.doc.content.size - before;
          const attrs = { ...markAttrs(), ...(moveId ? { move: moveId } : {}) };
          tr.doc.nodesBetween(at, at + len, (n, pos) => { if (n.isText) { const s0 = Math.max(at, pos); const e0 = Math.min(at + len, pos + n.nodeSize); if (insertion.isInSet(n.marks)) tr.removeMark(s0, e0, insertion); tr.removeMark(s0, e0, deletion); tr.addMark(s0, e0, deletion.create(attrs)); } });
          if (d.cut && !moveId) { const id = 'm' + Date.now().toString(36) + (moveSeq++); lastCut = { txt: d.txt, t: Date.now(), id, date: attrs.date }; }
        }
        for (let i = 0; i < ranges.length; i++) ranges[i] = [tr.mapping.map(ranges[i][0], 1), tr.mapping.map(ranges[i][1], -1)];
        if (moveId) for (const [s0, e0] of ranges) { if (e0 > s0) { tr.removeMark(s0, e0, deletion); tr.removeMark(s0, e0, insertion); tr.addMark(s0, e0, insertion.create({ ...markAttrs(), move: moveId })); } }
        if (moveId) ranges.length = 0;
        for (const [s, e] of ranges) {
          tr.removeMark(s, e, deletion);
          tr.addMark(s, e, insertion.create(markAttrs()));
        }
        if (formatChange) for (const f of fmt) {
          // σε κείμενο που είναι ήδη «προσθήκη» δεν χρειάζεται σημείωση μορφοποίησης
          newState.doc.nodesBetween(f.from, f.to, (node, pos) => {
            if (!node.isText || insertion.isInSet(node.marks)) return;
            const s = Math.max(f.from, pos); const e = Math.min(f.to, pos + node.nodeSize);
            const prev = formatChange.isInSet(node.marks)?.attrs || {};
            const other = f.kind === 'added' ? 'removed' : 'added';
            // αν ακυρώνει προηγούμενη αλλαγή, αφαιρείται από την άλλη λίστα
            const oList = (prev[other] || []).filter((m) => m.type !== f.mark.type);
            const list = (prev[other] || []).some((m) => m.type === f.mark.type) ? (prev[f.kind] || []) : [...(prev[f.kind] || []).filter((m) => m.type !== f.mark.type), f.mark];
            const attrs = { ...markAttrs(), added: f.kind === 'added' ? list : oList, removed: f.kind === 'removed' ? list : oList };
            if (!attrs.added.length) attrs.added = null; if (!attrs.removed.length) attrs.removed = null;
            tr.removeMark(s, e, formatChange);
            if (attrs.added || attrs.removed) tr.addMark(s, e, formatChange.create(attrs));
          });
        }
        tr.setMeta(tcKey, 'skip');
        tr.setMeta('addToHistory', true);
        return tr;
      },
    })];
  },
});

/** Αποδοχή ή απόρριψη αλλαγών σε [from,to] (ή σε όλο το έγγραφο). */
export function resolveChanges(editor, accept, range = null, authors = null) {
  const { state } = editor;
  const { insertion, deletion, formatChange } = state.schema.marks;
  const from = range ? range.from : 0;
  const to = range ? range.to : state.doc.content.size;
  const tr = state.tr;
  const del = []; const unmark = []; const fmts = [];
  const ok = (m) => !authors || authors.has(m.attrs.author || '');
  state.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText) return;
    const s = Math.max(from, pos); const e = Math.min(to, pos + node.nodeSize);
    const ins = insertion.isInSet(node.marks); const dl = deletion.isInSet(node.marks); const fc = formatChange && formatChange.isInSet(node.marks);
    if (ins && ok(ins)) (accept ? unmark : del).push([s, e, insertion]);
    if (dl && ok(dl)) (accept ? del : unmark).push([s, e, deletion]);
    if (fc && ok(fc)) fmts.push([s, e, fc]);
  });
  for (const [s, e, fc] of fmts) {
    tr.removeMark(s, e, formatChange);
    if (!accept) {
      for (const m of fc.attrs.added || []) { const t = state.schema.marks[m.type]; if (t) tr.removeMark(s, e, t); }
      for (const m of fc.attrs.removed || []) { try { tr.addMark(s, e, state.schema.markFromJSON(m)); } catch { /* */ } }
    }
  }
  for (const [s, e, m] of unmark) tr.removeMark(s, e, m);
  for (const [s, e] of del.sort((a, b) => b[0] - a[0])) tr.delete(s, e);
  // δομικές αλλαγές
  const joins = []; const rowsDel = []; let structural = 0;
  tr.doc.descendants((n, pos) => {
    if (pos < tr.mapping.map(from) - 1 || pos > tr.mapping.map(to)) return n.type.name !== 'paragraph';
    const tp = n.attrs?.tcPara; const tw = n.attrs?.tcRow;
    if (tp && ok({ attrs: tp })) { structural++; tr.setNodeMarkup(pos, undefined, { ...n.attrs, tcPara: null }); if ((tp.kind === 'del') === accept) joins.push(pos + n.nodeSize); }
    if (tw && ok({ attrs: tw })) { structural++; if ((tw.kind === 'del') === accept) rowsDel.push([pos, n.nodeSize]); else tr.setNodeMarkup(pos, undefined, { ...n.attrs, tcRow: null }); }
    return true;
  });
  const base = tr.steps.length;
  for (const [pos, size] of rowsDel.sort((a, b) => b[0] - a[0])) { const $r = tr.doc.resolve(pos); if ($r.parent.childCount > 1) tr.delete(pos, pos + size); else tr.delete($r.before(), $r.after()); }
  for (const j of joins.sort((a, b) => b - a)) {
    const mp = tr.mapping.slice(base).map(j); const $e = tr.doc.resolve(mp); const n = $e.nodeBefore;
    // κενή παράγραφος (όλο το περιεχόμενο αφαιρέθηκε) → αφαιρείται ολόκληρη, μαζί με κενούς γονείς (π.χ. στοιχείο λίστας)
    if (n && n.isTextblock && n.content.size === 0) {
      let a = mp - n.nodeSize; let b = mp; let d = $e.depth;
      while (d > 0 && $e.node(d).childCount === 1 && !/^(tableCell|tableHeader|doc)$/.test($e.node(d).type.name) && $e.node(d - 1).childCount > 1) { a = $e.before(d); b = $e.after(d); d--; if ($e.node(d).childCount !== 1) break; }
      if ($e.node(d).childCount > 1 || a !== mp - n.nodeSize) { try { tr.delete(a, b); continue; } catch { /* */ } }
    }
    try { tr.join(mp); } catch { /* */ }
  }
  tr.setMeta(tcKey, 'skip');
  editor.view.dispatch(tr);
  return del.length + unmark.length + fmts.length + structural;
}

/** Επιστρέφει τις περιοχές αλλαγών με τη σειρά. */
export function listChanges(doc) {
  const out = [];
  doc.descendants((node, pos) => {
    if (node.attrs?.tcPara) out.push({ from: pos + node.nodeSize - 1, to: pos + node.nodeSize - 1, type: node.attrs.tcPara.kind === 'ins' ? 'paraInsert' : 'paraDelete', author: node.attrs.tcPara.author, date: node.attrs.tcPara.date });
    if (node.attrs?.tcRow) out.push({ from: pos + 1, to: pos + node.nodeSize - 1, type: node.attrs.tcRow.kind === 'ins' ? 'rowInsert' : 'rowDelete', author: node.attrs.tcRow.author, date: node.attrs.tcRow.date });
    if (!node.isText) return;
    const m = node.marks.find((x) => x.type.name === 'insertion' || x.type.name === 'deletion' || x.type.name === 'formatChange');
    if (!m) return;
    const last = out[out.length - 1];
    if (last && last.to === pos && last.type === m.type.name) last.to = pos + node.nodeSize;
    else out.push({ from: pos, to: pos + node.nodeSize, type: m.type.name, author: m.attrs.author, date: m.attrs.date });
  });
  return out;
}

/** Διαγραφή/προσθήκη γραμμής πίνακα με παρακολούθηση. */
export function trackRowChange(editor, kind) {
  const { state } = editor; const $p = state.selection.$from; let d = $p.depth; while (d > 0 && $p.node(d).type.name !== 'tableRow') d--; if (!d) return false;
  const row = $p.node(d); const pos = $p.before(d); const attrs = { author: editor.storage.trackChanges.author, date: nowIso() };
  const tr = state.tr; const { deletion } = state.schema.marks;
  if (kind === 'del') { tr.setNodeMarkup(pos, undefined, { ...row.attrs, tcRow: { kind: 'del', ...attrs } }); row.descendants((n, o) => { if (n.isText) tr.addMark(pos + 1 + o, pos + 1 + o + n.nodeSize, deletion.create(attrs)); }); }
  tr.setMeta(tcKey, 'skip'); editor.view.dispatch(tr); return true;
}
export function markNewRows(editor, before) {
  // μετά από «εισαγωγή γραμμής»: οι γραμμές που δεν υπήρχαν σημειώνονται ως προσθήκη
  const tr = editor.state.tr; const attrs = { author: editor.storage.trackChanges.author, date: nowIso() }; let n = 0;
  editor.state.doc.descendants((node, pos) => { if (node.type.name === 'tableRow' && !before.has(node) && !node.attrs.tcRow) { tr.setNodeMarkup(pos, undefined, { ...node.attrs, tcRow: { kind: 'ins', ...attrs } }); n++; } return node.type.name !== 'paragraph'; });
  if (n) { tr.setMeta(tcKey, 'skip'); editor.view.dispatch(tr); }
}
