import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

/* ---------- Search & replace with highlighted results ---------- */
const searchKey = new PluginKey('search');

function findMatches(doc, term, caseSensitive) {
  const out = [];
  if (!term) return out;
  const needle = caseSensitive ? term : term.toLocaleLowerCase();
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    // build text with position map for this block
    let text = '';
    const map = [];
    node.forEach((child, offset) => {
      if (child.isText) {
        for (let i = 0; i < child.text.length; i++) map.push(pos + 1 + offset + i);
        text += child.text;
      } else {
        text += '\u0000'; map.push(pos + 1 + offset);
      }
    });
    const hay = caseSensitive ? text : text.toLocaleLowerCase();
    let i = hay.indexOf(needle);
    while (i !== -1) {
      out.push({ from: map[i], to: map[i + needle.length - 1] + 1 });
      i = hay.indexOf(needle, i + Math.max(1, needle.length));
    }
    return false;
  });
  return out;
}

function refresh(editor) {
  const s = editor.storage.search;
  s.results = findMatches(editor.state.doc, s.term, s.caseSensitive);
  if (s.index >= s.results.length) s.index = 0;
}
function redraw(editor) { editor.view.dispatch(editor.state.tr.setMeta(searchKey, true)); }
function focusCurrent(editor) {
  const s = editor.storage.search;
  const r = s.results[s.index];
  if (!r) return;
  editor.commands.setTextSelection(r);
  const dom = editor.view.domAtPos(r.from);
  const el = dom.node.nodeType === 1 ? dom.node : dom.node.parentElement;
  el?.scrollIntoView({ block: 'center', behavior: 'smooth' });
}

export const search = {
  set(editor, term, caseSensitive = false) {
    const s = editor.storage.search;
    s.term = term; s.caseSensitive = caseSensitive; s.index = 0;
    refresh(editor); redraw(editor);
  },
  next(editor, dir = 1) {
    const s = editor.storage.search;
    refresh(editor);
    if (!s.results.length) return false;
    s.index = (s.index + dir + s.results.length) % s.results.length;
    redraw(editor); focusCurrent(editor);
    return true;
  },
  replaceCurrent(editor, text) {
    const s = editor.storage.search;
    refresh(editor);
    const r = s.results[s.index];
    if (!r) return false;
    const tr = editor.state.tr;
    if (text) tr.insertText(text, r.from, r.to); else tr.delete(r.from, r.to);
    editor.view.dispatch(tr);
    refresh(editor); redraw(editor); focusCurrent(editor);
    return true;
  },
  replaceAll(editor, text) {
    refresh(editor);
    const res = [...editor.storage.search.results].reverse();
    if (!res.length) return 0;
    const tr = editor.state.tr;
    res.forEach((r) => { if (text) tr.insertText(text, r.from, r.to); else tr.delete(r.from, r.to); });
    editor.view.dispatch(tr);
    refresh(editor);
    return res.length;
  },
};

export const Search = Extension.create({
  name: 'search',
  addStorage() { return { term: '', caseSensitive: false, results: [], index: 0 }; },
  addProseMirrorPlugins() {
    const editor = this.editor;
    return [new Plugin({
      key: searchKey,
      props: {
        decorations(state) {
          const s = editor.storage.search;
          if (!s.term) return null;
          const res = findMatches(state.doc, s.term, s.caseSensitive);
          s.results = res;
          return DecorationSet.create(state.doc, res.map((r, i) =>
            Decoration.inline(r.from, r.to, { class: i === s.index ? 'search-hit current' : 'search-hit' })));
        },
      },
    })];
  },
});
