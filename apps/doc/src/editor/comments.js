// Σχόλια ως σημάνσεις κειμένου.
import { Mark } from '@tiptap/core';
import { uid, nowIso } from './util.js';

export const Comment = Mark.create({
  name: 'comment',
  inclusive: false,
  excludes: '',
  addAttributes() {
    return {
      id: { default: null, parseHTML: (el) => el.getAttribute('data-comment-id') },
      author: { default: '', parseHTML: (el) => el.getAttribute('data-comment-author') || '' },
      date: { default: '', parseHTML: (el) => el.getAttribute('data-comment-date') || '' },
      text: { default: '', parseHTML: (el) => el.getAttribute('data-comment-text') || '' },
      resolved: { default: false, parseHTML: (el) => el.hasAttribute('data-comment-resolved') },
      replies: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-comment-replies')); } catch { return null; } } },
    };
  },
  parseHTML() { return [{ tag: 'span[data-comment-id]' }]; },
  renderHTML({ mark }) {
    const a = mark.attrs;
    return ['span', { class: 'comment-mark' + (a.resolved ? ' resolved' : ''), 'data-comment-id': a.id, 'data-comment-author': a.author, 'data-comment-date': a.date, 'data-comment-text': a.text, ...(a.resolved ? { 'data-comment-resolved': '' } : {}), ...(a.replies?.length ? { 'data-comment-replies': JSON.stringify(a.replies) } : {}) }, 0];
  },
});

export function listComments(doc) {
  const map = new Map();
  doc.descendants((node, pos) => {
    if (!node.isText) return;
    for (const m of node.marks) {
      if (m.type.name !== 'comment') continue;
      const c = map.get(m.attrs.id);
      if (c) c.to = pos + node.nodeSize;
      else map.set(m.attrs.id, { ...m.attrs, from: pos, to: pos + node.nodeSize });
    }
  });
  return [...map.values()];
}

export function addComment(editor, text, author) {
  const { from, to, empty } = editor.state.selection;
  if (empty) return null;
  const id = uid();
  editor.chain().focus().setMark('comment', { id, author, date: nowIso(), text }).setTextSelection(to).run();
  return id;
}

export function updateComment(editor, id, patch) {
  const { state } = editor;
  const tr = state.tr;
  const type = state.schema.marks.comment;
  state.doc.descendants((node, pos) => {
    if (!node.isText) return;
    const m = node.marks.find((x) => x.type === type && x.attrs.id === id);
    if (!m) return;
    tr.removeMark(pos, pos + node.nodeSize, m);
    if (patch) tr.addMark(pos, pos + node.nodeSize, type.create({ ...m.attrs, ...patch }));
  });
  tr.setMeta('preventTrack', true);
  editor.view.dispatch(tr);
}
