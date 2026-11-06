// Επιπλέον δυνατότητες: παρακολούθηση αλλαγών, σχόλια, υποσημειώσεις, στήλες, πίνακας περιεχομένων, αλλαγή σελίδας.
import { Extension, Mark, Node, mergeAttributes } from '@tiptap/core';
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

const uid = () => Math.random().toString(36).slice(2, 10);
const nowIso = () => new Date().toISOString().replace(/\.\d+Z$/, 'Z');

/* =====================================================================
   Παρακολούθηση αλλαγών
   ===================================================================== */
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

/* =====================================================================
   Σχόλια
   ===================================================================== */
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
    };
  },
  parseHTML() { return [{ tag: 'span[data-comment-id]' }]; },
  renderHTML({ HTMLAttributes: a }) {
    return ['span', { class: 'comment-mark', 'data-comment-id': a.id, 'data-comment-author': a.author, 'data-comment-date': a.date, 'data-comment-text': a.text }, 0];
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

/* =====================================================================
   Υποσημειώσεις
   ===================================================================== */
export const Footnote = Node.create({
  name: 'footnote',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return { text: { default: '', parseHTML: (el) => el.getAttribute('data-text') || el.getAttribute('title') || '' } };
  },
  parseHTML() { return [{ tag: 'sup[data-footnote]', priority: 1000 }]; },
  renderHTML({ HTMLAttributes }) {
    return ['sup', { 'data-footnote': '', class: 'footnote-ref', 'data-text': HTMLAttributes.text, title: HTMLAttributes.text }];
  },
  addProseMirrorPlugins() {
    // λίστα υποσημειώσεων στο τέλος του εγγράφου
    return [new Plugin({
      props: {
        decorations(state) {
          const notes = [];
          state.doc.descendants((n) => { if (n.type.name === 'footnote') notes.push(n.attrs.text); });
          if (!notes.length) return null;
          const w = Decoration.widget(state.doc.content.size, () => {
            const el = document.createElement('div');
            el.className = 'footnotes';
            el.contentEditable = 'false';
            el.innerHTML = '<hr>' + notes.map((t, i) => `<div><sup>${i + 1}</sup> ${t.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</div>`).join('');
            return el;
          }, { side: 1, key: 'fn-' + notes.join('|').length + '-' + notes.length });
          return DecorationSet.create(state.doc, [w]);
        },
      },
    })];
  },
});

/* =====================================================================
   Στήλες κειμένου
   ===================================================================== */
export const Columns = Node.create({
  name: 'columns',
  group: 'block',
  content: 'block+',
  defining: true,
  addAttributes() {
    return { count: { default: 2, parseHTML: (el) => +el.getAttribute('data-columns') || 2 } };
  },
  parseHTML() { return [{ tag: 'div[data-columns]' }]; },
  renderHTML({ HTMLAttributes }) {
    return ['div', mergeAttributes({ 'data-columns': HTMLAttributes.count, class: 'columns-block', style: `column-count:${HTMLAttributes.count}` }), 0];
  },
});

export function setColumns(editor, count) {
  const { state } = editor;
  const $f = state.selection.$from;
  for (let d = $f.depth; d > 0; d--) {
    const n = $f.node(d);
    if (n.type.name === 'columns') {
      const pos = $f.before(d);
      if (count <= 1) {
        editor.chain().focus().command(({ tr }) => { tr.replaceWith(pos, pos + n.nodeSize, n.content); return true; }).run();
      } else {
        editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { count }); return true; }).run();
      }
      return;
    }
  }
  if (count > 1) editor.chain().focus().wrapIn('columns', { count }).run();
}

/* =====================================================================
   Πίνακας περιεχομένων (ενημερώνεται αυτόματα)
   ===================================================================== */
export const TableOfContents = Node.create({
  name: 'toc',
  group: 'block',
  atom: true,
  selectable: true,
  addAttributes() { return { maxLevel: { default: 3, parseHTML: (el) => +el.getAttribute('data-max') || 3 } }; },
  parseHTML() { return [{ tag: 'div[data-toc]' }]; },
  renderHTML({ HTMLAttributes }) { return ['div', { 'data-toc': '', 'data-max': HTMLAttributes.maxLevel, class: 'toc' }]; },
  addNodeView() {
    return ({ editor, node }) => {
      const dom = document.createElement('div');
      dom.className = 'toc';
      dom.setAttribute('data-toc', '');
      dom.contentEditable = 'false';
      const render = () => {
        const items = [];
        editor.state.doc.descendants((n, pos) => {
          if (n.type.name === 'heading' && n.attrs.level <= (node.attrs.maxLevel || 3) && n.textContent.trim()) items.push({ level: n.attrs.level, text: n.textContent, pos });
        });
        dom.innerHTML = '<div class="toc-title">Πίνακας περιεχομένων</div>' + (items.length
          ? items.map((i) => `<a class="toc-l${i.level}" data-pos="${i.pos}"><span class="t"></span><span class="dots"></span><span class="pg"></span></a>`).join('')
          : '<div class="toc-empty">Πρόσθεσε επικεφαλίδες (Επικεφ. 1–3) για να εμφανιστούν εδώ.</div>');
        setTimeout(() => {
          const st = editor.storage.PaginationPlus || {};
          const stride = (st.pageHeight || 1123) + (st.pageGap ?? 28);
          const root = editor.view.dom; const rr = root.getBoundingClientRect();
          const scale = rr.height / (root.offsetHeight || 1) || 1;
          dom.querySelectorAll('a').forEach((a, k) => {
            const nd = editor.view.nodeDOM(items[k].pos);
            if (!nd || !nd.getBoundingClientRect) return;
            const top = (nd.getBoundingClientRect().top - rr.top) / scale;
            a.querySelector('.pg').textContent = String(Math.floor(top / stride) + 1);
          });
        }, 120);
        dom.querySelectorAll('a').forEach((a, k) => {
          a.querySelector('.t').textContent = items[k].text;
          a.onclick = (e) => {
            e.preventDefault();
            const p = +a.dataset.pos + 1;
            editor.chain().focus().setTextSelection(p).run();
            editor.view.domAtPos(p).node.parentElement?.scrollIntoView({ block: 'center', behavior: 'smooth' });
          };
        });
      };
      render();
      const onUpd = () => render();
      const onTr = ({ transaction }) => { if (transaction.getMeta('tocRefresh')) render(); };
      editor.on('update', onUpd); editor.on('transaction', onTr);
      return { dom, destroy: () => { editor.off('update', onUpd); editor.off('transaction', onTr); }, ignoreMutation: () => true };
    };
  },
});

/* =====================================================================
   Αλλαγή σελίδας: γεμίζει τον χώρο μέχρι το τέλος της σελίδας
   ===================================================================== */
export const PageBreak = Node.create({
  name: 'pageBreak',
  group: 'block',
  atom: true,
  selectable: true,
  parseHTML() { return [{ tag: 'div.page-break' }, { tag: 'div[data-page-break]' }]; },
  renderHTML() { return ['div', { class: 'page-break', 'data-page-break': '' }]; },
  addCommands() {
    return {
      setPageBreak: () => ({ chain }) => chain().insertContent({ type: this.name }).createParagraphNear().run(),
    };
  },
  addKeyboardShortcuts() { return { 'Mod-Enter': () => this.editor.commands.setPageBreak() }; },
});

let layoutQueued = false;
/** Υπολογίζει το ύψος κάθε αλλαγής σελίδας ώστε το επόμενο κείμενο να ξεκινά σε νέα σελίδα. */
export function layoutPageBreaks(editor) {
  if (layoutQueued) return;
  layoutQueued = true;
  requestAnimationFrame(() => {
    layoutQueued = false;
    const root = editor.view.dom;
    const breaks = [...root.querySelectorAll(':scope > div.page-break, :scope div.page-break')];
    if (!breaks.length) return;
    let changed = false;
    for (const el of breaks) {
      const before = el.style.height;
      el.style.height = '0px';
      const top = el.getBoundingClientRect().top;
      const breakers = [...root.querySelectorAll('[data-rm-pagination] .breaker')];
      const next = breakers.find((b) => b.getBoundingClientRect().top >= top - 0.5);
      const h = next ? Math.max(0, next.getBoundingClientRect().top - top) : 0;
      el.style.height = h + 'px';
      if (Math.abs(parseFloat(before || '0') - h) > 1) changed = true;
    }
    // ενημέρωση του αριθμού σελίδων
    if (changed) editor.view.dispatch(editor.state.tr.setMeta('pageBreakLayout', true).setMeta('addToHistory', false));
  });
}

/* =====================================================================
   Μορφοποίηση παραγράφου: διάστιχο, εσοχή, διάστημα πριν/μετά, τίτλος
   ===================================================================== */
export const ParagraphFormat = Extension.create({
  name: 'paragraphFormat',
  addGlobalAttributes() {
    return [{
      types: ['paragraph', 'heading'],
      attributes: {
        lineHeight: {
          default: null,
          parseHTML: (el) => el.style.lineHeight || null,
          renderHTML: (a) => (a.lineHeight ? { style: `line-height:${a.lineHeight}` } : {}),
        },
        indent: {
          default: 0,
          parseHTML: (el) => { const m = parseFloat(el.style.marginLeft); return m ? Math.round(m / 36) : 0; },
          renderHTML: (a) => (a.indent ? { style: `margin-left:${a.indent * 36}pt` } : {}),
        },
        spaceBefore: {
          default: null,
          parseHTML: (el) => (el.style.marginTop ? parseFloat(el.style.marginTop) : null),
          renderHTML: (a) => (a.spaceBefore != null ? { style: `margin-top:${a.spaceBefore}pt` } : {}),
        },
        spaceAfter: {
          default: null,
          parseHTML: (el) => (el.style.marginBottom ? parseFloat(el.style.marginBottom) : null),
          renderHTML: (a) => (a.spaceAfter != null ? { style: `margin-bottom:${a.spaceAfter}pt` } : {}),
        },
        titleStyle: {
          default: false,
          parseHTML: (el) => el.classList.contains('doc-title-style'),
          renderHTML: (a) => (a.titleStyle ? { class: 'doc-title-style' } : {}),
        },
      },
    }];
  },
  addCommands() {
    const types = ['paragraph', 'heading'];
    return {
      setLineHeight: (lh) => ({ commands }) => types.map((t) => commands.updateAttributes(t, { lineHeight: lh })).some(Boolean),
      setParagraphSpacing: (attrs) => ({ commands }) => types.map((t) => commands.updateAttributes(t, attrs)).some(Boolean),
      changeIndent: (delta) => ({ state, tr, dispatch }) => {
        const { from, to } = state.selection;
        let changed = false;
        state.doc.nodesBetween(from, to, (node, pos) => {
          if (types.includes(node.type.name)) {
            const v = Math.max(0, Math.min(10, (node.attrs.indent || 0) + delta));
            if (v !== node.attrs.indent) { tr.setNodeMarkup(pos, undefined, { ...node.attrs, indent: v }); changed = true; }
          }
        });
        if (changed && dispatch) dispatch(tr);
        return changed;
      },
    };
  },
});

/* =====================================================================
   Κεφαλαία / πεζά
   ===================================================================== */
export function changeCase(editor, mode) {
  const { state } = editor;
  const { from, to, empty } = state.selection;
  if (empty) return;
  const tr = state.tr;
  let atSentenceStart = true;
  state.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText) return;
    const s = Math.max(from, pos); const e = Math.min(to, pos + node.nodeSize);
    const txt = node.text.slice(s - pos, e - pos);
    let out = txt;
    if (mode === 'upper') out = txt.toLocaleUpperCase('el-GR');
    else if (mode === 'lower') out = txt.toLocaleLowerCase('el-GR');
    else if (mode === 'title') out = txt.toLocaleLowerCase('el-GR').replace(/(^|[\s(«"'])(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase('el-GR'));
    else if (mode === 'sentence') {
      out = '';
      for (const ch of txt.toLocaleLowerCase('el-GR')) {
        if (atSentenceStart && /\p{L}/u.test(ch)) { out += ch.toLocaleUpperCase('el-GR'); atSentenceStart = false; } else out += ch;
        if (/[.!;?]/.test(ch)) atSentenceStart = true;
      }
    }
    if (out !== txt) tr.replaceWith(tr.mapping.map(s), tr.mapping.map(e), state.schema.text(out, node.marks));
  });
  editor.view.dispatch(tr);
}
