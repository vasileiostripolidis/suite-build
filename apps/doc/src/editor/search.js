import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

/* ---------- Εύρεση & αντικατάσταση (όπως στο Word): επιλογές, μπαλαντέρ, ειδικοί χαρακτήρες, μορφοποίηση ---------- */
const searchKey = new PluginKey('search');
const L = '\\p{L}\\p{M}\\p{N}_';

/** Κείμενο όλου του εγγράφου με χάρτη θέσεων. Τέλος παραγράφου = \n (^p), αλλαγή γραμμής = \v (^l), αλλαγή σελίδας = \f (^m). */
function docText(doc) {
  let text = ''; const map = []; let first = true;
  doc.descendants((node, pos) => {
    if (node.type.name === 'pageBreak') { text += '\f'; map.push(pos); return false; }
    if (!node.isTextblock) return true;
    if (!first) { text += '\n'; map.push(pos); }
    first = false;
    node.forEach((child, offset) => {
      const at = pos + 1 + offset;
      if (child.isText) { for (let i = 0; i < child.text.length; i++) map.push(at + i); text += child.text; }
      else { text += child.type.name === 'hardBreak' ? '\v' : '\u0000'; map.push(at); }
    });
    return false;
  });
  map.push(doc.content.size);
  return { text, map };
}

const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const SPECIAL = { p: '\\n', t: '\\t', l: '\\v', m: '\\f', s: '\\u00A0', '~': '\\u2011', '-': '\\u00AD', '+': '\\u2014', '=': '\\u2013', '?': '[^\\n]', '#': '\\p{N}', $: '\\p{L}', w: '[ \\t\\u00A0]+', '^': '\\^', n: '\\f' };

/** Μετατρέπει τον όρο του χρήστη σε κανονική έκφραση. */
function toRegex(term, o) {
  let src = '';
  if (o.wildcards) {
    // σύνταξη μπαλαντέρ του Word → JavaScript
    for (let i = 0; i < term.length; i++) {
      const c = term[i];
      if (c === '\\') { src += esc(term[++i] ?? ''); continue; }
      if (c === '^' && term[i + 1]) { src += SPECIAL[term[++i]] ?? esc(term[i]); continue; }
      if (c === '?') src += '.';
      else if (c === '*') src += '[^\\n]*?';
      else if (c === '@') src += '+';
      else if (c === '<') src += `(?<![${L}])`;
      else if (c === '>') src += `(?![${L}])`;
      else if (c === '[') { const j = term.indexOf(']', i); const body = term.slice(i + 1, j < 0 ? undefined : j); src += '[' + body.replace(/^!/, '^').replace(/\\/g, '\\\\') + ']'; i = j < 0 ? term.length : j; }
      else if (c === '{') { const j = term.indexOf('}', i); src += term.slice(i, j + 1).replace(/\{(\d*),(\d*)\}/, (_, a, b) => `{${a || 0},${b}}`); i = j; }
      else if ('()|'.includes(c)) src += c;
      else src += esc(c);
    }
  } else {
    const parts = [];
    for (let i = 0; i < term.length; i++) {
      const c = term[i];
      if (c === '^' && term[i + 1]) parts.push(SPECIAL[term[++i]] ?? esc(term[i]));
      else parts.push(esc(c));
    }
    const gap = (o.ignorePunct ? '[\\p{P}]*' : '') + (o.ignoreSpace ? '\\s*' : '');
    src = gap ? parts.filter((p) => !(o.ignoreSpace && /^\s$/.test(p)) && !(o.ignorePunct && /^\\?\p{P}$/u.test(p))).join(gap) : parts.join('');
    if (o.wholeWord || o.prefix) src = `(?<![${L}])` + src;
    if (o.wholeWord || o.suffix) src += `(?![${L}])`;
  }
  return new RegExp(src, 'gu' + (o.caseSensitive ? '' : 'i'));
}

/* ---------- «Ακούγεται σαν» & «Όλοι οι τύποι λέξης» ---------- */
const plain = (w) => w.toLocaleLowerCase('el').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ς/g, 'σ');
function phonetic(w) {
  const s = plain(w);
  if (/[α-ω]/.test(s)) {
    return s.replace(/ου/g, 'u').replace(/αι/g, 'ε').replace(/ει|οι|υι|η|υ/g, 'ι').replace(/ω/g, 'ο').replace(/(.)\1+/g, '$1').replace(/γγ|γκ/g, 'g').replace(/μπ/g, 'b').replace(/ντ/g, 'd');
  }
  // απλό Soundex για λατινικά
  const map = { b: 1, f: 1, p: 1, v: 1, c: 2, g: 2, j: 2, k: 2, q: 2, s: 2, x: 2, z: 2, d: 3, t: 3, l: 4, m: 5, n: 5, r: 6 };
  let out = s[0] || ''; let last = map[s[0]];
  for (const ch of s.slice(1)) { const d = map[ch]; if (d && d !== last) out += d; if (!'hw'.includes(ch)) last = d; }
  return (out + '000').slice(0, 4);
}
const ENDINGS = ['ουμε', 'ουσα', 'οντας', 'ωντας', 'ηκε', 'ησε', 'ουν', 'εις', 'ετε', 'ατε', 'ειτε', 'ους', 'ων', 'ες', 'ας', 'ος', 'ου', 'ης', 'ες', 'ει', 'ω', 'α', 'η', 'ε', 'ο', 'ι', 'ing', 'ed', 'es', 's', 'ly', 'er', 'est'];
function stem(w) { let s = plain(w); for (const e of ENDINGS) { if (s.length > e.length + 2 && s.endsWith(e)) { s = s.slice(0, -e.length); break; } } return s; }

/* ---------- Μορφοποίηση ---------- */
function hasFormat(doc, from, to, f) {
  if (!f) return true;
  let ok = true; let any = false;
  doc.nodesBetween(from, to, (n, pos, parent) => {
    if (f.style && n.isTextblock) {
      const id = n.type.name === 'heading' ? 'h' + n.attrs.level : n.attrs.titleStyle ? 'title' : (n.attrs.pstyle || 'p');
      if (id !== f.style && n.attrs.pstyle !== f.style) ok = false;
    }
    if (!n.isText) return true;
    any = true;
    const has = (t) => n.marks.some((m) => m.type.name === t);
    const ts = n.marks.find((m) => m.type.name === 'textStyle')?.attrs || {};
    if (f.bold != null && has('bold') !== f.bold) ok = false;
    if (f.italic != null && has('italic') !== f.italic) ok = false;
    if (f.underline != null && has('underline') !== f.underline) ok = false;
    if (f.highlight != null && has('highlight') !== f.highlight) ok = false;
    if (f.font && !String(ts.fontFamily || '').toLowerCase().includes(f.font.toLowerCase())) ok = false;
    if (f.size && Math.abs(parseFloat(ts.fontSize || '11') * (/px/.test(ts.fontSize || '') ? 0.75 : 1) - f.size) > 0.25) ok = false;
    if (f.color && String(ts.color || '').toLowerCase() !== f.color.toLowerCase()) ok = false;
    if (f.cstyle && ts.cstyle !== f.cstyle) ok = false;
    void parent;
    return true;
  });
  return ok && (any || !!f.style);
}

export function findMatches(doc, term, opts = {}) {
  const o = typeof opts === 'boolean' ? { caseSensitive: opts } : opts;
  const out = [];
  if (!term && !o.format) return out;
  const { text, map } = docText(doc);
  const push = (i, len, groups) => {
    const from = map[i]; const to = len ? map[i + len - 1] + 1 : from;
    if (o.range && (from < o.range.from || to > o.range.to)) return;
    if (o.format && !hasFormat(doc, from, to, o.format)) return;
    out.push({ from, to, groups });
  };
  if (!term) {
    // μόνο μορφοποίηση: τμήματα κειμένου με αυτή τη μορφή
    let start = -1;
    for (let i = 0; i <= text.length; i++) {
      const ok = i < text.length && !'\n\f\u0000'.includes(text[i]) && hasFormat(doc, map[i], map[i] + 1, o.format);
      if (ok && start < 0) start = i;
      if (!ok && start >= 0) { push(start, i - start); start = -1; }
    }
    return out;
  }
  if (o.soundsLike || o.wordForms) {
    const key = o.soundsLike ? phonetic(term) : stem(term);
    for (const m of text.matchAll(new RegExp(`[${L}]+`, 'gu'))) {
      if ((o.soundsLike ? phonetic(m[0]) : stem(m[0])) === key) push(m.index, m[0].length);
    }
    return out;
  }
  let re;
  try { re = toRegex(term, o); } catch { return out; }
  for (const m of text.matchAll(re)) { if (m[0].length) push(m.index, m[0].length, m.slice(1)); }
  return out;
}

const state = (editor) => editor.storage.search;
function refresh(editor) {
  const s = state(editor);
  s.results = findMatches(editor.state.doc, s.term, s.opts);
  if (s.index >= s.results.length) s.index = 0;
}
function redraw(editor) { editor.view.dispatch(editor.state.tr.setMeta(searchKey, true)); }
function focusCurrent(editor) {
  const r = state(editor).results[state(editor).index];
  if (!r) return;
  editor.commands.setTextSelection(r);
  const dom = editor.view.domAtPos(r.from);
  const el = dom.node.nodeType === 1 ? dom.node : dom.node.parentElement;
  el?.scrollIntoView({ block: 'center', behavior: 'smooth' });
}

/** Κείμενο αντικατάστασης: ^& = το εύρημα, ^c = πρόχειρο, \1..\9 = ομάδες μπαλαντέρ, ειδικοί χαρακτήρες. */
function expand(rep, match, opts) {
  let out = '';
  for (let i = 0; i < rep.length; i++) {
    const c = rep[i];
    if (c === '^' && rep[i + 1]) {
      const k = rep[++i];
      out += k === '&' ? match.text : k === 'c' ? (opts.clipboard || '') : k === 'p' ? '\n' : k === 't' ? '\t' : k === 'l' ? '\v' : k === 'm' ? '\f' : k === 's' ? ' ' : k === '+' ? '—' : k === '=' ? '–' : k === '~' ? '‑' : k === '^' ? '^' : k;
    } else if (c === '\\' && opts.wildcards && /\d/.test(rep[i + 1] || '')) out += match.groups?.[+rep[++i] - 1] ?? '';
    else out += c;
  }
  return out;
}
function replaceIn(editor, tr, r, rep, opts) {
  const schema = editor.schema;
  const value = expand(rep, { text: tr.doc.textBetween(r.from, r.to, '\n', '\v'), groups: r.groups }, opts);
  tr.delete(r.from, r.to);
  let pos = r.from;
  const parts = value.split(/(\n|\v|\f)/);
  for (const p of parts) {
    if (!p) continue;
    if (p === '\n') { tr.split(pos); pos += 2; }
    else if (p === '\v') { tr.insert(pos, schema.nodes.hardBreak.create()); pos += 1; }
    else if (p === '\f' && schema.nodes.pageBreak) { tr.split(pos); tr.insert(pos + 1, schema.nodes.pageBreak.create()); pos += 3; }
    else {
      const marks = tr.doc.resolve(pos).marks();
      tr.insert(pos, schema.text(p, marks));
      if (opts.replaceFormat) applyFormat(editor, tr, pos, pos + p.length, opts.replaceFormat);
      pos += p.length;
    }
  }
}
/** Εφαρμογή μορφοποίησης αντικατάστασης. */
export function applyFormat(editor, tr, from, to, f) {
  const M = editor.schema.marks;
  const set = (type, on, attrs) => { if (on === true) tr.addMark(from, to, type.create(attrs)); else if (on === false) tr.removeMark(from, to, type); };
  if (f.bold != null) set(M.bold, f.bold); if (f.italic != null) set(M.italic, f.italic); if (f.underline != null) set(M.underline, f.underline);
  if (f.highlight != null) set(M.highlight, f.highlight, { color: '#fde047' });
  const ts = {}; if (f.font) ts.fontFamily = f.font; if (f.size) ts.fontSize = f.size + 'pt'; if (f.color) ts.color = f.color; if (f.cstyle) ts.cstyle = f.cstyle;
  if (Object.keys(ts).length) tr.addMark(from, to, M.textStyle.create(ts));
  if (f.style) {
    tr.doc.nodesBetween(from, to, (n, pos) => {
      if (!n.isTextblock) return true;
      if (/^h\d$/.test(f.style)) tr.setNodeMarkup(pos, editor.schema.nodes.heading, { ...n.attrs, level: +f.style[1] });
      else tr.setNodeMarkup(pos, editor.schema.nodes.paragraph, { ...(n.type.name === 'paragraph' ? n.attrs : {}), pstyle: ['p', 'title'].includes(f.style) ? null : f.style, titleStyle: f.style === 'title' });
      return false;
    });
  }
}

export const search = {
  set(editor, term, opts = {}) {
    const s = state(editor);
    s.term = term; s.opts = typeof opts === 'boolean' ? { caseSensitive: opts } : opts; s.index = 0;
    refresh(editor); redraw(editor);
  },
  next(editor, dir = 1) {
    const s = state(editor);
    refresh(editor);
    if (!s.results.length) return false;
    const pos = editor.state.selection.from;
    // από τη θέση του κέρσορα, όπως στο Word
    if (s.fromCursor) { s.fromCursor = false; const i = dir > 0 ? s.results.findIndex((r) => r.from >= pos) : s.results.findLastIndex((r) => r.to <= pos); s.index = i < 0 ? (dir > 0 ? 0 : s.results.length - 1) : i; }
    else s.index = (s.index + dir + s.results.length) % s.results.length;
    redraw(editor); focusCurrent(editor);
    return true;
  },
  replaceCurrent(editor, text, extra = {}) {
    const s = state(editor);
    refresh(editor);
    const r = s.results[s.index];
    if (!r) return false;
    const tr = editor.state.tr;
    replaceIn(editor, tr, r, text, { ...s.opts, ...extra });
    editor.view.dispatch(tr);
    refresh(editor); redraw(editor); focusCurrent(editor);
    return true;
  },
  replaceAll(editor, text, extra = {}) {
    const s = state(editor);
    refresh(editor);
    const res = [...s.results].reverse();
    if (!res.length) return 0;
    const tr = editor.state.tr;
    res.forEach((r) => replaceIn(editor, tr, r, text, { ...s.opts, ...extra }));
    editor.view.dispatch(tr);
    refresh(editor);
    return res.length;
  },
};

export const Search = Extension.create({
  name: 'search',
  addStorage() { return { term: '', opts: {}, results: [], index: 0, fromCursor: false }; },
  addProseMirrorPlugins() {
    const editor = this.editor;
    return [new Plugin({
      key: searchKey,
      props: {
        decorations(st) {
          const s = editor.storage.search;
          if (!s.term && !s.opts?.format) return null;
          const res = findMatches(st.doc, s.term, s.opts);
          s.results = res;
          return DecorationSet.create(st.doc, res.filter((r) => r.to > r.from).map((r, i) =>
            Decoration.inline(r.from, r.to, { class: i === s.index ? 'search-hit current' : 'search-hit' })));
        },
      },
    })];
  },
});
