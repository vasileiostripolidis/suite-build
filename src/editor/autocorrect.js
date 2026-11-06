// Αυτόματη διόρθωση κατά την πληκτρολόγηση.
import { Extension } from '@tiptap/core';
import { Plugin } from '@tiptap/pm/state';

/* ---------- Αυτόματη διόρθωση ---------- */
export const acCfg = { caps: true, quotes: true, symbols: true, list: {}, lang: () => 'el' };
export const AutoCorrect = Extension.create({
  name: 'autoCorrect',
  addProseMirrorPlugins() {
    return [new Plugin({
      props: {
        handleTextInput(view, from, to, text) {
          const { state } = view;
          const $f = state.doc.resolve(from);
          if (!$f.parent.isTextblock || $f.parent.type.spec.code) return false;
          const before = $f.parent.textBetween(Math.max(0, $f.parentOffset - 40), $f.parentOffset, '\uFFFC', '\uFFFC');
          const marks = state.storedMarks || $f.marks();
          const rep = (len, str) => { const tr = state.tr.replaceWith(from - len, to, state.schema.text(str, marks)); view.dispatch(tr); return true; };
          if (acCfg.symbols) {
            const t = before + text;
            const sym = [[/\(c\)$/i, '©'], [/\(r\)$/i, '®'], [/\(tm\)$/i, '™'], [/\.\.\.$/, '…'], [/->$/, '→'], [/<-$/, '←'], [/=>$/, '⇒'], [/---$/, '—'], [/(^|\s)--\s$/, '$1– ']];
            for (const [re, out] of sym) {
              const m = t.match(re);
              if (m) { const o = out.includes('$1') ? out.replace('$1', m[1]) : out; return rep(m[0].length - text.length, o); }
            }
          }
          if (acCfg.quotes && (text === '"' )) {
            const prev = before.slice(-1);
            const open = !prev || /[\s(\[{«“]/.test(prev);
            const gr = acCfg.lang() === 'el';
            return rep(0, open ? (gr ? '«' : '“') : (gr ? '»' : '”'));
          }
          if (/^[\s.,;!?:)]$/.test(text) && Object.keys(acCfg.list).length) {
            const m = before.match(/(\S+)$/);
            if (m && acCfg.list[m[1]] != null) return rep(m[1].length, acCfg.list[m[1]] + text);
          }
          if (acCfg.caps && /^\p{Ll}$/u.test(text)) {
            const atStart = $f.parentOffset === 0 || /(^|[.!;?]\s+)$/.test(before) && before.trim().length > 0 && !/\b(π\.χ|κ\.λπ|δηλ|κ\.ά|e\.g|i\.e|etc)\.\s+$/i.test(before);
            if (atStart && ($f.parentOffset === 0 || /[.!;?]\s+$/.test(before))) return rep(0, text.toLocaleUpperCase(acCfg.lang() === 'el' ? 'el-GR' : 'en'));
          }
          return false;
        },
      },
    })];
  },
});
