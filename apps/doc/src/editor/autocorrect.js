// Αυτόματη διόρθωση και αυτόματη μορφοποίηση κατά την πληκτρολόγηση.
import { Extension } from '@tiptap/core';
import { Plugin } from '@tiptap/pm/state';

/* ---------- Ρυθμίσεις ---------- */
export const acCfg = {
  caps: true, quotes: true, symbols: true, list: {}, lang: () => 'el',
  twoCaps: true, days: true, capsLock: true, ordinals: true, fractions: true, math: true,
  lines: true, tables: true, headings: false, indentKeys: true, listLikePrev: true, defineStyles: false,
  exceptCaps: ['π.χ.', 'κ.λπ.', 'δηλ.', 'κ.ά.', 'κ.', 'σελ.', 'αρ.', 'e.g.', 'i.e.', 'etc.', 'Mr.', 'Dr.', 'vs.'],
  exceptTwo: ['IDs', 'PCs', 'CDs', 'DVDs', 'URLs', 'APIs'],
  onFix: null, // (info) => {} — για το κουμπί επιλογών αυτόματης διόρθωσης
};
export const MATH_AC = { '\\alpha': 'α', '\\beta': 'β', '\\gamma': 'γ', '\\delta': 'δ', '\\epsilon': 'ε', '\\zeta': 'ζ', '\\eta': 'η', '\\theta': 'θ', '\\iota': 'ι', '\\kappa': 'κ', '\\lambda': 'λ', '\\mu': 'μ', '\\nu': 'ν', '\\xi': 'ξ', '\\pi': 'π', '\\rho': 'ρ', '\\sigma': 'σ', '\\tau': 'τ', '\\phi': 'φ', '\\chi': 'χ', '\\psi': 'ψ', '\\omega': 'ω',
  '\\Gamma': 'Γ', '\\Delta': 'Δ', '\\Theta': 'Θ', '\\Lambda': 'Λ', '\\Pi': 'Π', '\\Sigma': 'Σ', '\\Phi': 'Φ', '\\Psi': 'Ψ', '\\Omega': 'Ω',
  '\\sum': '∑', '\\prod': '∏', '\\int': '∫', '\\oint': '∮', '\\infty': '∞', '\\partial': '∂', '\\nabla': '∇', '\\sqrt': '√', '\\pm': '±', '\\mp': '∓', '\\times': '×', '\\div': '÷', '\\cdot': '·',
  '\\leq': '≤', '\\le': '≤', '\\geq': '≥', '\\ge': '≥', '\\neq': '≠', '\\ne': '≠', '\\approx': '≈', '\\equiv': '≡', '\\sim': '∼', '\\propto': '∝',
  '\\in': '∈', '\\notin': '∉', '\\subset': '⊂', '\\supset': '⊃', '\\subseteq': '⊆', '\\cup': '∪', '\\cap': '∩', '\\emptyset': '∅', '\\forall': '∀', '\\exists': '∃', '\\neg': '¬', '\\wedge': '∧', '\\vee': '∨',
  '\\rightarrow': '→', '\\to': '→', '\\leftarrow': '←', '\\Rightarrow': '⇒', '\\Leftarrow': '⇐', '\\Leftrightarrow': '⇔', '\\degree': '°', '\\angle': '∠', '\\perp': '⊥', '\\parallel': '∥', '\\therefore': '∴', '\\because': '∵', '\\ldots': '…', '\\hbar': 'ℏ', '\\Re': 'ℜ', '\\Im': 'ℑ', '\\aleph': 'ℵ' };
const FRACTIONS = { '1/2': '½', '1/3': '⅓', '2/3': '⅔', '1/4': '¼', '3/4': '¾', '1/5': '⅕', '1/8': '⅛', '3/8': '⅜', '5/8': '⅝', '7/8': '⅞' };
const DAYS_EN = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'];

export const AutoCorrect = Extension.create({
  name: 'autoCorrect',
  addProseMirrorPlugins() {
    return [new Plugin({
      props: {
        handleTextInput(view, from, to, text) {
          const { state } = view;
          const $f = state.doc.resolve(from);
          if (!$f.parent.isTextblock || $f.parent.type.spec.code) return false;
          if ($f.marks().some((m) => m.type.name === 'code' || m.type.name === 'link')) return false;
          const before = $f.parent.textBetween(Math.max(0, $f.parentOffset - 60), $f.parentOffset, '￼', '￼');
          const marks = state.storedMarks || $f.marks();
          const rep = (len, str, rule, orig) => {
            const tr = state.tr.replaceWith(from - len, to, state.schema.text(str, marks)); view.dispatch(tr);
            acCfg.onFix?.({ from: from - len, to: from - len + str.length, orig: orig ?? (before.slice(before.length - len) + text), rule, text: str });
            return true;
          };
          const isSep = /^[\s.,;!?:)\]»”]$/.test(text);
          const word = (before.match(/([\p{L}\p{N}\\'’./-]+)$/u) || [])[1] || '';
          // μαθηματική αυτόματη διόρθωση: \alpha + κενό → α
          if (acCfg.math && isSep && /^\\[A-Za-z]+$/.test(word) && MATH_AC[word]) return rep(word.length, MATH_AC[word] + text, 'math');
          if (acCfg.symbols && !/^[+\-=_*~#|]*$/.test($f.parent.textContent.slice(0, $f.parentOffset))) {
            const t = before + text;
            const sym = [[/\(c\)$/i, '©'], [/\(r\)$/i, '®'], [/\(tm\)$/i, '™'], [/\.\.\.$/, '…'], [/->$/, '→'], [/<-$/, '←'], [/=>$/, '⇒'], [/---$/, '—'], [/(^|\s)--\s$/, '$1– ']];
            for (const [re, out] of sym) {
              const m = t.match(re);
              if (m) { const o = out.includes('$1') ? out.replace('$1', m[1]) : out; return rep(m[0].length - text.length, o, 'symbols', m[0]); }
            }
          }
          if (acCfg.quotes && (text === '"')) {
            const prev = before.slice(-1);
            const open = !prev || /[\s(\[{«“]/.test(prev);
            const gr = acCfg.lang() === 'el';
            return rep(0, open ? (gr ? '«' : '“') : (gr ? '»' : '”'), 'quotes');
          }
          if (isSep && word) {
            const w = word.replace(/[.]+$/, '');
            // λίστα αντικαταστάσεων του χρήστη
            const m = before.match(/(\S+)$/);
            if (m && acCfg.list[m[1]] != null) return rep(m[1].length, acCfg.list[m[1]] + text, 'list');
            // κλάσματα
            if (acCfg.fractions && FRACTIONS[w] && word === w && !/[\d/]$/.test(before.slice(0, -w.length))) return rep(w.length, FRACTIONS[w] + text, 'fractions');
            // τακτικά αριθμητικά σε εκθέτη (1st, 2nd, 1ος, 2η, 3ο)
            if (acCfg.ordinals && word === w) {
              const om = w.match(/^(\d+)(st|nd|rd|th|ος|η|ο|ης|ου|ων|οι|ες|α)$/);
              if (om && view.state.schema.marks.superscript) {
                const sup = view.state.schema.marks.superscript.create(); const base = from - om[2].length;
                const tr = state.tr.addMark(base, from, sup).insertText(text, from, to).removeStoredMark(sup); view.dispatch(tr);
                acCfg.onFix?.({ from: from - w.length, to: from, orig: w, rule: 'ordinals', text: w, unmark: { from: base, to: from } });
                return true;
              }
            }
            // ΔΥο ΑΡχικά κεφαλαία
            if (acCfg.twoCaps && /^\p{Lu}\p{Lu}\p{Ll}{2,}$/u.test(w) && !acCfg.exceptTwo.includes(w)) return rep(w.length, w[0] + w.slice(1).toLocaleLowerCase() + text, 'twoCaps', w);
            // cAPS LOCK κατά λάθος
            if (acCfg.capsLock && /^\p{Ll}\p{Lu}{2,}$/u.test(w)) return rep(w.length, w[0].toLocaleUpperCase() + w.slice(1).toLocaleLowerCase() + text, 'capsLock', w);
            // ημέρες της εβδομάδας (αγγλικά)
            if (acCfg.days && DAYS_EN.includes(w) && word === w) return rep(w.length, w[0].toUpperCase() + w.slice(1) + text, 'days', w);
          }
          if (acCfg.caps && /^\p{Ll}$/u.test(text)) {
            const prevWord = (before.match(/(\S+)\s+$/) || [])[1] || '';
            if (acCfg.exceptCaps.some((x) => x.toLowerCase() === prevWord.toLowerCase())) return false;
            const atStart = $f.parentOffset === 0 || /[.!;?]\s+$/.test(before);
            if (atStart && ($f.parentOffset === 0 || before.trim().length > 0)) return rep(0, text.toLocaleUpperCase(acCfg.lang() === 'el' ? 'el-GR' : 'en'), 'caps', text);
          }
          return false;
        },
        handleKeyDown(view, e) {
          const { state } = view; const sel = state.selection; if (!sel.empty) return false;
          const $f = sel.$from; const p = $f.parent; if (!p.isTextblock || p.type.name !== 'paragraph') return false;
          // Tab/Backspace στην αρχή παραγράφου → εσοχή
          if (acCfg.indentKeys && $f.parentOffset === 0 && p.content.size && $f.depth === 1) {
            if (e.key === 'Tab' && !e.shiftKey && !e.ctrlKey && !e.altKey && (p.attrs.indent || 0) < 10 && 'indent' in p.attrs) { view.dispatch(state.tr.setNodeMarkup($f.before(), undefined, { ...p.attrs, indent: (p.attrs.indent || 0) + 1 })); e.preventDefault(); return true; }
            if (e.key === 'Backspace' && (p.attrs.indent || 0) > 0) { view.dispatch(state.tr.setNodeMarkup($f.before(), undefined, { ...p.attrs, indent: p.attrs.indent - 1 })); return true; }
          }
          if (e.key !== 'Enter' || e.shiftKey || $f.parentOffset !== p.content.size) return false;
          const t = p.textContent; const start = $f.before(); const end = $f.after(); const S = state.schema;
          // μορφή αρχής στοιχείου λίστας όπως το προηγούμενο (π.χ. «Όρος:» με έντονα)
          if (acCfg.listLikePrev && $f.depth >= 2 && /listItem|taskItem/.test($f.node($f.depth - 1).type.name) && p.firstChild?.isText && p.firstChild.marks.length && p.childCount > 1 && t.length) {
            const marks = p.firstChild.marks; setTimeout(() => { const s2 = view.state; if (s2.selection.empty && s2.selection.$from.parent.content.size === 0) view.dispatch(s2.tr.setStoredMarks(marks)); }, 0);
          }
          // ορισμός στυλ με βάση τη μορφοποίηση: σύντομη γραμμή με έντονα/μεγάλα γράμματα → επικεφαλίδα
          if (acCfg.defineStyles && $f.depth === 1 && t.trim().length > 1 && t.length < 80 && !/[.!;:,?]$/.test(t.trim()) && S.nodes.heading) {
            const texts = []; p.forEach((c) => { if (c.isText) texts.push(c); });
            const allBold = texts.length && texts.every((c) => c.marks.some((m) => m.type.name === 'bold'));
            const sizes = texts.map((c) => { const ts = c.marks.find((m) => m.type.name === 'textStyle'); const fs = ts?.attrs.fontSize; return fs ? parseFloat(fs) * (/px$/.test(fs) ? 0.75 : 1) : 0; });
            const big = sizes.length && sizes.every((x) => x >= 14);
            if (allBold || big) {
              const lvl = Math.min(...sizes) >= 16 ? 1 : big ? 2 : 3;
              const tr = state.tr.removeMark(start + 1, end - 1, S.marks.bold).setBlockType(start + 1, end - 1, S.nodes.heading, { level: lvl });
              if (S.marks.textStyle) tr.removeMark(start + 1, end - 1, S.marks.textStyle);
              view.dispatch(tr); acCfg.onFix?.({ rule: 'defineStyles', orig: t, text: t });
              return false;
            }
          }
          // γραμμές: --- απλή, === διπλή, ___ παχιά, *** διακεκομμένη, ~~~ κυματιστή
          if (acCfg.lines && /^(-{3,}|={3,}|_{3,}|\*{3,}|~{3,}|#{3,})$/.test(t) && S.nodes.horizontalRule) {
            const k = { '-': 'single', '=': 'double', _: 'thick', '*': 'dotted', '~': 'wavy', '#': 'triple' }[t[0]];
            const hr = S.nodes.horizontalRule.create(S.nodes.horizontalRule.spec.attrs?.variant ? { variant: k } : undefined);
            view.dispatch(state.tr.replaceWith(start, end, [hr, S.nodes.paragraph.create()]).scrollIntoView());
            acCfg.onFix?.({ rule: 'lines', orig: t, text: '' });
            return true;
          }
          // πίνακες από +---+---+
          if (acCfg.tables && /^\+(-+\+){1,}$/.test(t) && S.nodes.table) {
            const widths = t.slice(1, -1).split('+').map((x) => x.length);
            const cell = (w) => S.nodes.tableCell.create({ colwidth: [Math.max(40, w * 8)] }, S.nodes.paragraph.create());
            const row = S.nodes.tableRow.create(null, widths.map(cell));
            view.dispatch(state.tr.replaceWith(start, end, [S.nodes.table.create(null, [row]), S.nodes.paragraph.create()]));
            acCfg.onFix?.({ rule: 'tables', orig: t, text: '' });
            return true;
          }
          // αυτόματες επικεφαλίδες: σύντομη γραμμή χωρίς τελεία, μετά από κενή παράγραφο
          if (acCfg.headings && t.length > 2 && t.length < 70 && !/[.!;:,?]$/.test(t) && /^\p{Lu}/u.test(t) && S.nodes.heading) {
            const idx = $f.index(0); const prev = idx > 0 ? state.doc.child(idx - 1) : null;
            if (prev && prev.type.name === 'paragraph' && !prev.textContent) { view.dispatch(state.tr.setBlockType(start + 1, end - 1, S.nodes.heading, { level: 1 })); return false; }
          }
          return false;
        },
      },
    })];
  },
});

/** Γλώσσα επιμέλειας ανά παράγραφο/κείμενο και «Να μη γίνεται έλεγχος ορθογραφίας». */
export const ProofingAttrs = Extension.create({
  name: 'proofingAttrs',
  addGlobalAttributes() {
    return [
      { types: ['paragraph', 'heading'], attributes: { lang: { default: null, parseHTML: (el) => el.getAttribute('lang'), renderHTML: (a) => (a.lang ? { lang: a.lang } : {}) } } },
      { types: ['textStyle'], attributes: {
        lang: { default: null, parseHTML: (el) => el.getAttribute('lang'), renderHTML: (a) => (a.lang ? { lang: a.lang } : {}) },
        noProof: { default: false, parseHTML: (el) => el.getAttribute('spellcheck') === 'false', renderHTML: (a) => (a.noProof ? { spellcheck: 'false', 'data-noproof': '' } : {}) },
      } },
    ];
  },
});
