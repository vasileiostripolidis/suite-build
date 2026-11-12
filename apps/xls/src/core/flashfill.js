// Συμπλήρωση με Flash (Ctrl+E): μαθαίνει από παραδείγματα πώς προκύπτει μια στήλη από τις διπλανές
// (λέξεις/αριθμοί κατά θέση από την αρχή ή το τέλος, πεζά/κεφαλαία, αρχικά, σταθερό κείμενο ανάμεσα) και το εφαρμόζει στις υπόλοιπες γραμμές.

const TOK = /[\p{L}\p{M}]+|\p{N}+(?:[.,]\p{N}+)*|[^\s\p{L}\p{M}\p{N}]/gu;
/** Λεκτικές μονάδες: λέξεις, αριθμοί, σύμβολα (χωρίς κενά). */
export function tokens(s) { return [...String(s ?? '').matchAll(TOK)].map((m) => m[0]); }
const words = (s) => tokens(s).filter((t) => /[\p{L}\p{N}]/u.test(t));
const title = (t) => t.charAt(0).toLocaleUpperCase('el') + t.slice(1).toLocaleLowerCase('el');
const CASES = { same: (t) => t, upper: (t) => t.toLocaleUpperCase('el'), lower: (t) => t.toLocaleLowerCase('el'), title };
// χωρίς τόνους (π.χ. ΚΕΦΑΛΑΙΑ στα ελληνικά χωρίς τόνο)
const noAcc = (t) => t.normalize('NFD').replace(/\p{M}/gu, '').normalize('NFC');

/** Τιμή ενός μέρους του προγράμματος για μια γραμμή (ή null αν δεν υπάρχει). */
function partValue(p, src) {
  if (p.lit != null) return p.lit;
  const s = src[p.col]; if (s == null) return null;
  if (p.whole) return CASES[p.case](String(s));
  const ws = words(s); const i = p.idx >= 0 ? p.idx : ws.length + p.idx; const t = ws[i]; if (t == null) return null;
  let v = p.first ? t.charAt(0) : t; v = CASES[p.case](v); if (p.noAcc) v = noAcc(v); return v;
}
export function run(prog, src) { let out = ''; for (const p of prog) { const v = partValue(p, src); if (v == null) return null; out += v; } return out; }

/** Όλοι οι τρόποι να γραφτεί το out ως συνένωση μερών από τη γραμμή src (με όριο). */
function parses(out, src, limit = 4000) {
  const cands = []; // { text, part }
  src.forEach((s, col) => {
    if (s == null || s === '') return; const str = String(s); const ws = words(str);
    for (const c of Object.keys(CASES)) { const t = CASES[c](str); if (t) cands.push({ text: t, part: { col, whole: true, case: c } }); }
    ws.forEach((w, i) => {
      for (const idx of [i, i - ws.length]) for (const c of Object.keys(CASES)) {
        const t = CASES[c](w); cands.push({ text: t, part: { col, idx, case: c } }); const na = noAcc(t); if (na !== t) cands.push({ text: na, part: { col, idx, case: c, noAcc: true } });
        const f = CASES[c](w.charAt(0)); cands.push({ text: f, part: { col, idx, case: c, first: true } });
      }
    });
  });
  const memo = new Map(); let count = 0;
  const go = (pos) => {
    if (pos === out.length) return [[]]; if (memo.has(pos)) return memo.get(pos); const res = [];
    for (const c of cands) { if (!c.text || !out.startsWith(c.text, pos)) continue; for (const rest of go(pos + c.text.length)) { res.push([c.part, ...rest]); if (++count > limit) break; } if (count > limit) break; }
    // σταθερό κείμενο: ένας χαρακτήρας που δεν είναι γράμμα/ψηφίο, ή οποιοσδήποτε αν δεν ταιριάζει τίποτα άλλο
    const ch = out[pos]; if (!res.length || !/[\p{L}\p{N}]/u.test(ch)) for (const rest of go(pos + 1)) { res.push([{ lit: ch }, ...rest]); if (++count > limit) break; }
    memo.set(pos, res); return res;
  };
  return go(0).map(mergeLits);
}
const mergeLits = (prog) => { const out = []; for (const p of prog) { const last = out[out.length - 1]; if (p.lit != null && last?.lit != null) last.lit += p.lit; else out.push(p.lit != null ? { lit: p.lit } : p); } return out; };
/** Κόστος: προτιμώνται λιγότερα μέρη, λιγότερο σταθερό κείμενο, ίδια πεζά/κεφαλαία, μετρήσεις από την αρχή. */
const cost = (prog) => prog.reduce((s, p) => s + (p.lit != null ? 3 + p.lit.length * 2 : 1 + (p.case === 'same' ? 0 : 0.3) + (p.idx < 0 ? 0.2 : 0) + (p.first ? 0.1 : 0) + (p.whole ? -0.5 : 0) + (p.noAcc ? 0.4 : 0)), 0);

/**
 * rows: [{ src: [τιμές πηγής], out: string|null }]. Επιστρέφει { prog, values: [string|null ανά γραμμή] } ή null.
 * Οι γραμμές με out ≠ null είναι τα παραδείγματα.
 */
export function learn(rows) {
  const ex = rows.filter((r) => r.out != null && r.out !== ''); if (!ex.length) return null;
  let progs = parses(String(ex[0].out), ex[0].src);
  for (const e of ex.slice(1)) progs = progs.filter((p) => run(p, e.src) === String(e.out));
  // προγράμματα που δεν είναι απλώς σταθερό κείμενο (εκτός αν όλα τα παραδείγματα είναι ίδια)
  const nonConst = progs.filter((p) => p.some((x) => x.lit == null)); if (nonConst.length) progs = nonConst;
  if (!progs.length) return null;
  progs.sort((a, b) => cost(a) - cost(b));
  // ανάμεσα σε ισοδύναμα, προτιμάται εκείνο που δίνει τιμή στις περισσότερες γραμμές
  const best = progs.slice(0, 30).map((p) => ({ p, n: rows.filter((r) => run(p, r.src) != null).length, c: cost(p) })).sort((a, b) => b.n - a.n || a.c - b.c)[0];
  return { prog: best.p, values: rows.map((r) => (r.out != null && r.out !== '' ? String(r.out) : run(best.p, r.src))) };
}
