// Μοντέλο δεδομένων (απλοποιημένο Power Pivot): πίνακες του βιβλίου, σχέσεις «πολλά-προς-ένα» και μέτρα με υποσύνολο της DAX.
// wb.model = { tables:[όνομα], rels:[{ from:{table,col}, to:{table,col} }], measures:[{ name, table, formula, numFmt? }] }
// Συγκεντρωτικός από το μοντέλο: source «=ΜΟΝΤΕΛΟ:Βάση» (η βάση είναι ο πίνακας «γεγονότων»)· τα πεδία ονομάζονται «Πίνακας[Στήλη]».
import { isErr } from '../engine/values.js';

export const MODEL_RE = /^=?ΜΟΝΤΕΛΟ(?::(.*))?$/i;
export const isModelSource = (s) => MODEL_RE.test(String(s || '').trim());
export const modelBase = (s) => (MODEL_RE.exec(String(s || '').trim())?.[1] || '').trim();
export const modelOf = (wb) => (wb.model ||= { tables: [], rels: [], measures: [] });
export const fieldName = (t, c) => `${t}[${c}]`;

/** Στήλες και εγγραφές ενός πίνακα του βιβλίου: { cols, rows } */
export function tableData(wb, name) {
  const t = wb.tables.find((x) => x.name.toLowerCase() === String(name).toLowerCase()); if (!t) return null;
  const cols = []; for (let c = t.c1; c <= t.c2; c++) { const v = t.header === false ? `Στήλη${c - t.c1 + 1}` : wb.getValue(t.sheet, t.r1, c); cols.push(v == null || v === '' ? `Στήλη${c - t.c1 + 1}` : String(isErr(v) ? v.code : v)); }
  const rows = []; const r0 = t.header === false ? t.r1 : t.r1 + 1; const r1 = t.totals ? t.r2 - 1 : t.r2;
  for (let r = r0; r <= r1; r++) { const row = []; let any = false; for (let c = t.c1; c <= t.c2; c++) { const v = wb.getValue(t.sheet, r, c); row.push(v); if (v != null && v !== '') any = true; } if (any) rows.push(row); }
  return { t, name: t.name, cols, rows };
}
const keyOf = (v) => (v == null ? '' : typeof v === 'string' ? 's:' + v.toLowerCase() : 'v:' + String(v));

/**
 * Επίπεδη προβολή από τη βάση: όλες οι στήλες της βάσης + των πινάκων που φτάνουμε μέσω σχέσεων πολλά-προς-ένα (έως 3 βήματα).
 * Επιστρέφει { fields, recs, dates:Set, tables:[ονόματα], g:null, model:true } ή null.
 */
export function modelSource(wb, base) {
  const M = modelOf(wb); const all = M.tables.length ? M.tables : [];
  const b = base || all[0]; const bd = b && tableData(wb, b); if (!bd) return null;
  const fields = bd.cols.map((c) => fieldName(bd.name, c)); const recs = bd.rows.map((r) => r.slice());
  const seen = new Set([bd.name.toLowerCase()]); const tables = [bd.name];
  // κόμβοι για ακολουθία σχέσεων: { name, idx(στήλη → θέση στο rec) }
  let frontier = [{ name: bd.name, at: (rec, col) => { const i = bd.cols.findIndex((c) => c.toLowerCase() === col.toLowerCase()); return i < 0 ? undefined : rec[i]; } }];
  for (let depth = 0; depth < 3 && frontier.length; depth++) {
    const next = [];
    for (const node of frontier) {
      for (const rl of M.rels) {
        if (rl.from.table.toLowerCase() !== node.name.toLowerCase()) continue; const tn = rl.to.table; if (seen.has(tn.toLowerCase())) continue;
        const d = tableData(wb, tn); if (!d) continue; const ki = d.cols.findIndex((c) => c.toLowerCase() === rl.to.col.toLowerCase()); if (ki < 0) continue;
        const look = new Map(); for (const row of d.rows) { const k = keyOf(row[ki]); if (!look.has(k)) look.set(k, row); }
        const start = fields.length; fields.push(...d.cols.map((c) => fieldName(d.name, c)));
        for (const rec of recs) { const hit = look.get(keyOf(node.at(rec, rl.from.col))); for (let j = 0; j < d.cols.length; j++) rec[start + j] = hit ? hit[j] : null; }
        seen.add(tn.toLowerCase()); tables.push(d.name);
        next.push({ name: d.name, at: (rec, col) => { const j = d.cols.findIndex((c) => c.toLowerCase() === col.toLowerCase()); return j < 0 ? undefined : rec[start + j]; } });
      }
    }
    frontier = next;
  }
  // ημερομηνίες: από τη μορφή του πρώτου αριθμητικού κελιού της στήλης στον αρχικό πίνακα
  const dates = new Set();
  for (const tn of tables) {
    const d = tableData(wb, tn); const t = d.t; const r0 = t.header === false ? t.r1 : t.r1 + 1;
    d.cols.forEach((c, j) => { for (let r = r0; r <= Math.min(t.r2, r0 + 20); r++) { const v = wb.getValue(t.sheet, r, t.c1 + j); if (typeof v !== 'number') continue; const cell = wb.sheets[t.sheet].cell(r, t.c1 + j); const f = wb.styles[cell?.s || 0]?.numFmt || ''; if (/[dmy]/i.test(f.replace(/"[^"]*"|\[[^\]]*\]/g, '')) && !/^\[?h/.test(f)) dates.add(fieldName(tn, c)); break; } });
  }
  return { fields, recs, dates, tables, g: null, model: true };
}

/* ---------- μέτρα (υποσύνολο DAX) ---------- */
const FUNCS = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'COUNTROWS', 'DISTINCTCOUNT', 'DIVIDE', 'ABS', 'ROUND', 'IF', 'BLANK']);
/** Ανάλυση μέτρου σε δέντρο. Ρίχνει Error με ελληνικό μήνυμα. */
export function parseMeasure(src) {
  const s = String(src || '').replace(/^\s*[^=]*:=\s*/, '').replace(/^\s*=/, ''); let i = 0;
  const ws = () => { while (/\s/.test(s[i] || '')) i++; };
  const err = (m) => { throw new Error(m + ` (θέση ${i + 1})`); };
  const peek = () => { ws(); return s[i]; };
  const ident = () => { ws(); const m = /^(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{N}_ .]*?))(?=\s*[[(])/u.exec(s.slice(i)); if (!m) return null; i += m[0].length; return (m[1] ?? m[2]).replace(/''/g, "'").trim(); };
  const bracket = () => { ws(); if (s[i] !== '[') return null; const j = s.indexOf(']', i); if (j < 0) err('Λείπει «]»'); const v = s.slice(i + 1, j); i = j + 1; return v; };
  function primary() {
    ws(); const ch = s[i];
    if (ch === '(') { i++; const e = expr(); if (peek() !== ')') err('Λείπει «)»'); i++; return e; }
    if (ch === '-') { i++; return { t: 'neg', e: primary() }; }
    if (/[\d.]/.test(ch || '')) { const m = /^\d+(?:[.,]\d+)?/.exec(s.slice(i)); i += m[0].length; return { t: 'num', v: +m[0].replace(',', '.') }; }
    if (ch === '"') { const j = s.indexOf('"', i + 1); const v = s.slice(i + 1, j); i = j + 1; return { t: 'str', v }; }
    if (ch === '[') return { t: 'measure', name: bracket() };
    const save = i; const id = ident();
    if (id != null) {
      ws();
      if (s[i] === '(') {
        const fn = id.toUpperCase(); if (!FUNCS.has(fn)) err(`Άγνωστη συνάρτηση ${id}`); i++; const args = [];
        if (peek() !== ')') { for (;;) { args.push(expr()); if (peek() === ',' || peek() === ';') { i++; continue; } break; } }
        if (peek() !== ')') err('Λείπει «)»'); i++; return { t: 'fn', fn, args };
      }
      if (s[i] === '[') return { t: 'col', table: id, col: bracket() };
      i = save;
    }
    // όνομα πίνακα χωρίς στήλη (π.χ. COUNTROWS(Πωλήσεις))
    const m = /^(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{N}_]*))/u.exec(s.slice(i)); if (m) { i += m[0].length; return { t: 'table', name: (m[1] ?? m[2]).replace(/''/g, "'") }; }
    return err('Μη αναμενόμενο σύμβολο');
  }
  function term() { let e = primary(); for (;;) { const c = peek(); if (c === '*' || c === '/') { i++; e = { t: 'bin', op: c, a: e, b: primary() }; } else return e; } }
  function expr() { let e = term(); for (;;) { const c = peek(); if (c === '+' || c === '-' || c === '&') { i++; e = { t: 'bin', op: c, a: e, b: term() }; } else if (c === '>' || c === '<' || c === '=') { let op = c; i++; if (s[i] === '=' || (c === '<' && s[i] === '>')) op += s[i++]; e = { t: 'bin', op, a: e, b: term() }; } else return e; } }
  const ast = expr(); ws(); if (i < s.length) err('Περιττοί χαρακτήρες στο τέλος');
  return ast;
}
/** Υπολογισμός μέτρου πάνω σε υποσύνολο εγγραφών. ctx: { fields, measures(Map όνομα→ast) } */
export function evalMeasure(n, recs, ctx, depth = 0) {
  if (depth > 20) return null;
  const colIdx = (n) => { const name = fieldName(n.table, n.col).toLowerCase(); const i = ctx.fields.findIndex((f) => f.toLowerCase() === name); if (i < 0) throw new Error(`Δεν υπάρχει η στήλη ${n.table}[${n.col}] στο μοντέλο`); return i; };
  const vals = (n) => { if (n.t !== 'col') throw new Error('Η συνάρτηση θέλει στήλη: Πίνακας[Στήλη]'); const i = colIdx(n); return recs.map((r) => r[i]); };
  const ev = (n) => evalMeasure(n, recs, ctx, depth + 1);
  switch (n.t) {
    case 'num': case 'str': return n.v;
    case 'neg': { const v = ev(n.e); return typeof v === 'number' ? -v : null; }
    case 'measure': { const m = ctx.measures.get(String(n.name).toLowerCase()); if (!m) throw new Error(`Δεν υπάρχει το μέτρο [${n.name}]`); return evalMeasure(m, recs, ctx, depth + 1); }
    case 'bin': {
      const a = ev(n.a); const b = ev(n.b);
      if (n.op === '&') return `${a ?? ''}${b ?? ''}`;
      if (['=', '<>', '<', '>', '<=', '>='].includes(n.op)) { const x = a ?? 0; const y = b ?? 0; return n.op === '=' ? x === y : n.op === '<>' ? x !== y : n.op === '<' ? x < y : n.op === '>' ? x > y : n.op === '<=' ? x <= y : x >= y; }
      if (a == null && b == null) return null; const x = +(a ?? 0); const y = +(b ?? 0);
      if (n.op === '/') return y === 0 ? null : x / y; return n.op === '+' ? x + y : n.op === '-' ? x - y : x * y;
    }
    case 'fn': {
      const A = n.args; const nums = (k) => vals(A[k]).filter((v) => typeof v === 'number');
      switch (n.fn) {
        case 'SUM': { const v = nums(0); return v.length ? v.reduce((s, x) => s + x, 0) : null; }
        case 'AVERAGE': { const v = nums(0); return v.length ? v.reduce((s, x) => s + x, 0) / v.length : null; }
        case 'MIN': { const v = nums(0); return v.length ? Math.min(...v) : null; }
        case 'MAX': { const v = nums(0); return v.length ? Math.max(...v) : null; }
        case 'COUNT': { const v = nums(0); return v.length || null; }
        case 'COUNTA': { const v = vals(A[0]).filter((x) => x != null && x !== ''); return v.length || null; }
        case 'COUNTROWS': return recs.length || null;
        case 'DISTINCTCOUNT': { const v = new Set(vals(A[0]).filter((x) => x != null && x !== '').map(keyOf)); return v.size || null; }
        case 'DIVIDE': { const a = ev(A[0]); const b = ev(A[1]); if (typeof b !== 'number' || b === 0) return A[2] ? ev(A[2]) : null; return typeof a === 'number' ? a / b : null; }
        case 'ABS': { const v = ev(A[0]); return typeof v === 'number' ? Math.abs(v) : null; }
        case 'ROUND': { const v = ev(A[0]); const d = A[1] ? ev(A[1]) : 0; if (typeof v !== 'number') return null; const f = 10 ** d; return Math.round(v * f) / f; }
        case 'IF': { const c = ev(A[0]); return c && c !== 0 ? ev(A[1]) : A[2] ? ev(A[2]) : null; }
        case 'BLANK': return null;
        default: return null;
      }
    }
    default: throw new Error('Μη έγκυρη έκφραση μέτρου');
  }
}
/** Χάρτης μέτρων (όνομα → δέντρο)· τα λανθασμένα παραλείπονται. */
export function measureMap(wb) { const m = new Map(); for (const x of wb.model?.measures || []) { try { m.set(x.name.toLowerCase(), parseMeasure(x.formula)); } catch { /* */ } } return m; }
/** Έλεγχος σχέσης: η πλευρά «ένα» πρέπει να έχει μοναδικές τιμές. */
export function checkRelationship(wb, rel) {
  const a = tableData(wb, rel.from.table); const b = tableData(wb, rel.to.table); if (!a || !b) return 'Δεν βρέθηκε ο πίνακας.';
  const ia = a.cols.findIndex((c) => c.toLowerCase() === rel.from.col.toLowerCase()); const ib = b.cols.findIndex((c) => c.toLowerCase() === rel.to.col.toLowerCase());
  if (ia < 0 || ib < 0) return 'Δεν βρέθηκε η στήλη.';
  const seen = new Set(); for (const r of b.rows) { const k = keyOf(r[ib]); if (seen.has(k)) return `Η στήλη «${rel.to.col}» του πίνακα «${rel.to.table}» έχει διπλότυπες τιμές· η σχέση χρειάζεται μοναδικές τιμές στην πλευρά «ένα».`; seen.add(k); }
  if (rel.from.table.toLowerCase() === rel.to.table.toLowerCase()) return 'Η σχέση πρέπει να συνδέει δύο διαφορετικούς πίνακες.';
  return null;
}
/** Αυτόματος εντοπισμός σχέσεων: ίδιο όνομα στήλης, μοναδικές τιμές στην άλλη πλευρά. */
export function detectRelationships(wb) {
  const M = modelOf(wb); const out = [];
  const data = M.tables.map((n) => tableData(wb, n)).filter(Boolean);
  for (const a of data) for (const b of data) {
    if (a === b) continue;
    for (const c of a.cols) {
      const j = b.cols.findIndex((x) => x.toLowerCase() === c.toLowerCase()); if (j < 0) continue;
      const rel = { from: { table: a.name, col: c }, to: { table: b.name, col: b.cols[j] } };
      if (M.rels.some((r) => r.from.table === a.name && r.from.col === c) || out.some((r) => r.from.table === a.name && r.from.col === c)) continue;
      // η πλευρά «πολλά» έχει διπλότυπα, η «ένα» όχι
      const uniqB = !checkRelationship(wb, rel); const ia = a.cols.indexOf(c); const dupA = new Set(a.rows.map((r) => keyOf(r[ia]))).size < a.rows.length;
      if (uniqB && (dupA || a.rows.length > b.rows.length)) out.push(rel);
    }
  }
  return out;
}
