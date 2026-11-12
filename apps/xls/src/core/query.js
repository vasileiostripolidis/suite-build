// Απλοποιημένο Power Query: ερώτημα = προέλευση + βήματα μετασχηματισμού, φόρτωση ως πίνακας σε φύλλο, ανανέωση.
// wb.queries = [{ id, name, source, steps:[{op,…}], load:{ sheet(όνομα), table(όνομα) } | null }]
// Προελεύσεις: { kind:'csv', name, path?, text, sep?, decimalComma? } · { kind:'table', name } · { kind:'range', ref } · { kind:'query', name }
import { parseCSV, detectSeparator, detectDecimalComma, convertField as convRaw } from '../io/csv.js';
const convertField = (s, o) => convRaw(String(s), o).v;
import { tableData } from './model.js';
import { isErr, fromSerial, dateSerial } from '../engine/values.js';

/** Περιγραφές βημάτων (για τη λίστα «Εφαρμοσμένα βήματα»). */
export const STEP_LABEL = {
  promote: 'Προαγωγή κεφαλίδων', demote: 'Χρήση κεφαλίδων ως πρώτη γραμμή', remove: 'Κατάργηση στηλών', keep: 'Διατήρηση στηλών', rename: 'Μετονομασία στήλης', type: 'Αλλαγή τύπου',
  filter: 'Φιλτραρισμένες γραμμές', sort: 'Ταξινόμηση γραμμών', distinct: 'Κατάργηση διπλοτύπων', blank: 'Κατάργηση κενών γραμμών', top: 'Διατήρηση πρώτων γραμμών', skip: 'Κατάργηση πρώτων γραμμών',
  split: 'Διαίρεση στήλης', merge: 'Συγχώνευση στηλών', add: 'Προσαρμοσμένη στήλη', index: 'Στήλη ευρετηρίου', replace: 'Αντικατάσταση τιμών', trim: 'Περικοπή κενών', upper: 'ΚΕΦΑΛΑΙΑ', lower: 'πεζά', proper: 'Κεφαλαίο Πρώτο',
  fillDown: 'Συμπλήρωση προς τα κάτω', group: 'Ομαδοποίηση', unpivot: 'Κατάργηση συγκέντρωσης στηλών', join: 'Συγχώνευση ερωτημάτων', append: 'Προσάρτηση ερωτημάτων',
};
export const TYPES = { any: 'Οποιοσδήποτε', text: 'Κείμενο', number: 'Δεκαδικός αριθμός', int: 'Ακέραιος αριθμός', date: 'Ημερομηνία', bool: 'Αληθές/Ψευδές' };
export const FILTER_OPS = { eq: 'ισούται με', ne: 'δεν ισούται με', gt: 'μεγαλύτερο από', ge: 'μεγαλύτερο ή ίσο με', lt: 'μικρότερο από', le: 'μικρότερο ή ίσο με', contains: 'περιέχει', notContains: 'δεν περιέχει', starts: 'αρχίζει από', ends: 'τελειώνει σε', notEmpty: 'δεν είναι κενό', empty: 'είναι κενό' };
export const AGG = { sum: 'Άθροισμα', average: 'Μέσος όρος', min: 'Ελάχιστο', max: 'Μέγιστο', count: 'Πλήθος γραμμών', distinct: 'Πλήθος διακριτών' };

const text = (v) => (v == null ? '' : isErr(v) ? v.code : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v));
const keyOf = (v) => (v == null || v === '' ? '' : typeof v === 'string' ? 's:' + v : 'v:' + String(v));
const cmp = (a, b) => { if (a == null || a === '') return b == null || b === '' ? 0 : 1; if (b == null || b === '') return -1; if (typeof a === 'number' && typeof b === 'number') return a - b; return text(a).localeCompare(text(b), 'el', { numeric: true, sensitivity: 'base' }); };
const uniqName = (cols, n) => { let x = n; let i = 1; while (cols.includes(x)) x = `${n}.${i++}`; return x; };
const colIx = (t, c) => { const i = t.cols.indexOf(c); if (i < 0) throw new Error(`Δεν βρέθηκε η στήλη «${c}».`); return i; };
function toType(v, ty, dc) {
  if (v == null || v === '') return null; if (isErr(v)) return v;
  switch (ty) {
    case 'text': return text(v);
    case 'number': case 'int': { let n = typeof v === 'number' ? v : typeof v === 'boolean' ? +v : Number(dc ? String(v).replace(/\./g, '').replace(',', '.') : String(v).replace(/,(?=\d{3}\b)/g, '')); if (!Number.isFinite(n)) { const c = convertField(String(v), { decimalComma: dc }); n = typeof c === 'number' ? c : NaN; } if (!Number.isFinite(n)) return { code: '#VALUE!' }; return ty === 'int' ? Math.round(n) : n; }
    case 'date': { if (typeof v === 'number') return Math.floor(v); const c = convertField(String(v), { decimalComma: dc, dayFirst: true }); if (typeof c === 'number') return Math.floor(c); const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(String(v)); return m ? dateSerial(+m[1], +m[2], +m[3]) : { code: '#VALUE!' }; }
    case 'bool': { if (typeof v === 'boolean') return v; const s = text(v).toLowerCase(); return ['true', 'αληθές', '1', 'ναι', 'yes'].includes(s) ? true : ['false', 'ψευδές', '0', 'όχι', 'no'].includes(s) ? false : { code: '#VALUE!' }; }
    default: return v;
  }
}
/** Τύπος που μαντεύεται για μια στήλη (για την αυτόματη «Αλλαγή τύπου» μετά την προαγωγή κεφαλίδων). */
export function guessType(vals) { const x = vals.filter((v) => v != null && v !== ''); if (!x.length) return 'any'; if (x.every((v) => typeof v === 'number')) return x.every(Number.isInteger) ? 'int' : 'number'; if (x.every((v) => typeof v === 'boolean')) return 'bool'; return 'text'; }

/** Προσαρμοσμένη στήλη: τύπος με [Στήλη], αριθμούς, "κείμενα", + - * / &, και τις IF, ROUND, UPPER, LOWER, LEN, LEFT, RIGHT, YEAR, MONTH. */
export function compileColumnExpr(src, cols) {
  const s = String(src || '').replace(/^\s*=/, ''); let i = 0;
  const ws = () => { while (/\s/.test(s[i] || '')) i++; }; const peek = () => { ws(); return s[i]; };
  const err = (m) => { throw new Error(m); };
  function prim() {
    ws(); const ch = s[i];
    if (ch === '(') { i++; const e = cmpE(); if (peek() !== ')') err('Λείπει «)»'); i++; return e; }
    if (ch === '-') { i++; const e = prim(); return (r) => { const v = e(r); return typeof v === 'number' ? -v : null; }; }
    if (ch === '[') { const j = s.indexOf(']', i); if (j < 0) err('Λείπει «]»'); const n = s.slice(i + 1, j); i = j + 1; const k = cols.indexOf(n); if (k < 0) err(`Δεν βρέθηκε η στήλη [${n}]`); return (r) => r[k]; }
    if (ch === '"') { const j = s.indexOf('"', i + 1); if (j < 0) err('Λείπει «"»'); const v = s.slice(i + 1, j); i = j + 1; return () => v; }
    const m = /^\d+(?:[.,]\d+)?/.exec(s.slice(i)); if (m) { i += m[0].length; const v = +m[0].replace(',', '.'); return () => v; }
    const f = /^([A-Za-z]+)\s*\(/.exec(s.slice(i));
    if (f) {
      i += f[0].length; const args = []; if (peek() !== ')') for (;;) { args.push(cmpE()); if (peek() === ',' || peek() === ';') { i++; continue; } break; } if (peek() !== ')') err('Λείπει «)»'); i++;
      const F = f[1].toUpperCase(); const a = (k, r) => args[k]?.(r);
      const fns = { IF: (r) => (a(0, r) ? a(1, r) : a(2, r) ?? null), ROUND: (r) => { const v = a(0, r); const d = a(1, r) || 0; return typeof v === 'number' ? Math.round(v * 10 ** d) / 10 ** d : null; }, UPPER: (r) => text(a(0, r)).toLocaleUpperCase('el'), LOWER: (r) => text(a(0, r)).toLocaleLowerCase('el'), LEN: (r) => text(a(0, r)).length, LEFT: (r) => text(a(0, r)).slice(0, a(1, r) ?? 1), RIGHT: (r) => { const t = text(a(0, r)); const n = a(1, r) ?? 1; return n ? t.slice(-n) : ''; }, YEAR: (r) => { const v = a(0, r); return typeof v === 'number' ? fromSerial(v).y : null; }, MONTH: (r) => { const v = a(0, r); return typeof v === 'number' ? fromSerial(v).m : null; }, TEXT: (r) => text(a(0, r)), NUMBER: (r) => toType(a(0, r), 'number') };
      if (!fns[F]) err(`Άγνωστη συνάρτηση ${f[1]}`); return fns[F];
    }
    return err('Μη έγκυρος τύπος στήλης');
  }
  const num = (v) => (typeof v === 'number' ? v : v == null || v === '' ? 0 : Number(v));
  function mul() { let e = prim(); for (;;) { const c = peek(); if (c !== '*' && c !== '/') return e; i++; const a = e; const b = prim(); e = c === '*' ? (r) => num(a(r)) * num(b(r)) : (r) => { const d = num(b(r)); return d === 0 ? null : num(a(r)) / d; }; } }
  function add() { let e = mul(); for (;;) { const c = peek(); if (c !== '+' && c !== '-' && c !== '&') return e; i++; const a = e; const b = mul(); e = c === '&' ? (r) => text(a(r)) + text(b(r)) : c === '+' ? (r) => num(a(r)) + num(b(r)) : (r) => num(a(r)) - num(b(r)); } }
  function cmpE() { const e = add(); const c = peek(); if (!'<>='.includes(c || 'x')) return e; let op = s[i++]; if (s[i] === '=' || (op === '<' && s[i] === '>')) op += s[i++]; const b = add(); return (r) => { const x = e(r); const y = b(r); const d = cmp(x, y); return op === '=' ? d === 0 : op === '<>' ? d !== 0 : op === '<' ? d < 0 : op === '>' ? d > 0 : op === '<=' ? d <= 0 : d >= 0; }; }
  const f = cmpE(); ws(); if (i < s.length) err('Περιττοί χαρακτήρες στο τέλος του τύπου'); return f;
}

/** Δεδομένα προέλευσης → { cols, rows } */
export function loadSource(wb, src, ctx = {}) {
  if (src.kind === 'csv') {
    const sep = src.sep || detectSeparator(src.text || ''); const raw = parseCSV(src.text || '', sep); const dc = src.decimalComma ?? detectDecimalComma(raw, sep);
    const n = Math.max(0, ...raw.map((r) => r.length)); const fmts = new Array(n).fill(null);
    const rows = raw.filter((r) => r.some((x) => x !== '')).map((r, ri) => Array.from({ length: n }, (_, j) => { if (r[j] == null || r[j] === '') return null; const c = convRaw(r[j], { decimalComma: dc }); if (ri > 0 && c.fmt && !fmts[j]) fmts[j] = c.fmt; return c.v; }));
    return { cols: Array.from({ length: n }, (_, j) => `Column${j + 1}`), rows, decimalComma: dc, fmts };
  }
  if (src.kind === 'table') { const d = tableData(wb, src.name); if (!d) throw new Error(`Δεν βρέθηκε ο πίνακας «${src.name}».`); return { cols: d.cols.slice(), rows: d.rows.map((r) => r.slice()) }; }
  if (src.kind === 'range') {
    const g = ctx.range?.(src.ref); if (!g) throw new Error('Η περιοχή προέλευσης δεν είναι έγκυρη.');
    const rows = []; for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(wb.getValue(g.si, r, c) ?? null); if (row.some((x) => x != null && x !== '')) rows.push(row); }
    return { cols: Array.from({ length: g.c2 - g.c1 + 1 }, (_, j) => `Column${j + 1}`), rows };
  }
  if (src.kind === 'query') { const q = (wb.queries || []).find((x) => x.name === src.name); if (!q) throw new Error(`Δεν βρέθηκε το ερώτημα «${src.name}».`); return runQuery(wb, q, ctx); }
  throw new Error('Άγνωστη προέλευση.');
}
/** Εφαρμογή ενός βήματος (επιστρέφει νέο πίνακα). */
export function applyStep(t, st, wb, ctx = {}) {
  const cols = t.cols.slice(); let rows = t.rows;
  switch (st.op) {
    case 'promote': { const h = rows[0] || []; const used = []; const names = cols.map((c, j) => { const n = uniqName(used, text(h[j]).trim() || `Column${j + 1}`); used.push(n); return n; }); return { cols: names, rows: rows.slice(1) }; }
    case 'demote': return { cols: cols.map((_, j) => `Column${j + 1}`), rows: [cols.slice(), ...rows] };
    case 'remove': { const drop = new Set(st.cols.map((c) => colIx(t, c))); return { cols: cols.filter((_, j) => !drop.has(j)), rows: rows.map((r) => r.filter((_, j) => !drop.has(j))) }; }
    case 'keep': { const ix = st.cols.map((c) => colIx(t, c)); return { cols: ix.map((j) => cols[j]), rows: rows.map((r) => ix.map((j) => r[j])) }; }
    case 'rename': { const j = colIx(t, st.col); if (cols.includes(st.to) && st.to !== st.col) throw new Error(`Υπάρχει ήδη στήλη «${st.to}».`); cols[j] = st.to; return { cols, rows }; }
    case 'type': { const ix = (st.cols || [st.col]).map((c) => colIx(t, c)); const tys = st.types || ix.map(() => st.to); return { cols, rows: rows.map((r) => { const x = r.slice(); ix.forEach((j, k) => { x[j] = toType(x[j], tys[k], t.decimalComma); }); return x; }) }; }
    case 'filter': {
      const j = colIx(t, st.col); const v = st.value; const vs = text(v).toLowerCase(); const vn = typeof v === 'number' ? v : Number(v);
      const test = (x) => { const s = text(x).toLowerCase(); const c = typeof x === 'number' && Number.isFinite(vn) ? x - vn : cmp(x, v);
        switch (st.cmp) { case 'eq': return typeof x === 'number' && Number.isFinite(vn) ? x === vn : s === vs; case 'ne': return typeof x === 'number' && Number.isFinite(vn) ? x !== vn : s !== vs; case 'gt': return c > 0; case 'ge': return c >= 0; case 'lt': return c < 0; case 'le': return c <= 0; case 'contains': return s.includes(vs); case 'notContains': return !s.includes(vs); case 'starts': return s.startsWith(vs); case 'ends': return s.endsWith(vs); case 'notEmpty': return x != null && x !== ''; case 'empty': return x == null || x === ''; case 'in': return (st.values || []).some((y) => keyOf(y) === keyOf(x)); default: return true; } };
      return { cols, rows: rows.filter((r) => test(r[j])) };
    }
    case 'sort': { const keys = (st.keys || [{ col: st.col, desc: st.desc }]).map((k) => [colIx(t, k.col), k.desc ? -1 : 1]); return { cols, rows: rows.map((r, i) => [r, i]).sort((a, b) => { for (const [j, d] of keys) { const c = cmp(a[0][j], b[0][j]); if (c) return c * d; } return a[1] - b[1]; }).map((x) => x[0]) }; }
    case 'distinct': { const ix = st.cols?.length ? st.cols.map((c) => colIx(t, c)) : cols.map((_, j) => j); const seen = new Set(); return { cols, rows: rows.filter((r) => { const k = ix.map((j) => keyOf(r[j])).join('\u0001'); if (seen.has(k)) return false; seen.add(k); return true; }) }; }
    case 'blank': return { cols, rows: rows.filter((r) => r.some((x) => x != null && x !== '')) };
    case 'top': return { cols, rows: rows.slice(0, st.n) };
    case 'skip': return { cols, rows: rows.slice(st.n) };
    case 'split': {
      const j = colIx(t, st.col); const d = st.delim ?? ','; const parts = rows.map((r) => (r[j] == null ? [] : text(r[j]).split(d)));
      const n = Math.max(1, Math.min(st.max || 50, ...[Math.max(1, ...parts.map((p) => p.length))])); const names = []; for (let k = 0; k < n; k++) names.push(uniqName([...cols, ...names], `${st.col}.${k + 1}`));
      return { cols: [...cols.slice(0, j), ...names, ...cols.slice(j + 1)], rows: rows.map((r, i) => { const p = parts[i]; const extra = Array.from({ length: n }, (_, k) => (k === n - 1 ? p.slice(k).join(d) : p[k]) || null).map((x) => (x == null ? null : convertField(x.trim(), {}))); return [...r.slice(0, j), ...extra, ...r.slice(j + 1)]; }) };
    }
    case 'merge': { const ix = st.cols.map((c) => colIx(t, c)); const name = uniqName(cols.filter((_, j) => !ix.includes(j)), st.name || 'Συγχωνευμένη'); const first = Math.min(...ix); const keep = cols.map((_, j) => j).filter((j) => !ix.includes(j)); const at = keep.filter((j) => j < first).length; const nc = keep.map((j) => cols[j]); nc.splice(at, 0, name); return { cols: nc, rows: rows.map((r) => { const x = keep.map((j) => r[j]); x.splice(at, 0, ix.map((j) => text(r[j])).join(st.sep ?? ' ')); return x; }) }; }
    case 'add': { const f = compileColumnExpr(st.formula, cols); const name = uniqName(cols, st.name || 'Προσαρμογή'); return { cols: [...cols, name], rows: rows.map((r) => { let v; try { v = f(r); } catch { v = { code: '#VALUE!' }; } if (typeof v === 'number' && !Number.isFinite(v)) v = null; return [...r, v ?? null]; }) }; }
    case 'index': { const name = uniqName(cols, st.name || 'Ευρετήριο'); const s0 = st.start ?? 1; return { cols: [...cols, name], rows: rows.map((r, i) => [...r, s0 + i]) }; }
    case 'replace': { const ix = (st.cols || [st.col]).map((c) => colIx(t, c)); return { cols, rows: rows.map((r) => { const x = r.slice(); for (const j of ix) { if (st.whole !== false && keyOf(x[j]) === keyOf(st.find) || text(x[j]) === text(st.find)) x[j] = st.with === '' ? null : convertField(String(st.with ?? ''), {}); else if (st.whole === false && typeof x[j] === 'string' && st.find) x[j] = x[j].split(String(st.find)).join(String(st.with ?? '')); } return x; }) }; }
    case 'trim': case 'upper': case 'lower': case 'proper': {
      const ix = (st.cols || [st.col]).map((c) => colIx(t, c));
      const f = st.op === 'trim' ? (s) => s.trim().replace(/\s+/g, ' ') : st.op === 'upper' ? (s) => s.toLocaleUpperCase('el') : st.op === 'lower' ? (s) => s.toLocaleLowerCase('el') : (s) => s.toLocaleLowerCase('el').replace(/(^|[\s\-'(])(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase('el'));
      return { cols, rows: rows.map((r) => { const x = r.slice(); for (const j of ix) if (typeof x[j] === 'string') x[j] = f(x[j]); return x; }) };
    }
    case 'fillDown': { const ix = (st.cols || [st.col]).map((c) => colIx(t, c)); const last = {}; return { cols, rows: rows.map((r) => { const x = r.slice(); for (const j of ix) { if (x[j] == null || x[j] === '') x[j] = last[j] ?? null; else last[j] = x[j]; } return x; }) }; }
    case 'group': {
      const kx = st.keys.map((c) => colIx(t, c)); const aggs = st.aggs.map((a) => ({ ...a, j: a.fn === 'count' ? -1 : colIx(t, a.col) })); const groups = new Map();
      for (const r of rows) { const k = kx.map((j) => keyOf(r[j])).join('\u0001'); if (!groups.has(k)) groups.set(k, { key: kx.map((j) => r[j]), rows: [] }); groups.get(k).rows.push(r); }
      const out = [...groups.values()].map((g) => [...g.key, ...aggs.map((a) => { if (a.fn === 'count') return g.rows.length; const v = g.rows.map((r) => r[a.j]); const nums = v.filter((x) => typeof x === 'number');
        switch (a.fn) { case 'sum': return nums.reduce((s, x) => s + x, 0); case 'average': return nums.length ? nums.reduce((s, x) => s + x, 0) / nums.length : null; case 'min': return nums.length ? Math.min(...nums) : null; case 'max': return nums.length ? Math.max(...nums) : null; case 'distinct': return new Set(v.filter((x) => x != null && x !== '').map(keyOf)).size; default: return null; } })]);
      return { cols: [...st.keys, ...aggs.map((a, i) => uniqName(st.keys, a.name || `${AGG[a.fn]}${a.col ? ' ' + a.col : ''}` || `Στήλη${i + 1}`))], rows: out };
    }
    case 'unpivot': { const ix = new Set(st.cols.map((c) => colIx(t, c))); const keep = cols.map((_, j) => j).filter((j) => !ix.has(j)); const out = []; for (const r of rows) for (const j of ix) if (r[j] != null && r[j] !== '') out.push([...keep.map((k) => r[k]), cols[j], r[j]]); return { cols: [...keep.map((k) => cols[k]), st.attr || 'Χαρακτηριστικό', st.value || 'Τιμή'], rows: out }; }
    case 'join': {
      const other = (wb.queries || []).find((q) => q.name === st.with); if (!other) throw new Error(`Δεν βρέθηκε το ερώτημα «${st.with}».`); if ((ctx.depth || 0) > 8) throw new Error('Κυκλική αναφορά ερωτημάτων.');
      const o = runQuery(wb, other, { ...ctx, depth: (ctx.depth || 0) + 1 }); const j = colIx(t, st.col); const oj = colIx(o, st.otherCol);
      const take = (st.take?.length ? st.take : o.cols.filter((_, k) => k !== oj)).map((c) => colIx(o, c)); const look = new Map(); for (const r of o.rows) { const k = keyOf(r[oj]); if (!look.has(k)) look.set(k, []); look.get(k).push(r); }
      const names = []; for (const k of take) names.push(uniqName([...cols, ...names], `${st.with}.${o.cols[k]}`));
      const out = []; for (const r of rows) { const hits = look.get(keyOf(r[j])); if (!hits) { if (st.kind !== 'inner') out.push([...r, ...take.map(() => null)]); continue; } for (const h of hits) out.push([...r, ...take.map((k) => h[k])]); }
      return { cols: [...cols, ...names], rows: out };
    }
    case 'append': {
      const other = (wb.queries || []).find((q) => q.name === st.with); if (!other) throw new Error(`Δεν βρέθηκε το ερώτημα «${st.with}».`); if ((ctx.depth || 0) > 8) throw new Error('Κυκλική αναφορά ερωτημάτων.');
      const o = runQuery(wb, other, { ...ctx, depth: (ctx.depth || 0) + 1 }); const all = [...cols]; for (const c of o.cols) if (!all.includes(c)) all.push(c);
      const map = (tt) => (r) => all.map((c) => { const k = tt.cols.indexOf(c); return k < 0 ? null : r[k]; });
      return { cols: all, rows: [...rows.map(map(t)), ...o.rows.map(map(o))] };
    }
    default: throw new Error(`Άγνωστο βήμα «${st.op}».`);
  }
}
/** Εκτέλεση ερωτήματος έως (και) το βήμα `upto` (προεπιλογή: όλα). */
export function runQuery(wb, q, ctx = {}, upto = Infinity) {
  let t = loadSource(wb, q.source, ctx); const dc = t.decimalComma;
  (q.steps || []).forEach((st, i) => { if (i < upto && !st.disabled) { try { t = applyStep(t, st, wb, ctx); } catch (e) { e.step = i; throw e; } t.decimalComma = dc; } });
  return t;
}
/** Αρχικά βήματα όπως στο Power Query: για CSV/περιοχή προαγωγή κεφαλίδων και αυτόματη αλλαγή τύπου. */
export function initialSteps(wb, source, ctx) {
  if (source.kind === 'table' || source.kind === 'query') return [];
  const t = loadSource(wb, source, ctx); const steps = [];
  const head = t.rows[0] || []; const looksHeader = head.length && head.every((v) => typeof v === 'string' && v.trim()) && t.rows.slice(1, 6).some((r) => r.some((v) => typeof v !== 'string' && v != null));
  if (looksHeader || source.kind === 'csv') { steps.push({ op: 'promote' }); }
  const t2 = steps.reduce((acc, st) => applyStep(acc, st, wb, ctx), t);
  const types = t2.cols.map((_, j) => (t.fmts?.[j] && /y/.test(t.fmts[j]) ? 'date' : guessType(t2.rows.slice(0, 200).map((r) => r[j]))));
  if (types.some((x) => x !== 'any' && x !== 'text')) steps.push({ op: 'type', cols: t2.cols.slice(), types });
  return steps;
}
/** Σύντομη περιγραφή βήματος. */
export function stepText(st) {
  const L = STEP_LABEL[st.op] || st.op; const c = st.cols ? st.cols.join(', ') : st.col;
  switch (st.op) {
    case 'rename': return `${L}: ${st.col} → ${st.to}`;
    case 'filter': return `${L}: ${st.col} ${FILTER_OPS[st.cmp] || ''}${['notEmpty', 'empty'].includes(st.cmp) ? '' : ' ' + (st.cmp === 'in' ? (st.values || []).length + ' τιμές' : text(st.value))}`;
    case 'sort': return `${L}: ${(st.keys || [{ col: st.col, desc: st.desc }]).map((k) => k.col + (k.desc ? ' ↓' : ' ↑')).join(', ')}`;
    case 'type': return st.types ? `${L} (${st.cols.length} στήλες)` : `${L}: ${c} → ${TYPES[st.to]}`;
    case 'top': case 'skip': return `${L}: ${st.n}`;
    case 'add': return `${L}: ${st.name}`;
    case 'group': return `${L}: ${st.keys.join(', ')}`;
    case 'join': case 'append': return `${L}: ${st.with}`;
    case 'replace': return `${L}: ${c} «${text(st.find)}» → «${text(st.with)}»`;
    default: return c ? `${L}: ${c}` : L;
  }
}
