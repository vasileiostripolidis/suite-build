// Ανάλυση τύπων του Excel: λεκτική ανάλυση → συντακτικό δέντρο (AST).
// Κόμβοι: num, str, bool, err, ref, range (ή στήλες/γραμμές), name, func, un, bin, pct, arr, union, isect, call (LAMBDA κλήση)
import { colIndex, MAX_COLS, MAX_ROWS } from './address.js';
import { ERR_BY_CODE } from './values.js';

export class ParseError extends Error {}

const OPS = ['<>', '>=', '<=', '+', '-', '*', '/', '^', '&', '=', '<', '>', '%', ':', ',', ';', '(', ')', '{', '}', '!', '@', '#'];

/** Λεκτική ανάλυση. */
export function tokenize(src) {
  const t = []; let i = 0; const n = src.length; let start = 0; let tl = 0;
  const fin = () => { for (let k = tl; k < t.length; k++) t[k].raw = src.slice(start, i); };
  while (i < n) {
    fin(); start = i; tl = t.length;
    const ch = src[i];
    if (ch === ' ' || ch === '\n' || ch === '\r' || ch === '\t') { let j = i; while (j < n && /\s/.test(src[j])) j++; t.push({ k: 'ws', v: src.slice(i, j) }); i = j; continue; }
    if (ch === '"') { let s = ''; i++; for (;;) { if (i >= n) throw new ParseError('Δεν κλείνουν τα εισαγωγικά'); if (src[i] === '"') { if (src[i + 1] === '"') { s += '"'; i += 2; continue; } i++; break; } s += src[i++]; } t.push({ k: 'str', v: s }); continue; }
    if (ch === "'") { let s = ''; i++; for (;;) { if (i >= n) throw new ParseError('Δεν κλείνει το όνομα φύλλου'); if (src[i] === "'") { if (src[i + 1] === "'") { s += "'"; i += 2; continue; } i++; break; } s += src[i++]; } if (src[i] !== '!') throw new ParseError('Αναμενόταν «!» μετά το όνομα φύλλου'); i++; t.push({ k: 'sheet', v: s }); continue; }
    if (ch === '#') { const m = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|CIRC!|BUSY!)/i.exec(src.slice(i)); if (!m) { t.push({ k: 'op', v: '#' }); i++; continue; } t.push({ k: 'err', v: m[0].toUpperCase() }); i += m[0].length; continue; }
    const num = /^(\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(src.slice(i));
    if (num && !/^\d+:/.test(src.slice(i)) && !/^[A-Za-z_\\]/.test(src[i + num[0].length] || '')) { t.push({ k: 'num', v: +num[0] }); i += num[0].length; continue; }
    // 3Δ αναφορά χωρίς εισαγωγικά: Φύλλο1:Φύλλο3!A1
    const s3 = /^([A-Za-z_\\À-￿][\w.À-￿]*):([A-Za-z_\\À-￿][\w.À-￿]*)!/.exec(src.slice(i));
    if (s3 && !/^\$?[A-Za-z]{1,3}\$?\d+$/.test(s3[2])) { t.push({ k: 'sheet', v: s3[1] + ':' + s3[2] }); i += s3[0].length; continue; }
    // αναγνωριστικό: συνάρτηση, όνομα, αναφορά, φύλλο!, TRUE/FALSE, γραμμές «1:3»
    const id = /^(?:\$?[A-Za-z]{1,3}\$?\d+(?![\w.À-￿])|\$[A-Za-z]{1,3}(?![\w.À-￿])|[A-Za-z_\\À-￿][\w.\\?À-￿]*|\$?\d+)/.exec(src.slice(i));
    if (id) {
      let v = id[0]; i += v.length;
      if (src[i] === '!') { t.push({ k: 'sheet', v }); i++; continue; }
      // structured reference: Table1[Col] / Table1[[#Headers],[Col]]
      if (src[i] === '[' && /^[A-Za-z_\\À-￿]/.test(v)) { let depth = 0; let j = i; do { if (src[j] === '[') depth++; else if (src[j] === ']') depth--; j++; } while (j < n && depth > 0); t.push({ k: 'sref', v: v + src.slice(i, j) }); i = j; continue; }
      if (/^\$?\d+$/.test(v) && src[i] !== ':') { t.push({ k: 'num', v: +v.replace('$', '') }); continue; }
      t.push({ k: 'id', v }); continue;
    }
    if (ch === '[') { let depth = 0; let j = i; do { if (src[j] === '[') depth++; else if (src[j] === ']') depth--; j++; } while (j < n && depth > 0); t.push({ k: 'sref', v: src.slice(i, j) }); i = j; continue; }
    const op = OPS.find((o) => src.startsWith(o, i));
    if (op) { t.push({ k: 'op', v: op }); i += op.length; continue; }
    throw new ParseError(`Μη αναμενόμενος χαρακτήρας «${ch}»`);
  }
  fin();
  return t;
}

const REF_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/;
const COL_RE = /^(\$?)([A-Za-z]{1,3})$/;
const ROW_RE = /^(\$?)(\d{1,7})$/;

/** Συντακτική ανάλυση τύπου (χωρίς το αρχικό «=»). */
export function parse(src) {
  const toks = tokenize(src);
  let p = 0;
  const peek = (o = 0) => { let k = p; let c = 0; while (k < toks.length) { if (toks[k].k !== 'ws') { if (c === o) return toks[k]; c++; } k++; } return undefined; };
  const wsAhead = () => toks[p]?.k === 'ws';
  const skipWs = () => { while (toks[p]?.k === 'ws') p++; };
  const next = () => { skipWs(); return toks[p++]; };
  const isOp = (v) => { const t = peek(); return t && t.k === 'op' && t.v === v; };
  const expect = (v) => { const t = next(); if (!t || t.k !== 'op' || t.v !== v) throw new ParseError(`Αναμενόταν «${v}»`); };

  function cellRef(txt, sheet) {
    const m = REF_RE.exec(txt); if (!m) return null; const c = colIndex(m[2]); const r = +m[4] - 1;
    if (c < 0 || c >= MAX_COLS || r < 0 || r >= MAX_ROWS) return null;
    return { t: 'ref', sheet, r, c, absC: !!m[1], absR: !!m[3] };
  }
  function rangeEnd(a, sheet) {
    // a: κόμβος ref/col/row· μετά το «:» ακολουθεί το άλλο άκρο
    const t = next(); if (!t || (t.k !== 'id' && t.k !== 'num')) throw new ParseError('Μη έγκυρη περιοχή');
    const txt = t.k === 'num' ? String(t.v) : t.v;
    if (a.t === 'ref') { const b = cellRef(txt, sheet); if (!b) throw new ParseError('Μη έγκυρη περιοχή'); return { t: 'range', sheet, a, b }; }
    if (a.t === 'colref') { const m = COL_RE.exec(txt); if (!m) throw new ParseError('Μη έγκυρη περιοχή'); return { t: 'range', sheet, a: { t: 'ref', r: 0, c: a.c, absR: true, absC: a.absC }, b: { t: 'ref', r: MAX_ROWS - 1, c: colIndex(m[2]), absR: true, absC: !!m[1] }, full: 'col' }; }
    if (a.t === 'rowref') { const m = ROW_RE.exec(txt); if (!m) throw new ParseError('Μη έγκυρη περιοχή'); return { t: 'range', sheet, a: { t: 'ref', r: a.r, c: 0, absR: a.absR, absC: true }, b: { t: 'ref', r: +m[2] - 1, c: MAX_COLS - 1, absR: !!m[1], absC: true }, full: 'row' }; }
    throw new ParseError('Μη έγκυρη περιοχή');
  }

  function primary() {
    const t = next();
    if (!t) throw new ParseError('Ημιτελής τύπος');
    if (t.k === 'num') {
      if (isOp(':') && !wsAhead()) { const a = { t: 'rowref', r: t.v - 1, absR: false }; next(); return rangeEnd(a, null); }
      return { t: 'num', v: t.v };
    }
    if (t.k === 'str') return { t: 'str', v: t.v };
    if (t.k === 'err') return { t: 'err', v: ERR_BY_CODE[t.v] };
    if (t.k === 'sref') return { t: 'sref', v: t.v };
    if (t.k === 'sheet') {
      // φύλλο!αναφορά ή φύλλο!όνομα, ή 'Φύλλο1:Φύλλο3'!A1 (3Δ)
      let sheet = t.v; let sheet2 = null; const mm = /^([^:]+):([^:]+)$/.exec(sheet); if (mm) { sheet = mm[1]; sheet2 = mm[2]; }
      const u = next(); if (!u) throw new ParseError('Αναμενόταν αναφορά');
      if (u.k === 'err') return { t: 'err', v: ERR_BY_CODE[u.v] };
      const txt = u.k === 'num' ? String(u.v) : u.v;
      const node = refOrName(txt, sheet); if (sheet2) node.sheet2 = sheet2; return node;
    }
    if (t.k === 'id') {
      // συνάρτηση;
      if (isOp('(') && !wsAhead()) { next(); const args = []; if (!isOp(')')) { do { args.push(isOp(',') || isOp(')') ? { t: 'missing' } : expr()); } while (isOp(',') && next()); } expect(')'); return { t: 'func', name: t.v.toUpperCase().replace(/^_XLFN\.|^_XLWS\./, ''), args }; }
      if (/^true$/i.test(t.v)) return { t: 'bool', v: true };
      if (/^false$/i.test(t.v)) return { t: 'bool', v: false };
      return refOrName(t.v, null);
    }
    if (t.k === 'op' && t.v === '(') { const e = expr(); if (isOp(',')) { const refs = [e]; while (isOp(',')) { next(); refs.push(expr()); } expect(')'); return { t: 'union', refs }; } expect(')'); return { t: 'paren', e }; }
    if (t.k === 'op' && t.v === '{') return arrayLit();
    throw new ParseError(`Μη αναμενόμενο «${t.v}»`);
  }
  function refOrName(txt, sheet) {
    const r = cellRef(txt, sheet);
    if (r) { const n1 = peek(1); const n2 = peek(2); if (isOp(':') && n1 && (n1.k === 'id' || n1.k === 'num') && !(n2 && n2.k === 'op' && n2.v === '(')) { next(); return rangeEnd(r, sheet); } return r; }
    const cm = COL_RE.exec(txt); if (cm && isOp(':')) { next(); return rangeEnd({ t: 'colref', c: colIndex(cm[2]), absC: !!cm[1] }, sheet); }
    const rm = ROW_RE.exec(txt); if (rm && isOp(':')) { next(); return rangeEnd({ t: 'rowref', r: +rm[2] - 1, absR: !!rm[1] }, sheet); }
    return { t: 'name', name: txt, sheet };
  }
  function arrayLit() {
    const rows = [[]];
    for (;;) {
      let neg = false; if (isOp('-')) { next(); neg = true; } else if (isOp('+')) next();
      const t = next(); let v;
      if (!t) throw new ParseError('Ημιτελής πίνακας');
      if (t.k === 'num') v = neg ? -t.v : t.v; else if (t.k === 'str') v = t.v; else if (t.k === 'err') v = ERR_BY_CODE[t.v]; else if (t.k === 'id' && /^(true|false)$/i.test(t.v)) v = /^true$/i.test(t.v); else throw new ParseError('Μη έγκυρη τιμή πίνακα');
      rows[rows.length - 1].push(v);
      const s = next(); if (!s || s.k !== 'op') throw new ParseError('Ημιτελής πίνακας');
      if (s.v === '}') break; if (s.v === ',') continue; if (s.v === ';') { rows.push([]); continue; }
      throw new ParseError('Μη έγκυρος πίνακας');
    }
    if (rows.some((r) => r.length !== rows[0].length)) throw new ParseError('Οι γραμμές του πίνακα πρέπει να έχουν ίδιο μήκος');
    return { t: 'arr', v: rows };
  }
  // προτεραιότητες: σύγκριση < & < +- < */ < ^ < % < μοναδιαίο < :/κενό/,(ένωση εντός παρενθέσεων)
  function postfix() {
    let e = refOps();
    // άμεση κλήση λάμδα: LAMBDA(x,x+1)(5) ή όνομα(…)(…)
    while (isOp('(') && !wsAhead() && (e.t === 'func' || e.t === 'call' || e.t === 'name')) { next(); const args = []; if (!isOp(')')) { do { args.push(isOp(',') || isOp(')') ? { t: 'missing' } : expr()); } while (isOp(',') && next()); } expect(')'); e = { t: 'call', fn: e, args }; }
    while (isOp('%')) { next(); e = { t: 'pct', e }; }
    return e;
  }
  function refOps() {
    let e = primary();
    for (;;) {
      // τομή: κενό ανάμεσα σε δύο αναφορές
      if (wsAhead() && isRefNode(e)) { const save = p; skipWs(); const t = toks[p]; if (t && (t.k === 'id' || t.k === 'sheet' || (t.k === 'op' && t.v === '(')) && !(t.k === 'id' && toks[p + 1]?.k === 'op' && toks[p + 1].v === '(' && !REF_RE.test(t.v))) { const b = primary(); if (isRefNode(b)) { e = { t: 'isect', a: e, b }; continue; } p = save; return e; } p = save; }
      if (isOp('#') && !wsAhead() && (e.t === 'ref' || e.t === 'name')) { next(); e = { t: 'spillref', e }; continue; }
      if (isOp(':') && isRefNode(e)) { next(); const b = primary(); e = { t: 'rangeop', a: e, b }; continue; }
      return e;
    }
  }
  const isRefNode = (e) => ['ref', 'range', 'name', 'isect', 'rangeop', 'union', 'sref', 'spillref'].includes(e.t) || (e.t === 'func' && ['INDEX', 'OFFSET', 'INDIRECT', 'CHOOSE', 'IF', 'XLOOKUP'].includes(e.name)) || (e.t === 'paren' && isRefNode(e.e));
  function unary() {
    if (isOp('-')) { next(); return { t: 'un', op: '-', e: unary() }; }
    if (isOp('+')) { next(); return unary(); }
    if (isOp('@')) { next(); return { t: 'at', e: unary() }; }
    return postfix();
  }
  function pow() { let e = unary(); while (isOp('^')) { next(); e = { t: 'bin', op: '^', a: e, b: unary() }; } return e; }
  function mul() { let e = pow(); while (isOp('*') || isOp('/')) { const op = next().v; e = { t: 'bin', op, a: e, b: pow() }; } return e; }
  function add() { let e = mul(); while (isOp('+') || isOp('-')) { const op = next().v; e = { t: 'bin', op, a: e, b: mul() }; } return e; }
  function cat() { let e = add(); while (isOp('&')) { next(); e = { t: 'bin', op: '&', a: e, b: add() }; } return e; }
  function cmp() { let e = cat(); for (;;) { const t = peek(); if (t && t.k === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(t.v)) { next(); e = { t: 'bin', op: t.v, a: e, b: cat() }; } else return e; } }
  function expr() { return cmp(); }

  skipWs();
  const tree = expr(); skipWs();
  if (p < toks.length) {
    // ένωση στο ανώτατο επίπεδο (π.χ. σε ονόματα): A1,B2
    if (isOp(',')) { const refs = [tree]; while (isOp(',')) { next(); refs.push(expr()); } skipWs(); if (p >= toks.length) return { t: 'union', refs }; }
    throw new ParseError(`Περιττό «${toks[p].v}»`);
  }
  return tree;
}

/** Ένωση εντός παρενθέσεων στις συναρτήσεις: (A1:B2,C3) — υποστηρίζεται μέσω του κόμβου paren με κόμμα. */
export function collectRefs(ast, out = []) {
  if (!ast || typeof ast !== 'object') return out;
  if (ast.t === 'ref' || ast.t === 'range' || ast.t === 'name' || ast.t === 'sref') out.push(ast);
  for (const k of ['a', 'b', 'e', 'fn']) if (ast[k]) collectRefs(ast[k], out);
  if (ast.args) ast.args.forEach((x) => collectRefs(x, out));
  if (ast.refs) ast.refs.forEach((x) => collectRefs(x, out));
  return out;
}
