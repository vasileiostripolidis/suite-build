// Διερμηνέας VBA (υποσύνολο της γλώσσας), κοινός για όλες τις εφαρμογές: λεκτική ανάλυση, συντακτική ανάλυση και εκτέλεση.
// Κάθε εφαρμογή ορίζει όνομα και έγγραφο με configureVba(). Εκτελείται μόνο μέσα στην εφαρμογή και αγγίζει μόνο το έγγραφο: εντολές που φτάνουν στο σύστημα (Shell, CreateObject,
// αρχεία, Declare κ.λπ.) απορρίπτονται για λόγους ασφαλείας.

export class VbaError extends Error { constructor(msg, num = 5, line = null) { super(msg); this.num = num; this.vbLine = line; } }
const FORBIDDEN = new Set(['shell', 'createobject', 'getobject', 'kill', 'open', 'close', 'print#', 'write', 'mkdir', 'rmdir', 'chdir', 'filecopy', 'name', 'sendkeys', 'environ', 'declare', 'setattr', 'savesetting', 'deletesetting', 'getsetting', 'dir', 'filelen', 'shellexecute', 'callbyname', 'macscript', 'appactivate']);
const KW = new Set(['sub', 'function', 'end', 'dim', 'private', 'public', 'static', 'const', 'as', 'if', 'then', 'else', 'elseif', 'for', 'each', 'in', 'to', 'step', 'next', 'do', 'loop', 'while', 'until', 'wend', 'select', 'case', 'with', 'exit', 'call', 'set', 'let', 'and', 'or', 'not', 'xor', 'eqv', 'imp', 'mod', 'is', 'like', 'new', 'nothing', 'true', 'false', 'empty', 'null', 'byval', 'byref', 'optional', 'paramarray', 'on', 'error', 'resume', 'goto', 'redim', 'preserve', 'option', 'explicit', 'property', 'get', 'type', 'enum', 'erase', 'stop', 'friend', 'global', 'withevents', 'declare', 'lib', 'alias', 'base', 'compare', 'binary', 'text', 'debug']);

/* ===================== λεκτική ανάλυση ===================== */
function lexLine(src, lineNo) {
  const t = []; let i = 0;
  while (i < src.length) {
    const c = src[i];
    if (c === ' ' || c === '\t') { i++; continue; }
    if (c === "'") break;
    if (c === '"') { let s = ''; i++; while (i < src.length) { if (src[i] === '"') { if (src[i + 1] === '"') { s += '"'; i += 2; continue; } i++; break; } s += src[i++]; } t.push({ k: 'str', v: s }); continue; }
    if (c === '#' && /^#[^#]+#/.test(src.slice(i)) && !/[A-Za-z_]$/.test(src.slice(0, i).trimEnd())) { const m = src.slice(i).match(/^#([^#]+)#/); t.push({ k: 'num', v: new Date(m[1]).getTime() || 0 }); i += m[0].length; continue; }
    if (/[0-9]/.test(c) || (c === '.' && /[0-9]/.test(src[i + 1] || '') && !(t.length && (t[t.length - 1].k === 'id' || t[t.length - 1].v === ')')))) { const m = src.slice(i).match(/^(\d*\.?\d+(?:[eE][+-]?\d+)?|\d+\.)[#!@%&]?/); t.push({ k: 'num', v: parseFloat(m[1]) }); i += m[0].length; continue; }
    if (c === '&' && /^&[hH][0-9a-fA-F]+&?/.test(src.slice(i))) { const m = src.slice(i).match(/^&[hH]([0-9a-fA-F]+)&?/); t.push({ k: 'num', v: parseInt(m[1], 16) }); i += m[0].length; continue; }
    if (/[A-Za-z_Ͱ-ϿЀ-ӿÀ-ɏ\[]/.test(c)) {
      let m; if (c === '[') { m = src.slice(i).match(/^\[([^\]]*)\]/); t.push({ k: 'id', v: m[1] }); i += m[0].length; continue; }
      m = src.slice(i).match(/^[A-Za-z_Ͱ-ϿЀ-ӿÀ-ɏ][A-Za-z0-9_Ͱ-ϿЀ-ӿÀ-ɏ]*[$%&!#@]?/);
      const w = m[0].replace(/[$%&!#@]$/, ''); const lw = w.toLowerCase();
      if (lw === 'rem' && !t.length) break;
      t.push({ k: KW.has(lw) ? 'kw' : 'id', v: KW.has(lw) ? lw : w }); i += m[0].length; continue;
    }
    const two = src.slice(i, i + 2);
    if (['<>', '<=', '>=', ':='].includes(two)) { t.push({ k: 'op', v: two }); i += 2; continue; }
    if ('+-*/\\^&=<>(),.:;!'.includes(c)) { t.push({ k: 'op', v: c }); i++; continue; }
    throw new VbaError(`Μη αναμενόμενος χαρακτήρας «${c}»`, 1000, lineNo);
  }
  return t;
}
/** Λογικές γραμμές: ενώνει τις συνέχειες « _», χωρίζει στις «:» (εκτός από ετικέτες και :=). */
function logicalLines(code) {
  const raw = code.replace(/\r\n?/g, '\n').split('\n'); const out = []; let buf = ''; let start = 0;
  raw.forEach((l, i) => {
    if (!buf) start = i + 1;
    if (/\s_\s*$/.test(l)) { buf += l.replace(/\s_\s*$/, ' '); return; }
    buf += l; const toks = lexLine(buf, start); buf = '';
    let cur = [];
    // ετικέτα στην αρχή της γραμμής
    if (toks.length >= 2 && toks[0].k === 'id' && toks[1].v === ':' && (toks.length === 2 || toks[2].v !== '=')) { out.push({ toks: [{ k: 'label', v: toks[0].v }], line: start }); toks.splice(0, 2); }
    for (const t of toks) { if (t.k === 'op' && t.v === ':') { if (cur.length) out.push({ toks: cur, line: start }); cur = []; } else cur.push(t); }
    if (cur.length) out.push({ toks: cur, line: start });
  });
  return out;
}

/* ===================== συντακτική ανάλυση ===================== */
function exprParser(toks, line) {
  let p = 0;
  const peek = (o = 0) => toks[p + o]; const isOp = (v, o = 0) => toks[p + o] && (toks[p + o].k === 'op' || toks[p + o].k === 'kw') && toks[p + o].v === v;
  const eat = (v) => { if (!isOp(v)) throw new VbaError(`Αναμενόταν «${v}»`, 1000, line); p++; };
  const prec = [['imp'], ['eqv'], ['xor'], ['or'], ['and']];
  function binLevel(i) {
    if (i >= prec.length) return notLevel();
    let l = binLevel(i + 1);
    while (peek() && peek().k === 'kw' && prec[i].includes(peek().v)) { const o = toks[p++].v; const r = binLevel(i + 1); l = { t: 'bin', o, l, r }; }
    return l;
  }
  function notLevel() { if (isOp('not')) { p++; return { t: 'un', o: 'not', e: notLevel() }; } return cmp(); }
  function cmp() {
    let l = concat();
    while (peek() && ((peek().k === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().v)) || (peek().k === 'kw' && ['is', 'like'].includes(peek().v)))) { const o = toks[p++].v; const r = concat(); l = { t: 'bin', o, l, r }; }
    return l;
  }
  function concat() { let l = add(); while (isOp('&')) { p++; l = { t: 'bin', o: '&', l, r: add() }; } return l; }
  function add() { let l = mod(); while (isOp('+') || isOp('-')) { const o = toks[p++].v; l = { t: 'bin', o, l, r: mod() }; } return l; }
  function mod() { let l = idiv(); while (isOp('mod')) { p++; l = { t: 'bin', o: 'mod', l, r: idiv() }; } return l; }
  function idiv() { let l = mul(); while (isOp('\\')) { p++; l = { t: 'bin', o: '\\', l, r: mul() }; } return l; }
  function mul() { let l = unary(); while (isOp('*') || isOp('/')) { const o = toks[p++].v; l = { t: 'bin', o, l, r: unary() }; } return l; }
  function unary() { if (isOp('-')) { p++; return { t: 'un', o: '-', e: unary() }; } if (isOp('+')) { p++; return unary(); } return pow(); }
  function pow() { let l = postfix(); while (isOp('^')) { p++; l = { t: 'bin', o: '^', l, r: unary() }; } return l; }
  function args() {
    const a = []; if (isOp(')')) return a;
    for (;;) {
      if (isOp(',')) { a.push({ missing: true }); p++; continue; }
      if ((peek()?.k === 'id' || peek()?.k === 'kw') && toks[p + 1]?.v === ':=') { const n = toks[p].v; p += 2; a.push({ name: n, e: expr() }); }
      else a.push({ e: expr() });
      if (isOp(',')) { p++; if (isOp(')')) { a.push({ missing: true }); } continue; }
      break;
    }
    return a;
  }
  function primary() {
    const t = peek(); if (!t) throw new VbaError('Ελλιπής έκφραση', 1000, line);
    if (t.k === 'num') { p++; return { t: 'lit', v: t.v }; }
    if (t.k === 'str') { p++; return { t: 'lit', v: t.v }; }
    if (t.k === 'kw' && ['true', 'false'].includes(t.v)) { p++; return { t: 'lit', v: t.v === 'true' }; }
    if (t.k === 'kw' && t.v === 'nothing') { p++; return { t: 'lit', v: null }; }
    if (t.k === 'kw' && (t.v === 'empty' || t.v === 'null')) { p++; return { t: 'lit', v: undefined }; }
    if (t.k === 'kw' && t.v === 'new') { p++; const n = toks[p++].v; return { t: 'new', n }; }
    if (isOp('(')) { p++; const e = expr(); eat(')'); return { t: 'paren', e }; }
    if (isOp('.')) { p++; const n = toks[p++].v; return { t: 'with', n }; }
    if (t.k === 'id' || (t.k === 'kw' && ['text', 'binary', 'debug', 'property', 'get', 'type', 'base', 'compare', 'error', 'name'].includes(t.v))) { p++; return { t: 'id', n: t.v }; }
    throw new VbaError(`Μη αναμενόμενο «${t.v}»`, 1000, line);
  }
  function postfix() {
    let e = primary();
    for (;;) {
      if (isOp('(')) { p++; const a = args(); eat(')'); e = { t: 'call', f: e, a }; continue; }
      if (isOp('.') || isOp('!')) { const bang = toks[p].v === '!'; p++; const n = toks[p++].v; e = bang ? { t: 'call', f: e, a: [{ e: { t: 'lit', v: n } }] } : { t: 'mem', o: e, n }; continue; }
      break;
    }
    return e;
  }
  function expr() { return binLevel(0); }
  return { expr, args, peek, isOp, eat, pos: () => p, set: (v) => { p = v; }, done: () => p >= toks.length, postfix };
}

function parseModule(code, modName) {
  const lines = logicalLines(code); const procs = {}; const decls = []; let i = 0;
  const kwAt = (toks, k, o = 0) => toks[o] && toks[o].k === 'kw' && toks[o].v === k;
  const stripMods = (toks) => { let o = 0; while (toks[o] && toks[o].k === 'kw' && ['public', 'private', 'static', 'friend', 'global'].includes(toks[o].v)) o++; return o; };
  function block(endPred) {
    const out = [];
    while (i < lines.length) {
      const L = lines[i]; const T = L.toks;
      if (endPred(T)) return out;
      out.push(statement());
    }
    return out;
  }
  function statement() {
    const L = lines[i++]; const T = L.toks; const line = L.line;
    if (T[0].k === 'label') return { s: 'label', n: T[0].v, line };
    const E = (from = 0, to = T.length) => { const ps = exprParser(T.slice(from, to), line); const e = ps.expr(); if (!ps.done()) throw new VbaError('Συντακτικό σφάλμα', 1000, line); return e; };
    const k = T[0].k === 'kw' ? T[0].v : null;
    // δηλώσεις
    if (k === 'dim' || k === 'static' || ((k === 'private' || k === 'public') && T[1] && !kwAt(T, 'sub', 1) && !kwAt(T, 'function', 1))) {
      const vars = []; let o = 1; if (kwAt(T, 'const', o)) return constStmt(T.slice(o + 1), line);
      while (o < T.length) {
        if (kwAt(T, 'withevents', o)) o++;
        const n = T[o++].v; let dims = null;
        if (T[o]?.v === '(') { o++; dims = []; let d = []; let depth = 0; while (o < T.length && !(T[o].v === ')' && depth === 0)) { if (T[o].v === '(') depth++; if (T[o].v === ')') depth--; if (T[o].v === ',' && depth === 0) { dims.push(d); d = []; } else d.push(T[o]); o++; } if (d.length) dims.push(d); o++; dims = dims.map((x) => parseBounds(x, line)); }
        let isNew = false; let type = null;
        if (kwAt(T, 'as', o)) { o++; if (kwAt(T, 'new', o)) { isNew = true; o++; } type = T[o]?.v; o++; while (T[o]?.v === '.') o += 2; if (T[o]?.v === '*') o += 2; }
        vars.push({ n, dims, type, isNew });
        if (T[o]?.v === ',') o++; else break;
      }
      return { s: 'dim', vars, line };
    }
    if (k === 'const') return constStmt(T.slice(1), line);
    if (k === 'redim') { let o = 1; const preserve = kwAt(T, 'preserve', 1); if (preserve) o++; const items = []; while (o < T.length) { const n = T[o++].v; o++; let d = []; const dims = []; let depth = 0; while (o < T.length && !(T[o].v === ')' && depth === 0)) { if (T[o].v === '(') depth++; if (T[o].v === ')') depth--; if (T[o].v === ',' && depth === 0) { dims.push(d); d = []; } else d.push(T[o]); o++; } if (d.length) dims.push(d); o++; if (kwAt(T, 'as', o)) o += 2; items.push({ n, dims: dims.map((x) => parseBounds(x, line)) }); if (T[o]?.v === ',') o++; else break; } return { s: 'redim', preserve, items, line }; }
    if (k === 'erase') return { s: 'erase', names: T.slice(1).filter((t) => t.k === 'id').map((t) => t.v), line };
    if (k === 'option' || (k === 'end' && T.length === 1) || k === 'stop') return k === 'end' || k === 'stop' ? { s: 'end', line } : { s: 'nop', line };
    if (k === 'if') {
      const thenAt = T.findIndex((t) => t.k === 'kw' && t.v === 'then'); if (thenAt < 0) throw new VbaError('Λείπει το Then', 1000, line);
      const cond = E(1, thenAt);
      if (thenAt < T.length - 1) { // μονογραμμικό If
        const rest = T.slice(thenAt + 1); const elseAt = rest.findIndex((t) => t.k === 'kw' && t.v === 'else');
        const sub = (tt) => { if (!tt.length) return []; const save = lines; const saveI = i; const tmp = [{ toks: tt, line }]; return inlineStmts(tmp, save, saveI); };
        return { s: 'if', arms: [{ c: cond, b: sub(elseAt < 0 ? rest : rest.slice(0, elseAt)) }], els: elseAt < 0 ? null : sub(rest.slice(elseAt + 1)), line };
      }
      const arms = [{ c: cond, b: null }]; let els = null;
      arms[0].b = block((t) => kwAt(t, 'elseif') || kwAt(t, 'else') || (kwAt(t, 'end') && kwAt(t, 'if', 1)));
      for (;;) {
        const t = lines[i]?.toks; if (!t) throw new VbaError('Λείπει το End If', 1000, line);
        if (kwAt(t, 'elseif')) { const ta = t.findIndex((x) => x.k === 'kw' && x.v === 'then'); const ps = exprParser(t.slice(1, ta), lines[i].line); const c = ps.expr(); i++; arms.push({ c, b: block((x) => kwAt(x, 'elseif') || kwAt(x, 'else') || (kwAt(x, 'end') && kwAt(x, 'if', 1))) }); continue; }
        if (kwAt(t, 'else')) { i++; els = block((x) => kwAt(x, 'end') && kwAt(x, 'if', 1)); continue; }
        i++; break;
      }
      return { s: 'if', arms, els, line };
    }
    if (k === 'for' && kwAt(T, 'each', 1)) {
      const v = T[2].v; const inAt = T.findIndex((t) => t.k === 'kw' && t.v === 'in'); const coll = E(inAt + 1);
      const body = block((t) => kwAt(t, 'next')); i++; return { s: 'foreach', v, coll, body, line };
    }
    if (k === 'for') {
      const v = T[1].v; const toAt = T.findIndex((t) => t.k === 'kw' && t.v === 'to'); const stepAt = T.findIndex((t) => t.k === 'kw' && t.v === 'step');
      const from = E(3, toAt); const to = E(toAt + 1, stepAt < 0 ? T.length : stepAt); const step = stepAt < 0 ? null : E(stepAt + 1);
      const body = block((t) => kwAt(t, 'next')); i++; return { s: 'for', v, from, to, step, body, line };
    }
    if (k === 'do') {
      const pre = kwAt(T, 'while', 1) ? { w: true, c: E(2) } : kwAt(T, 'until', 1) ? { w: false, c: E(2) } : null;
      const body = block((t) => kwAt(t, 'loop')); const LT = lines[i].toks; i++;
      const post = kwAt(LT, 'while', 1) ? { w: true, c: exprParser(LT.slice(2), line).expr() } : kwAt(LT, 'until', 1) ? { w: false, c: exprParser(LT.slice(2), line).expr() } : null;
      return { s: 'do', pre, post, body, line };
    }
    if (k === 'while') { const c = E(1); const body = block((t) => kwAt(t, 'wend')); i++; return { s: 'do', pre: { w: true, c }, post: null, body, line }; }
    if (k === 'select') {
      const subj = E(2); const cases = []; let els = null;
      while (i < lines.length && !kwAt(lines[i].toks, 'case')) i++;
      for (;;) {
        const t = lines[i].toks; const ln = lines[i].line;
        if (kwAt(t, 'end') && kwAt(t, 'select', 1)) { i++; break; }
        if (kwAt(t, 'case') && kwAt(t, 'else', 1)) { i++; els = block((x) => kwAt(x, 'case') || (kwAt(x, 'end') && kwAt(x, 'select', 1))); continue; }
        i++; const conds = []; const parts = []; let cur = []; let depth = 0;
        for (const tk of t.slice(1)) { if (tk.v === '(') depth++; if (tk.v === ')') depth--; if (tk.v === ',' && depth === 0) { parts.push(cur); cur = []; } else cur.push(tk); } parts.push(cur);
        for (const pt of parts) {
          if (pt[0]?.k === 'kw' && pt[0].v === 'is') { const ps = exprParser(pt.slice(2), ln); conds.push({ op: pt[1].v, e: ps.expr() }); continue; }
          const toAt = pt.findIndex((x) => x.k === 'kw' && x.v === 'to');
          if (toAt > 0) conds.push({ lo: exprParser(pt.slice(0, toAt), ln).expr(), hi: exprParser(pt.slice(toAt + 1), ln).expr() });
          else conds.push({ op: '=', e: exprParser(pt, ln).expr() });
        }
        cases.push({ conds, body: block((x) => kwAt(x, 'case') || (kwAt(x, 'end') && kwAt(x, 'select', 1))) });
      }
      return { s: 'select', subj, cases, els, line };
    }
    if (k === 'with') { const obj = E(1); const body = block((t) => kwAt(t, 'end') && kwAt(t, 'with', 1)); i++; return { s: 'with', obj, body, line }; }
    if (k === 'exit') return { s: 'exit', what: T[1].v, line };
    if (k === 'on' && kwAt(T, 'error', 1)) { if (kwAt(T, 'resume', 2)) return { s: 'onerror', mode: 'next', line }; if (kwAt(T, 'goto', 2)) { const tgt = T[3]; return { s: 'onerror', mode: tgt.k === 'num' && tgt.v === 0 ? 'off' : 'goto', label: tgt.v, line }; } }
    if (k === 'resume') return { s: 'resume', next: kwAt(T, 'next', 1), label: T[1] && T[1].k === 'id' ? T[1].v : null, line };
    if (k === 'goto') return { s: 'goto', label: T[1].v, line };
    if (k === 'debug' || (T[0].k === 'id' && T[0].v.toLowerCase() === 'debug')) { const pr = T.slice(3); return { s: 'debug', args: pr.length ? splitArgs(pr, line) : [], line }; }
    if (k === 'call') { const ps = exprParser(T.slice(1), line); const e = ps.postfix(); return { s: 'call', e, line }; }
    if (k === 'set' || k === 'let') { const eq = T.findIndex((t) => t.v === '='); const ps = exprParser(T.slice(1, eq), line); return { s: 'assign', target: ps.postfix(), e: E(eq + 1), set: k === 'set', line }; }
    if (k && !['with'].includes(k) && T[0].k === 'kw' && !(T[0].v === 'text' || T[0].v === 'name' || T[0].v === 'error')) throw new VbaError(`Μη υποστηριζόμενη εντολή «${T[0].v}»`, 1000, line);
    // ανάθεση ή κλήση
    const ps = exprParser(T, line); const lhs = ps.postfix();
    if (ps.isOp('=')) { ps.set(ps.pos() + 1); const e = ps.expr(); return { s: 'assign', target: lhs, e, line }; }
    let a = []; if (!ps.done()) { const rest = T.slice(ps.pos()); a = splitArgs(rest, line); }
    return { s: 'callstmt', e: lhs, a, line };
  }
  function inlineStmts(tmpLines, saveLines, saveI) {
    // εκτέλεση του parser σε προσωρινές γραμμές για μονογραμμικό If
    const L0 = lines; const I0 = i; const out = [];
    try { lines.splice(0, 0); } catch { /* */ }
    const backupLines = lines.slice(); lines.length = 0; lines.push(...tmpLines); i = 0;
    while (i < lines.length) out.push(statement());
    lines.length = 0; lines.push(...backupLines); i = I0; void L0; void saveLines; void saveI;
    return out;
  }
  function constStmt(T, line) { const items = []; let o = 0; while (o < T.length) { const n = T[o++].v; if (T[o]?.k === 'kw' && T[o].v === 'as') o += 2; o++; let d = 0; const st = o; while (o < T.length && !(T[o].v === ',' && d === 0)) { if (T[o].v === '(') d++; if (T[o].v === ')') d--; o++; } items.push({ n, e: exprParser(T.slice(st, o), line).expr() }); o++; } return { s: 'const', items, line }; }
  function parseBounds(toks, line) { const toAt = toks.findIndex((t) => t.k === 'kw' && t.v === 'to'); return toAt < 0 ? { lo: null, hi: exprParser(toks, line).expr() } : { lo: exprParser(toks.slice(0, toAt), line).expr(), hi: exprParser(toks.slice(toAt + 1), line).expr() }; }
  function splitArgs(T, line) { const ps = exprParser([...T, { k: 'op', v: ')' }], line); const a = ps.args(); if (ps.pos() < T.length) throw new VbaError('Συντακτικό σφάλμα: αναμενόταν τέλος εντολής', 1000, line); return a; }

  // επίπεδο μονάδας
  while (i < lines.length) {
    const T = lines[i].toks; const line = lines[i].line; const o = stripMods(T);
    if (kwAt(T, 'sub', o) || kwAt(T, 'function', o) || (kwAt(T, 'property', o))) {
      const kind = T[o].v; let p = o + 1; if (kind === 'property') p++; const name = T[p++].v; const params = [];
      if (T[p]?.v === '(') { p++; while (p < T.length && T[p].v !== ')') { let byval = false; let optional = false; let pa = false; while (T[p].k === 'kw' && ['byval', 'byref', 'optional', 'paramarray'].includes(T[p].v)) { if (T[p].v === 'byval') byval = true; if (T[p].v === 'optional') optional = true; if (T[p].v === 'paramarray') pa = true; p++; } const n = T[p++].v; if (T[p]?.v === '(') p += 2; if (kwAt(T, 'as', p)) { p += 2; while (T[p]?.v === '.') p += 2; } let def = null; if (T[p]?.v === '=') { p++; const st = p; while (p < T.length && T[p].v !== ',' && T[p].v !== ')') p++; def = exprParser(T.slice(st, p), line).expr(); } params.push({ n, byval, optional, pa, def }); if (T[p]?.v === ',') p++; } }
      i++;
      const body = block((t) => kwAt(t, 'end') && (kwAt(t, 'sub', 1) || kwAt(t, 'function', 1) || kwAt(t, 'property', 1))); i++;
      procs[name.toLowerCase()] = { name, kind, params, body, mod: modName, line, isPrivate: kwAt(T, 'private', 0) };
      continue;
    }
    if (kwAt(T, 'declare', o)) throw new VbaError(`Οι δηλώσεις Declare (κλήσεις στο σύστημα) δεν επιτρέπονται στο ${CFG.app} για λόγους ασφαλείας.`, 70, line);
    if (kwAt(T, 'type', o) || kwAt(T, 'enum', o)) { // παράκαμψη ορισμών Type/Enum (τα Enum γίνονται σταθερές)
      const isEnum = kwAt(T, 'enum', o); i++; let val = 0;
      while (i < lines.length && !(kwAt(lines[i].toks, 'end'))) { const tt = lines[i].toks; if (isEnum && tt[0]?.k === 'id') { if (tt[1]?.v === '=') val = exprParser(tt.slice(2), lines[i].line).expr(); decls.push({ s: 'const', items: [{ n: tt[0].v, e: typeof val === 'number' ? { t: 'lit', v: val } : val }], line: lines[i].line }); val = typeof val === 'number' ? val + 1 : { t: 'bin', o: '+', l: val, r: { t: 'lit', v: 1 } }; } i++; }
      i++; continue;
    }
    decls.push(statement());
  }
  return { procs, decls };
}

/* ===================== εκτέλεση ===================== */
class Exit { constructor(what) { this.what = what; } }
class EndRun { }
class GotoSig { constructor(label) { this.label = label; } }
export class VbArray { constructor(dims) { this.dims = dims; this.data = new Map(); } key(ix) { return ix.join(','); } get(ix) { this.chk(ix); return this.data.get(this.key(ix)); } set(ix, v) { this.chk(ix); this.data.set(this.key(ix), v); } chk(ix) { ix.forEach((x, k) => { const d = this.dims[k]; if (!d || x < d.lo || x > d.hi) throw new VbaError('Ο δείκτης είναι εκτός περιοχής', 9); }); } }
/** Ρυθμίσεις της εφαρμογής που φιλοξενεί τον διερμηνέα. */
const CFG = { app: 'DOC', office: 'Microsoft Word', docModule: 'ThisDocument', forbiddenIn: '', setDefault: false };
export function configureVba(c) { Object.assign(CFG, c); }
const lc = (s) => String(s).toLowerCase();
const isObj = (v) => v && typeof v === 'object' && !(v instanceof VbArray) && typeof v.vbGet === 'function';

export class Interp {
  constructor(host) { this.host = host; this.mods = []; this.procs = {}; this.globals = new Map(); this.steps = 0; this.out = []; }
  load(modules) {
    for (const m of modules) {
      const r = parseModule(m.code || '', m.name);
      for (const [k, p] of Object.entries(r.procs)) this.procs[k] = this.procs[k] && !this.procs[k].mod?.startsWith(CFG.docModule) ? this.procs[k] : p;
      this.mods.push({ name: m.name, decls: r.decls });
    }
  }
  async init() { const f = this.frame(null); for (const m of this.mods) for (const d of m.decls) { if (d.s === 'dim' || d.s === 'const') await this.exec([d], f, true); } }
  frame(proc, parent = null) { return { vars: new Map(), proc, withs: [], onErr: null, parent }; }
  macros() { return Object.values(this.procs).filter((p) => p.kind === 'sub' && !p.params.length && !p.isPrivate).map((p) => ({ name: p.name, mod: p.mod })); }
  lookupVar(f, n) { const k = lc(n); if (f && f.vars.has(k)) return f.vars; if (this.globals.has(k)) return this.globals; return null; }
  async run(name, args = []) {
    const p = this.procs[lc(name)] || this.procs[lc(String(name).split('.').pop())];
    if (!p) throw new VbaError(`Δεν βρέθηκε η μακροεντολή «${name}»`, 35);
    try { return await this.callProc(p, args.map((v) => ({ v }))); } catch (e) { if (e instanceof EndRun) return undefined; throw e; }
  }
  async callProc(p, argVals) {
    const f = this.frame(p);
    p.params.forEach((pa, k) => {
      if (pa.pa) { const arr = new VbArray([{ lo: 0, hi: argVals.length - k - 1 }]); argVals.slice(k).forEach((a, j) => arr.set([j], a.v)); f.vars.set(lc(pa.n), arr); return; }
      const a = argVals[k];
      if (a && !a.missing) { f.vars.set(lc(pa.n), a.v); if (a.ref && !pa.byval) f.refs = { ...(f.refs || {}), [lc(pa.n)]: a.ref }; }
      else f.vars.set(lc(pa.n), pa.def ? undefined : undefined), f.pendingDefaults = [...(f.pendingDefaults || []), pa];
    });
    for (const pa of f.pendingDefaults || []) if (pa.def) f.vars.set(lc(pa.n), await this.ev(pa.def, f));
    if (p.kind === 'function' || p.kind === 'property') f.vars.set(lc(p.name), undefined);
    try { await this.exec(p.body, f); } catch (e) { if (!(e instanceof Exit)) throw e; }
    // ByRef: επιστροφή τιμών
    for (const [n, ref] of Object.entries(f.refs || {})) await ref(f.vars.get(n));
    return f.vars.get(lc(p.name));
  }
  tick(line) { if (++this.steps > 5e6) throw new VbaError('Η μακροεντολή σταμάτησε: πάρα πολλά βήματα (ατέρμονος βρόχος;)', 18, line); }
  async exec(stmts, f, top = false) {
    for (let k = 0; k < stmts.length; k++) {
      const st = stmts[k]; this.tick(st.line); this.curLine = st.line;
      try { await this.stmt(st, f); }
      catch (e) {
        if (e instanceof Exit || e instanceof EndRun) throw e;
        if (e instanceof GotoSig) { const idx = stmts.findIndex((x) => x.s === 'label' && lc(x.n) === lc(e.label)); if (idx >= 0) { k = idx; continue; } throw e; }
        const err = e instanceof VbaError ? e : new VbaError(e.message || String(e), 5, st.line);
        if (err.vbLine == null) err.vbLine = st.line;
        this.err = { number: err.num, description: err.message };
        if (f.onErr === 'next') continue;
        if (f.onErr && f.onErr.label) { const idx = stmts.findIndex((x) => x.s === 'label' && lc(x.n) === lc(f.onErr.label)); const lbl = f.onErr.label; f.onErr = null; if (idx >= 0) { k = idx; continue; } throw new GotoSig(lbl); }
        throw err;
      }
      void top;
    }
  }
  async stmt(st, f) {
    switch (st.s) {
      case 'nop': case 'label': return;
      case 'end': throw new EndRun();
      case 'dim': for (const v of st.vars) { const val = v.dims ? new VbArray(await Promise.all(v.dims.map(async (d) => ({ lo: d.lo ? +(await this.ev(d.lo, f)) : 0, hi: +(await this.ev(d.hi, f)) })))) : v.isNew ? this.host.create(v.type) : this.defaultFor(v.type); (f.proc ? f.vars : this.globals).set(lc(v.n), val); } return;
      case 'const': for (const it of st.items) (f.proc ? f.vars : this.globals).set(lc(it.n), await this.ev(it.e, f)); return;
      case 'redim': for (const it of st.items) { const dims = await Promise.all(it.dims.map(async (d) => ({ lo: d.lo ? +(await this.ev(d.lo, f)) : 0, hi: +(await this.ev(d.hi, f)) }))); const arr = new VbArray(dims); const scope = this.lookupVar(f, it.n) || f.vars; const old = scope.get(lc(it.n)); if (st.preserve && old instanceof VbArray) for (const [kk, vv] of old.data) { const ix = kk.split(',').map(Number); try { arr.set(ix, vv); } catch { /* */ } } scope.set(lc(it.n), arr); } return;
      case 'erase': for (const n of st.names) { const sc = this.lookupVar(f, n); const a = sc?.get(lc(n)); if (a instanceof VbArray) a.data.clear(); } return;
      case 'assign': { const v = await this.ev(st.e, f); await this.assign(st.target, v, f); return; }
      case 'call': { await this.ev(st.e, f, true); return; }
      case 'callstmt': {
        const e = st.e;
        if (e.t === 'id' || e.t === 'mem' || e.t === 'with') { await this.invoke(e, st.a, f, true); return; }
        if (e.t === 'call') { await this.ev(e, f, true); return; }
        await this.ev(e, f, true); return;
      }
      case 'if': for (const arm of st.arms) { if (this.truthy(await this.ev(arm.c, f))) { await this.exec(arm.b, f); return; } } if (st.els) await this.exec(st.els, f); return;
      case 'for': {
        const from = this.num(await this.ev(st.from, f)); const to = this.num(await this.ev(st.to, f)); const step = st.step ? this.num(await this.ev(st.step, f)) : 1;
        await this.assign({ t: 'id', n: st.v }, from, f);
        for (;;) {
          const cur = this.num(await this.ev({ t: 'id', n: st.v }, f));
          if ((step >= 0 && cur > to) || (step < 0 && cur < to)) break;
          try { await this.exec(st.body, f); } catch (e) { if (e instanceof Exit && e.what === 'for') break; throw e; }
          await this.assign({ t: 'id', n: st.v }, this.num(await this.ev({ t: 'id', n: st.v }, f)) + step, f);
        }
        return;
      }
      case 'foreach': {
        const coll = await this.ev(st.coll, f); let items;
        if (coll instanceof VbArray) items = [...coll.data.keys()].sort((a, b) => a.split(',').map(Number)[0] - b.split(',').map(Number)[0]).map((k) => coll.data.get(k));
        else if (isObj(coll) && coll.vbEach) items = await coll.vbEach(); else throw new VbaError('Το αντικείμενο δεν υποστηρίζει For Each', 451, st.line);
        for (const it of items) { await this.assign({ t: 'id', n: st.v }, it, f); try { await this.exec(st.body, f); } catch (e) { if (e instanceof Exit && e.what === 'for') break; throw e; } }
        return;
      }
      case 'do': {
        for (;;) {
          if (st.pre) { const c = this.truthy(await this.ev(st.pre.c, f)); if (st.pre.w ? !c : c) break; }
          try { await this.exec(st.body, f); } catch (e) { if (e instanceof Exit && e.what === 'do') break; throw e; }
          if (st.post) { const c = this.truthy(await this.ev(st.post.c, f)); if (st.post.w ? !c : c) break; }
          this.tick(st.line);
        }
        return;
      }
      case 'select': {
        const v = await this.ev(st.subj, f);
        for (const cs of st.cases) {
          for (const c of cs.conds) {
            let hit;
            if (c.lo) hit = this.cmp(v, await this.ev(c.lo, f)) >= 0 && this.cmp(v, await this.ev(c.hi, f)) <= 0;
            else { const w = await this.ev(c.e, f); const r = this.cmp(v, w); hit = { '=': r === 0, '<>': r !== 0, '<': r < 0, '>': r > 0, '<=': r <= 0, '>=': r >= 0 }[c.op]; }
            if (hit) { await this.exec(cs.body, f); return; }
          }
        }
        if (st.els) await this.exec(st.els, f); return;
      }
      case 'with': { const o = await this.ev(st.obj, f); f.withs.push(o); try { await this.exec(st.body, f); } finally { f.withs.pop(); } return; }
      case 'exit': throw new Exit(st.what === 'sub' || st.what === 'function' || st.what === 'property' ? 'proc' : st.what);
      case 'onerror': f.onErr = st.mode === 'next' ? 'next' : st.mode === 'off' ? null : { label: st.label }; if (st.mode === 'off') this.err = null; return;
      case 'resume': return;
      case 'goto': throw new GotoSig(st.label);
      case 'debug': { const vals = []; for (const a of st.args) vals.push(a.e ? this.str(await this.ev(a.e, f)) : ''); this.out.push(vals.join(' ')); this.host.debugPrint?.(vals.join(' ')); return; }
      default: throw new VbaError('Μη υποστηριζόμενη εντολή', 1000, st.line);
    }
  }
  defaultFor(type) { const t = lc(type || ''); if (['integer', 'long', 'double', 'single', 'currency', 'byte', 'longlong', 'date'].includes(t)) return 0; if (t === 'string') return ''; if (t === 'boolean') return false; if (t && t !== 'variant') return null; return undefined; }
  truthy(v) { if (typeof v === 'string') { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; const n = Number(v); if (isNaN(n)) throw new VbaError('Ασυμβατότητα τύπων', 13); return n !== 0; } return !!v; }
  num(v) { if (typeof v === 'number') return v; if (typeof v === 'boolean') return v ? -1 : 0; if (v == null || v === '') return 0; if (isObj(v)) return this.num(v.vbDefault()); const n = Number(String(v).replace(',', '.')); if (isNaN(n)) throw new VbaError('Ασυμβατότητα τύπων', 13); return n; }
  str(v) { if (v === undefined || v === null) return ''; if (typeof v === 'boolean') return v ? 'True' : 'False'; if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(+v.toPrecision(15)); if (isObj(v)) return this.str(v.vbDefault()); return String(v); }
  cmp(a, b) { if (isObj(a)) a = a.vbDefault(); if (isObj(b)) b = b.vbDefault(); if (typeof a === 'number' || typeof b === 'number') { if (typeof a === 'string' && isNaN(Number(a))) return a < this.str(b) ? -1 : a > this.str(b) ? 1 : 0; if (typeof b === 'string' && isNaN(Number(b))) return this.str(a) < b ? -1 : this.str(a) > b ? 1 : 0; const x = this.num(a); const y = this.num(b); return x < y ? -1 : x > y ? 1 : 0; } const x = this.str(a); const y = this.str(b); const c = this.textCompare ? x.toLocaleLowerCase().localeCompare(y.toLocaleLowerCase()) : x < y ? -1 : x > y ? 1 : 0; return c; }
  async ev(e, f, asStmt = false) {
    switch (e.t) {
      case 'lit': return e.v;
      case 'paren': return this.ev(e.e, f);
      case 'new': return this.host.create(e.n);
      case 'un': { const v = await this.ev(e.e, f); if (e.o === '-') return -this.num(v); if (typeof v === 'boolean') return !v; return ~this.num(v); }
      case 'bin': return this.bin(e, f);
      case 'id': case 'mem': case 'with': return this.invoke(e, null, f, asStmt);
      case 'call': return this.invoke(e.f, e.a, f, asStmt);
      default: throw new VbaError('Μη έγκυρη έκφραση', 1000);
    }
  }
  async bin(e, f) {
    const o = e.o;
    if (o === 'and' || o === 'or') { const a = await this.ev(e.l, f); const b = await this.ev(e.r, f); if (typeof a === 'boolean' && typeof b === 'boolean') return o === 'and' ? a && b : a || b; const x = this.num(a); const y = this.num(b); const r = o === 'and' ? x & y : x | y; return (typeof a === 'boolean' || typeof b === 'boolean') ? r !== 0 : r; }
    const a = await this.ev(e.l, f); const b = await this.ev(e.r, f);
    switch (o) {
      case 'xor': return typeof a === 'boolean' ? a !== this.truthy(b) : this.num(a) ^ this.num(b);
      case 'eqv': return this.truthy(a) === this.truthy(b);
      case 'imp': return !this.truthy(a) || this.truthy(b);
      case '&': return this.str(a) + this.str(b);
      case '+': if (typeof a === 'string' && typeof b === 'string') return a + b; return this.num(a) + this.num(b);
      case '-': return this.num(a) - this.num(b);
      case '*': return this.num(a) * this.num(b);
      case '/': { const y = this.num(b); if (y === 0) throw new VbaError('Διαίρεση με το μηδέν', 11); return this.num(a) / y; }
      case '\\': { const y = Math.round(this.num(b)); if (y === 0) throw new VbaError('Διαίρεση με το μηδέν', 11); return Math.trunc(Math.round(this.num(a)) / y); }
      case 'mod': { const y = Math.round(this.num(b)); if (y === 0) throw new VbaError('Διαίρεση με το μηδέν', 11); return Math.round(this.num(a)) % y; }
      case '^': return Math.pow(this.num(a), this.num(b));
      case '=': return this.cmp(a, b) === 0; case '<>': return this.cmp(a, b) !== 0; case '<': return this.cmp(a, b) < 0; case '>': return this.cmp(a, b) > 0; case '<=': return this.cmp(a, b) <= 0; case '>=': return this.cmp(a, b) >= 0;
      case 'is': return a === b || (a == null && b == null) || (isObj(a) && isObj(b) && a.vbSame?.(b));
      case 'like': { const re = new RegExp('^' + this.str(b).replace(/[.+^${}()|\\]/g, '\\$&').replace(/\[!/g, '[^').replace(/\*/g, '.*').replace(/\?/g, '.').replace(/#/g, '\\d') + '$', this.textCompare ? 'i' : ''); return re.test(this.str(a)); }
      default: throw new VbaError('Άγνωστος τελεστής ' + o, 1000);
    }
  }
  async evalArgs(a, f) { const out = []; for (const x of a || []) { if (x.missing) out.push({ missing: true }); else out.push({ name: x.name, v: await this.ev(x.e, f), ref: this.refOf(x.e, f) }); } return out; }
  refOf(e, f) { if (e.t === 'id') { const sc = this.lookupVar(f, e.n); if (sc) return async (v) => sc.set(lc(e.n), v); } return null; }
  async invoke(e, argsAst, f, asStmt = false) {
    if (e.t === 'id') {
      const n = e.n; const k = lc(n);
      if (FORBIDDEN.has(k)) throw new VbaError(`Η εντολή «${n}» δεν επιτρέπεται${CFG.forbiddenIn || ''} για λόγους ασφαλείας (πρόσβαση στο σύστημα).`, 70);
      const sc = this.lookupVar(f, n);
      if (sc) {
        const v = sc.get(k);
        if (!argsAst) return v;
        const args = await this.evalArgs(argsAst, f);
        if (v instanceof VbArray) return v.get(args.map((a) => Math.round(this.num(a.v))));
        if (isObj(v)) return v.vbIndex(args.map((a) => a.v));
        if (f.proc && lc(f.proc.name) === k && !sc) return v;
        if (this.procs[k]) return this.callProc(this.procs[k], args);
        throw new VbaError(`Ο «${n}» δεν είναι πίνακας ή συνάρτηση`, 13);
      }
      if (this.procs[k] && !(f.proc && lc(f.proc.name) === k && !argsAst && !asStmt)) return this.callProc(this.procs[k], await this.evalArgs(argsAst || [], f));
      const args = await this.evalArgs(argsAst || [], f);
      const b = await this.builtin(k, args, f, n);
      if (b !== NOPE) return b;
      const g = this.host.global(n, args, this);
      if (g !== NOPE) return g;
      if (!argsAst && !asStmt) { // υπονοούμενη δήλωση μεταβλητής (χωρίς Option Explicit)
        (f.proc ? f.vars : this.globals).set(k, undefined); return undefined;
      }
      throw new VbaError(`Δεν ορίστηκε η υπορουτίνα ή η συνάρτηση «${n}»`, 35);
    }
    if (e.t === 'with' || e.t === 'mem') {
      const obj = e.t === 'with' ? f.withs[f.withs.length - 1] ?? this.parentWith(f) : await this.ev(e.o, f);
      const n = e.n;
      if (!isObj(obj)) { if (e.t === 'mem' && e.o.t === 'id' && lc(e.o.n) === 'debug' && lc(n) === 'print') { const args = await this.evalArgs(argsAst || [], f); this.out.push(args.map((a) => this.str(a.v)).join(' ')); return undefined; } throw new VbaError(`Απαιτείται αντικείμενο (${n})`, 424); }
      const args = await this.evalArgs(argsAst || [], f);
      return obj.vbGet(n, args, asStmt);
    }
    if (e.t === 'call') { const base = await this.invoke(e.f, e.a, f); if (!argsAst) return base; const args = await this.evalArgs(argsAst, f); if (base instanceof VbArray) return base.get(args.map((a) => Math.round(this.num(a.v)))); if (isObj(base)) return base.vbIndex(args.map((a) => a.v)); throw new VbaError('Ασυμβατότητα τύπων', 13); }
    return this.ev(e, f);
  }
  parentWith() { return undefined; }
  async assign(target, v, f) {
    if (target.t === 'id') {
      const k = lc(target.n); let sc = this.lookupVar(f, target.n);
      if (!sc) { if (f.proc && lc(f.proc.name) === k) sc = f.vars; else { if (CFG.setDefault) { const g = this.host.global(target.n, [], this); if (isObj(g) && g.vbSetDefault) return g.vbSetDefault(v); } sc = f.proc ? f.vars : this.globals; } }
      sc.set(k, v); return;
    }
    if (target.t === 'call') {
      const base = target.f;
      if (base.t === 'id') { const sc = this.lookupVar(f, base.n); const arr = sc?.get(lc(base.n)); const args = await this.evalArgs(target.a, f); if (arr instanceof VbArray) { arr.set(args.map((a) => Math.round(this.num(a.v))), v); return; } if (isObj(arr)) { arr.vbSetIndex?.(args.map((a) => a.v), v); return; } }
      if (base.t === 'mem' || base.t === 'with') { const obj = base.t === 'with' ? f.withs[f.withs.length - 1] : await this.ev(base.o, f); const args = await this.evalArgs(target.a, f); return obj.vbSet(base.n, v, args); }
      if (CFG.setDefault) { const o = await this.ev(target, f); if (isObj(o) && o.vbSetDefault) return o.vbSetDefault(v); } // Range("A1") = 5, Cells(1, 1) = 5 (μόνο όπου το ορίζει η εφαρμογή)
      throw new VbaError('Μη έγκυρη ανάθεση', 1000);
    }
    if (target.t === 'mem' || target.t === 'with') {
      const obj = target.t === 'with' ? f.withs[f.withs.length - 1] : await this.ev(target.o, f);
      if (!isObj(obj)) throw new VbaError(`Απαιτείται αντικείμενο (${target.n})`, 424);
      return obj.vbSet(target.n, v, []);
    }
    throw new VbaError('Μη έγκυρη ανάθεση', 1000);
  }
  async builtin(k, args, f, name) {
    const A = (i) => args[i] && !args[i].missing ? args[i].v : undefined; const S = (i) => this.str(A(i)); const N = (i) => this.num(A(i)); const has = (i) => args[i] && !args[i].missing;
    const named = (n, i) => { const x = args.find((a) => a.name && lc(a.name) === lc(n)); return x ? x.v : A(i); };
    switch (k) {
      case 'msgbox': return this.host.msgBox(this.str(named('prompt', 0)), this.num(named('buttons', 1) ?? 0), named('title', 2) != null ? this.str(named('title', 2)) : CFG.office);
      case 'inputbox': return this.host.inputBox(this.str(named('prompt', 0)), named('title', 1) != null ? this.str(named('title', 1)) : CFG.office, named('default', 2) != null ? this.str(named('default', 2)) : '');
      case 'rgb': return (Math.round(N(0)) & 255) | ((Math.round(N(1)) & 255) << 8) | ((Math.round(N(2)) & 255) << 16);
      case 'len': return S(0).length;
      case 'left': return S(0).slice(0, Math.max(0, N(1)));
      case 'right': { const s = S(0); return N(1) <= 0 ? '' : s.slice(-N(1)); }
      case 'mid': { const s = S(0); const st = Math.max(1, N(1)) - 1; return has(2) ? s.substr(st, N(2)) : s.slice(st); }
      case 'ucase': return S(0).toUpperCase(); case 'lcase': return S(0).toLowerCase();
      case 'trim': return S(0).replace(/^ +| +$/g, ''); case 'ltrim': return S(0).replace(/^ +/, ''); case 'rtrim': return S(0).replace(/ +$/, '');
      case 'space': return ' '.repeat(Math.max(0, N(0))); case 'string': return (typeof A(1) === 'number' ? String.fromCharCode(A(1)) : S(1)[0] || '').repeat(Math.max(0, N(0)));
      case 'replace': { const s = S(0); const fnd = S(1); const rep = S(2); if (!fnd) return s; const cmpText = has(5) && N(5) === 1; const re = new RegExp(fnd.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g' + (cmpText ? 'i' : '')); return s.replace(re, () => rep); }
      case 'instr': { let st = 1; let s; let fnd; let tc = false; if (args.length >= 3 && typeof A(0) === 'number') { st = N(0); s = S(1); fnd = S(2); tc = has(3) && N(3) === 1; } else { s = S(0); fnd = S(1); } if (tc) { s = s.toLowerCase(); fnd = fnd.toLowerCase(); } return s.indexOf(fnd, st - 1) + 1; }
      case 'instrrev': { const s = S(0); const fnd = S(1); const st = has(2) && N(2) > 0 ? N(2) : s.length; return s.lastIndexOf(fnd, st - fnd.length) + 1; }
      case 'strreverse': return [...S(0)].reverse().join('');
      case 'strcomp': { const a = S(0); const b = S(1); const tc = has(2) && N(2) === 1; const x = tc ? a.toLowerCase() : a; const y = tc ? b.toLowerCase() : b; return x < y ? -1 : x > y ? 1 : 0; }
      case 'strconv': { const m = N(1); const s = S(0); return m === 1 ? s.toUpperCase() : m === 2 ? s.toLowerCase() : m === 3 ? s.toLowerCase().replace(/(^|\s)(\S)/g, (_, a, c) => a + c.toUpperCase()) : s; }
      case 'chr': case 'chrw': return String.fromCharCode(N(0)); case 'asc': case 'ascw': return S(0).charCodeAt(0) || 0;
      case 'cstr': return S(0); case 'cint': case 'clng': case 'clnglng': case 'cbyte': { const n = N(0); return Math.round(n); } case 'cdbl': case 'csng': case 'ccur': case 'cdec': return N(0);
      case 'cbool': return this.truthy(A(0)); case 'cvar': return A(0); case 'cdate': case 'datevalue': return new Date(S(0)).getTime() || 0;
      case 'val': { const m = S(0).replace(/\s/g, '').match(/^[+-]?\d*\.?\d+(e[+-]?\d+)?/i); return m ? parseFloat(m[0]) : 0; }
      case 'int': return Math.floor(N(0)); case 'fix': return Math.trunc(N(0)); case 'abs': return Math.abs(N(0)); case 'sgn': return Math.sign(N(0)); case 'sqr': return Math.sqrt(N(0));
      case 'round': { const d = has(1) ? N(1) : 0; const m = 10 ** d; const x = N(0) * m; const r = Math.round(x); return (Math.abs(x % 1) === 0.5 ? (r % 2 === 0 ? r : r - 1) : r) / m; }
      case 'rnd': return Math.random(); case 'randomize': return undefined;
      case 'sin': return Math.sin(N(0)); case 'cos': return Math.cos(N(0)); case 'tan': return Math.tan(N(0)); case 'atn': return Math.atan(N(0)); case 'exp': return Math.exp(N(0)); case 'log': return Math.log(N(0));
      case 'isnumeric': { const v = A(0); return typeof v === 'number' || (typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v.replace(',', '.')))); }
      case 'isempty': return A(0) === undefined; case 'isnull': return false; case 'isobject': return isObj(A(0)) || A(0) === null; case 'isarray': return A(0) instanceof VbArray; case 'ismissing': return !has(0);
      case 'isdate': return !isNaN(new Date(S(0)).getTime());
      case 'typename': { const v = A(0); return v === undefined ? 'Empty' : v === null ? 'Nothing' : typeof v === 'string' ? 'String' : typeof v === 'boolean' ? 'Boolean' : typeof v === 'number' ? (Number.isInteger(v) ? 'Long' : 'Double') : v instanceof VbArray ? 'Variant()' : v.vbType || 'Object'; }
      case 'vartype': { const v = A(0); return v === undefined ? 0 : v === null ? 9 : typeof v === 'string' ? 8 : typeof v === 'boolean' ? 11 : typeof v === 'number' ? (Number.isInteger(v) ? 3 : 5) : 9; }
      case 'array': { const arr = new VbArray([{ lo: 0, hi: args.length - 1 }]); args.forEach((a, i) => arr.set([i], a.v)); return arr; }
      case 'split': { const s = S(0); const d = has(1) ? S(1) : ' '; const parts = s === '' ? [] : s.split(d); const arr = new VbArray([{ lo: 0, hi: parts.length - 1 }]); parts.forEach((x, i) => arr.set([i], x)); return arr; }
      case 'join': { const a = A(0); if (!(a instanceof VbArray)) throw new VbaError('Ασυμβατότητα τύπων', 13); const d = has(1) ? S(1) : ' '; const out = []; for (let i = a.dims[0].lo; i <= a.dims[0].hi; i++) out.push(this.str(a.data.get(String(i)))); return out.join(d); }
      case 'ubound': case 'lbound': { const a = A(0); if (!(a instanceof VbArray)) throw new VbaError('Ασυμβατότητα τύπων', 13); const d = a.dims[(has(1) ? N(1) : 1) - 1]; return k === 'ubound' ? d.hi : d.lo; }
      case 'now': return Date.now(); case 'date': return new Date(new Date().toDateString()).getTime(); case 'time': return Date.now(); case 'timer': { const d = new Date(); return d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds() + d.getMilliseconds() / 1000; }
      case 'year': return new Date(N(0)).getFullYear(); case 'month': return new Date(N(0)).getMonth() + 1; case 'day': return new Date(N(0)).getDate(); case 'weekday': return new Date(N(0)).getDay() + 1;
      case 'hour': return new Date(N(0)).getHours(); case 'minute': return new Date(N(0)).getMinutes(); case 'second': return new Date(N(0)).getSeconds();
      case 'dateserial': return new Date(N(0), N(1) - 1, N(2)).getTime(); case 'dateadd': { const d = new Date(N(2)); const n = N(1); const u = S(0).toLowerCase(); if (u === 'd' || u === 'y' || u === 'w') d.setDate(d.getDate() + n); else if (u === 'm') d.setMonth(d.getMonth() + n); else if (u === 'yyyy') d.setFullYear(d.getFullYear() + n); else if (u === 'h') d.setHours(d.getHours() + n); else if (u === 'n') d.setMinutes(d.getMinutes() + n); else if (u === 's') d.setSeconds(d.getSeconds() + n); else if (u === 'ww') d.setDate(d.getDate() + 7 * n); return d.getTime(); }
      case 'datediff': { const u = S(0).toLowerCase(); const a = new Date(N(1)); const b = new Date(N(2)); const ms = b - a; return u === 'd' ? Math.round(ms / 864e5) : u === 'h' ? Math.round(ms / 36e5) : u === 'n' ? Math.round(ms / 6e4) : u === 's' ? Math.round(ms / 1e3) : u === 'm' ? (b.getFullYear() - a.getFullYear()) * 12 + b.getMonth() - a.getMonth() : u === 'yyyy' ? b.getFullYear() - a.getFullYear() : u === 'ww' ? Math.round(ms / 6048e5) : Math.round(ms / 864e5); }
      case 'monthname': return new Date(2000, N(0) - 1, 1).toLocaleDateString(undefined, { month: has(1) && this.truthy(A(1)) ? 'short' : 'long' });
      case 'weekdayname': return new Date(2000, 0, 1 + ((N(0) - 1 - new Date(2000, 0, 1).getDay() + 7) % 7)).toLocaleDateString(undefined, { weekday: 'long' });
      case 'format': return this.format(A(0), has(1) ? S(1) : '');
      case 'iif': return this.truthy(A(0)) ? A(1) : A(2);
      case 'choose': { const i = N(0); return A(i); }
      case 'nz': return A(0) ?? A(1);
      case 'doevents': return 0;
      case 'err': return this.errObj();
      case 'hex': return Math.round(N(0)).toString(16).toUpperCase(); case 'oct': return Math.round(N(0)).toString(8);
      case 'beep': return undefined;
      default: return NOPE;
    }
  }
  errObj() {
    const I = this;
    return { vbType: 'ErrObject', vbGet(n) { const k = lc(n); if (k === 'number') return I.err?.number || 0; if (k === 'description') return I.err?.description || ''; if (k === 'clear') { I.err = null; return undefined; } if (k === 'raise') return undefined; if (k === 'source') return 'Project'; return undefined; }, vbSet() { }, vbDefault() { return I.err?.number || 0; }, vbIndex() { return undefined; } };
  }
  format(v, fmt) {
    const f = lc(fmt);
    if (typeof v === 'number' && v > 1e11 && /[dmyhns]/.test(f)) { const d = new Date(v); const p = (x, n = 2) => String(x).padStart(n, '0'); return fmt.replace(/yyyy/gi, d.getFullYear()).replace(/yy/gi, String(d.getFullYear()).slice(-2)).replace(/mmmm/gi, d.toLocaleDateString(undefined, { month: 'long' })).replace(/mm/g, p(d.getMonth() + 1)).replace(/dd/gi, p(d.getDate())).replace(/hh/gi, p(d.getHours())).replace(/nn/gi, p(d.getMinutes())).replace(/ss/gi, p(d.getSeconds())); }
    if (f === 'currency') return Number(this.num(v)).toLocaleString(undefined, { style: 'currency', currency: 'EUR' });
    if (f === 'percent') return (this.num(v) * 100).toFixed(2) + '%';
    if (f === 'fixed') return this.num(v).toFixed(2); if (f === 'standard') return this.num(v).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    if (/^[#0,.]+%?$/.test(fmt)) { const dec = (fmt.split('.')[1] || '').replace('%', '').length; let n = this.num(v); if (fmt.endsWith('%')) n *= 100; let s = fmt.includes(',') ? n.toLocaleString('en-US', { minimumFractionDigits: (fmt.split('.')[1] || '').replace(/[#%]/g, '').length, maximumFractionDigits: dec }) : n.toFixed(dec); const minInt = (fmt.split('.')[0].match(/0/g) || []).length; const [ip, fp] = s.split('.'); s = ip.padStart(minInt, '0') + (fp ? '.' + fp : ''); return s + (fmt.endsWith('%') ? '%' : ''); }
    return this.str(v);
  }
}
export const NOPE = Symbol('nope');
