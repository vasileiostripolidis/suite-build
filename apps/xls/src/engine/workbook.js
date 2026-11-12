// Μοντέλο βιβλίου εργασίας: φύλλα, κελιά (αραιή αποθήκευση), ονόματα, πίνακες, και ο υπολογισμός
// (γράφος εξαρτήσεων, επανυπολογισμός μόνο όσων επηρεάζονται, κυκλικές αναφορές, δυναμικοί πίνακες με «χύσιμο»).
import { key, keyRow, keyCol, MAX_ROWS, MAX_COLS, parseA1, parseRange } from './address.js';
import { parse, ParseError } from './parser.js';
import { ERR, XErr, XArray, XRef, isErr, isArr, parseNumberText, ERR_BY_CODE } from './values.js';
import { Evaluator } from './evaluator.js';
import { renameSheetRefs, deleteSheetRefs, shiftRefs } from './refedit.js';

export class Sheet {
  constructor(name) {
    this.name = name;
    this.cells = new Map(); // key → { v, f, ast, s }
    this.spill = new Map(); // key κελιού χυσίματος → key κελιού-πηγής
    this.spills = new Map(); // key πηγής → { rows, cols }
    this.rows = new Map(); // γραμμή → { h, hidden, s, level }
    this.cols = new Map(); // στήλη → { w, hidden, s, level }
    this.merges = []; // { r1,c1,r2,c2 }
    this.props = {}; // freeze, zoom, protection, tab color, κ.λπ.
    this.cf = []; this.validations = []; this.comments = new Map(); this.charts = []; this.shapes = []; this.sparklines = []; this.pivots = []; this.slicers = [];
    this.hidden = false;
  }
  cell(r, c) { return this.cells.get(key(r, c)); }
  /** Όρια χρησιμοποιούμενης περιοχής. */
  usedRange() {
    let r1 = Infinity, c1 = Infinity, r2 = -1, c2 = -1;
    for (const k of this.cells.keys()) { const r = keyRow(k); const c = keyCol(k); if (r < r1) r1 = r; if (r > r2) r2 = r; if (c < c1) c1 = c; if (c > c2) c2 = c; }
    for (const k of this.spill.keys()) { const r = keyRow(k); const c = keyCol(k); if (r < r1) r1 = r; if (r > r2) r2 = r; if (c < c1) c1 = c; if (c > c2) c2 = c; }
    return r2 < 0 ? null : { r1, c1, r2, c2 };
  }
}

const fid = (si, k) => si * MAX_ROWS * MAX_COLS + k; // μοναδικό αναγνωριστικό κελιού στο βιβλίο
const fidSheet = (f) => Math.floor(f / (MAX_ROWS * MAX_COLS));
const fidKey = (f) => f % (MAX_ROWS * MAX_COLS);
const BUCKET = 64;

export class Workbook {
  constructor() {
    this.sheets = [];
    this.names = new Map(); // πεζά → { name, formula, ast, sheet (index ή null για όλο το βιβλίο), comment }
    this.media = {}; // εικόνες: id → { mime, data (base64) }
    this.tables = []; // { name, sheet, r1,c1,r2,c2, header, totals, columns:[name], style }
    this.styles = [{}]; // 0 = προεπιλογή· τα κελιά κρατούν δείκτη
    this.props = { calcMode: 'auto', iterate: false, maxIter: 100, maxChange: 0.001, date1904: false };
    this.circular = new Set();
    this.listeners = new Set();
    // δείκτες εξαρτήσεων
    this.prec = new Map(); // fid → [ {si, r1,c1,r2,c2} ]
    this.cellDeps = new Map(); // fid(κελιού) → Set(fid τύπων)
    this.rangeDeps = new Map(); // si → Map(bucket → [{r1,c1,r2,c2,f}])
    this.nameDeps = new Map(); // όνομα πεζά → Set(fid)
    this.volatile = new Set();
    this.dirty = new Set();
    this.ev = new Evaluator(this);
    this.functions = this.ev.functions; // επεκτάσιμο (προσαρμοσμένες συναρτήσεις)
    this.batch = 0;
  }
  /* ---------- φύλλα ---------- */
  addSheet(name = this.nextSheetName(), at = this.sheets.length) {
    if (this.sheetIndex(name) >= 0) throw new Error(`Υπάρχει ήδη φύλλο «${name}»`);
    const s = new Sheet(name); this.sheets.splice(at, 0, s);
    if (at < this.sheets.length - 1) { // οι δείκτες φύλλων πινάκων και τοπικών ονομάτων μετατοπίζονται
      this.tables = this.tables.map((t) => (t.sheet >= at ? { ...t, sheet: t.sheet + 1 } : t));
      if ([...this.names.values()].some((n) => n.sheet != null && n.sheet >= at)) { const m = new Map(); for (const n of this.names.values()) { const x = n.sheet != null && n.sheet >= at ? { ...n, sheet: n.sheet + 1 } : n; m.set((x.sheet == null ? '' : x.sheet + '!') + x.name.toLowerCase(), x); } this.names = m; }
    }
    if (at < this.sheets.length - 1) this.reindexAll();
    this.emit({ type: 'sheets' }); return s;
  }
  nextSheetName() { let i = this.sheets.length + 1; while (this.sheetIndex('Φύλλο' + i) >= 0) i++; return 'Φύλλο' + i; }
  sheetIndex(name) { if (name == null) return -1; const n = String(name).toLowerCase(); return this.sheets.findIndex((s) => s.name.toLowerCase() === n); }
  renameSheet(si, name) {
    const old = this.sheets[si].name; if (old === name) return;
    if (!name || /[\\/?*[\]:]/.test(name) || name.length > 31 || /^'|'$/.test(name)) throw new Error('Μη έγκυρο όνομα φύλλου');
    if (this.sheetIndex(name) >= 0 && this.sheetIndex(name) !== si) throw new Error(`Υπάρχει ήδη φύλλο «${name}»`);
    this.sheets[si].name = name;
    this.rewriteFormulas((f) => renameSheetRefs(f, old, name));
    this.reindexAll(); this.emit({ type: 'sheets' });
  }
  deleteSheet(si) {
    if (this.sheets.length <= 1) throw new Error('Το βιβλίο πρέπει να έχει τουλάχιστον ένα φύλλο');
    const order = this.sheets.map((s) => s.name); const name = order[si];
    this.sheets.splice(si, 1);
    this.tables = this.tables.filter((t) => t.sheet !== si).map((t) => (t.sheet > si ? { ...t, sheet: t.sheet - 1 } : t));
    for (const [k, n] of [...this.names]) if (n.sheet === si) this.names.delete(k); else if (n.sheet != null && n.sheet > si) { this.names.delete(k); n.sheet--; this.names.set(n.sheet + '!' + n.name.toLowerCase(), n); }
    this.rewriteFormulas((f) => deleteSheetRefs(f, name, order));
    this.reindexAll(); this.recalcAll(); this.emit({ type: 'sheets' });
  }
  /** Εφαρμόζει μετασχηματισμό σε όλους τους τύπους (κελιά και ονόματα). fn(f, sheetName) → νέο f. */
  rewriteFormulas(fn, { names = true } = {}) {
    this.sheets.forEach((sh) => { for (const cell of sh.cells.values()) if (cell.f != null) { const nf = fn(cell.f, sh.name); if (nf !== cell.f) { cell.f = nf; cell.ast = safeParse(nf); } } });
    if (names) for (const n of this.names.values()) { const own = n.sheet != null ? this.sheets[n.sheet]?.name ?? '' : ''; const nf = fn(n.formula, own); if (nf !== n.formula) { n.formula = nf; n.ast = safeParse(nf); } }
    // αναφορές γραφημάτων και γραμμών τάσης (sparklines): ακολουθούν μετονομασίες/εισαγωγές/διαγραφές
    const fix = (o, k, own) => { if (typeof o[k] === 'string' && o[k].startsWith('=')) { const nf = fn(o[k].slice(1), own); if ('=' + nf !== o[k]) o[k] = '=' + nf; } };
    this.sheets.forEach((sh) => { for (const ch of sh.charts || []) { fix(ch, 'titleRef', sh.name); for (const s of ch.series || []) for (const k of ['name', 'cat', 'val', 'x', 'size']) fix(s, k, sh.name); } for (const g of sh.sparklines || []) for (const it of g.items || []) fix(it, 'data', sh.name); for (const p of sh.pivots || []) fix(p, 'source', sh.name); for (const x of sh.shapes || []) { fix(x, 'textLink', sh.name); if (x.ctl) { fix(x.ctl, 'link', sh.name); fix(x.ctl, 'range', sh.name); } } });
  }
  /** Εισαγωγή (n>0) ή διαγραφή (n<0) γραμμών (axis 'row') ή στηλών ('col') στο φύλλο si, από τη θέση at. */
  shift(si, axis, at, n) {
    const sh = this.sheets[si]; const del = n < 0 ? -n : 0; const MAX = axis === 'row' ? MAX_ROWS : MAX_COLS;
    const mv = (x) => (x < at ? x : n > 0 ? x + n : x < at + del ? null : x - del);
    const keyMove = (k) => { const r = keyRow(k); const c = keyCol(k); if (axis === 'row') { const r2 = mv(r); return r2 == null || r2 >= MAX ? null : key(r2, c); } const c2 = mv(c); return c2 == null || c2 >= MAX ? null : key(r, c2); };
    const remap = (m) => { const out = new Map(); for (const [k, v] of m) { const nk = keyMove(k); if (nk != null) out.set(nk, v); } return out; };
    sh.cells = remap(sh.cells); sh.comments = remap(sh.comments); sh.spill.clear(); sh.spills.clear();
    const lines = axis === 'row' ? sh.rows : sh.cols; const nl = new Map(); for (const [i, v] of lines) { const j = mv(i); if (j != null && j < MAX) nl.set(j, v); }
    if (axis === 'row') sh.rows = nl; else sh.cols = nl;
    const area = (g) => { const a = axis === 'row' ? 'r' : 'c'; const lo = g[a + '1']; const hi = g[a + '2']; let nlo = lo < at ? lo : n > 0 ? lo + n : lo >= at + del ? lo - del : at; let nhi = hi < at ? hi : n > 0 ? hi + n : hi >= at + del ? hi - del : at - 1; if (nhi < nlo) return null; return { ...g, [a + '1']: nlo, [a + '2']: Math.min(nhi, MAX - 1) }; };
    sh.merges = sh.merges.map(area).filter(Boolean);
    { const k = axis === 'row' ? 'r' : 'c'; for (const ch of [...(sh.charts || []), ...(sh.shapes || [])]) { const nv = mv(ch.anchor[k]); ch.anchor[k] = nv == null ? Math.min(at, MAX - 1) : Math.min(nv, MAX - 1); }
      for (const g of sh.sparklines || []) g.items = (g.items || []).filter((it) => { const nv = mv(it[k]); if (nv == null || nv >= MAX) return false; it[k] = nv; return true; }); sh.sparklines = (sh.sparklines || []).filter((g) => g.items.length);
      for (const p of sh.pivots || []) { const nv = mv(p.at[k]); p.at[k] = nv == null ? Math.min(at, MAX - 1) : Math.min(nv, MAX - 1); if (p.out) p.out = area(p.out); }
      for (const x of sh.slicers || []) { const nv = mv(x.anchor[k]); x.anchor[k] = nv == null ? Math.min(at, MAX - 1) : Math.min(nv, MAX - 1); } }
    for (const list of [sh.cf, sh.validations]) for (let i = list.length - 1; i >= 0; i--) { const ranges = (list[i].ranges || []).map(area).filter(Boolean); if (!ranges.length) list.splice(i, 1); else list[i].ranges = ranges; }
    for (const rule of [...sh.cf, ...sh.validations]) if (rule.formulas) rule.formulas = rule.formulas.map((f) => (f == null ? f : shiftRefs(String(f), { ownSheet: sh.name, target: sh.name, axis, at, n })));
    this.tables = this.tables.map((t) => (t.sheet === si ? area(t) : t)).filter(Boolean);
    this.rewriteFormulas((f, own) => shiftRefs(f, { ownSheet: own, target: sh.name, axis, at, n }));
    this.reindexAll(); this.recalcAll(); this.emit({ type: 'structure', si });
  }
  insertRows(si, at, n = 1) { this.shift(si, 'row', at, n); }
  deleteRows(si, at, n = 1) { this.shift(si, 'row', at, -n); }
  insertCols(si, at, n = 1) { this.shift(si, 'col', at, n); }
  deleteCols(si, at, n = 1) { this.shift(si, 'col', at, -n); }
  moveSheet(from, to) { const [s] = this.sheets.splice(from, 1); this.sheets.splice(to, 0, s); this.reindexAll(); this.emit({ type: 'sheets' }); }
  forEachFormula(fn) { this.sheets.forEach((s, si) => { for (const [k, cell] of s.cells) if (cell.f != null) fn(s, k, cell, si); }); }

  /* ---------- κελιά ---------- */
  /** Εισαγωγή όπως την πληκτρολογεί ο χρήστης: «=τύπος», αριθμός, ημερομηνία, λογική τιμή, κείμενο. */
  setInput(si, r, c, input) {
    if (input == null || input === '') return this.setCell(si, r, c, { v: null, f: null });
    const s = String(input);
    if (s.startsWith('=') && s.length > 1) return this.setCell(si, r, c, { f: s.slice(1) });
    if (s.startsWith("'")) return this.setCell(si, r, c, { v: s.slice(1), f: null, textPrefix: true });
    if (/^(true|false)$/i.test(s.trim())) return this.setCell(si, r, c, { v: /^true$/i.test(s.trim()), f: null });
    const e = ERR_BY_CODE[s.trim().toUpperCase()]; if (e) return this.setCell(si, r, c, { v: e, f: null });
    const n = parseNumberText(s); if (n != null) return this.setCell(si, r, c, { v: n, f: null, guessFmt: guessFormat(s) });
    return this.setCell(si, r, c, { v: s, f: null });
  }
  /** Ορισμός τιμής/τύπου (χαμηλό επίπεδο). */
  setCell(si, r, c, { v = null, f = null, s, textPrefix, guessFmt } = {}) {
    const sh = this.sheets[si]; const k = key(r, c); const old = sh.cells.get(k);
    const id = fid(si, k);
    if (old?.f != null) this.unindex(id);
    if (f == null && v == null && (s == null ? !old?.s : !s)) { sh.cells.delete(k); }
    else {
      const cell = { v, f: null, s: s ?? old?.s };
      if (textPrefix) cell.q = true;
      if (guessFmt && !cell.s) cell.guess = guessFmt;
      if (f != null) { cell.f = f; cell.ast = safeParse(f); cell.v = null; this.index(id, cell.ast, si, r, c); }
      sh.cells.set(k, cell);
    }
    // αν το κελί ήταν μέσα σε περιοχή χυσίματος/το εμπόδιζε: η πηγή ξαναϋπολογίζεται
    const spAnchor = sh.spill.get(k); if (spAnchor != null && spAnchor !== k) this.dirty.add(fid(si, spAnchor));
    for (const [ak, ext] of sh.spills) if (ext.blocked && r >= keyRow(ak) && r < keyRow(ak) + ext.rows && c >= keyCol(ak) && c < keyCol(ak) + ext.cols) this.dirty.add(fid(si, ak));
    if (f != null) this.dirty.add(id);
    this.markDependents(si, r, c, r, c);
    if (!this.batch) this.recalc();
    this.emit({ type: 'cell', si, r, c });
  }
  /** Ομαδικές αλλαγές με έναν μόνο επανυπολογισμό. */
  transact(fn) { this.batch++; try { return fn(); } finally { if (--this.batch === 0) { this.recalc(); this.emit({ type: 'batch' }); } } }

  /** Τιμή κελιού (μετά τον υπολογισμό), λαμβάνοντας υπόψη τα «χυμένα» αποτελέσματα. */
  getValue(si, r, c) {
    const sh = this.sheets[si]; if (!sh) return ERR.REF; const k = key(r, c);
    const cell = sh.cells.get(k);
    if (cell) { if (cell.f != null && this.dirty.has(fid(si, k))) this.computeOne(fid(si, k)); return cell.f != null && isArr(cell.v) ? cell.v.get(0, 0) : cell.v; }
    const a = sh.spill.get(k);
    if (a != null) { const ac = sh.cells.get(a); if (ac && isArr(ac.v)) return ac.v.get(r - keyRow(a), c - keyCol(a)); }
    return null;
  }
  getFormula(si, r, c) { const cell = this.sheets[si]?.cell(r, c); return cell?.f != null ? '=' + cell.f : null; }
  /** Το κείμενο που εμφανίζεται στη γραμμή τύπων. */
  getInput(si, r, c) {
    const cell = this.sheets[si]?.cell(r, c); if (!cell) return '';
    if (cell.f != null) return '=' + cell.f;
    if (cell.dt) { const t = this.sheets[si].props.dataTables?.find((x) => x.id === cell.dt); if (t) return `{=TABLE(${t.row || ''},${t.col || ''})}`; }
    const v = cell.v; if (v == null) return ''; if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; if (isErr(v)) return v.code;
    return (cell.q ? "'" : '') + String(v);
  }

  /* ---------- ονόματα ---------- */
  defineName(name, formula, sheet = null, comment = '') {
    const k = (sheet == null ? '' : sheet + '!') + name.toLowerCase();
    const f = formula.replace(/^=/, '');
    this.names.set(k, { name, formula: f, ast: safeParse(f), sheet, comment });
    // οι τύποι που χρησιμοποιούν το όνομα αποκτούν τις νέες εξαρτήσεις του
    for (const id of [...(this.nameDeps.get(name.toLowerCase()) || [])]) this.reindexOne(id);
    for (const id of this.nameDeps.get(name.toLowerCase()) || []) this.dirty.add(id);
    this.dirtyDependentsOf([...(this.nameDeps.get(name.toLowerCase()) || [])]);
    if (!this.batch) this.recalc();
    this.emit({ type: 'names' });
  }
  deleteName(name, sheet = null) { this.names.delete((sheet == null ? '' : sheet + '!') + name.toLowerCase()); for (const id of this.nameDeps.get(name.toLowerCase()) || []) this.dirty.add(id); if (!this.batch) this.recalc(); this.emit({ type: 'names' }); }
  getName(name, si) { const n = name.toLowerCase(); return (si != null && this.names.get(si + '!' + n)) || this.names.get(n) || null; }

  /* ---------- δείκτες εξαρτήσεων ---------- */
  index(id, ast, si, r, c) {
    const areas = []; let vol = false;
    const walk = (n) => {
      if (!n || typeof n !== 'object') return;
      switch (n.t) {
        case 'ref': { const s2 = n.sheet == null ? si : this.sheetIndex(n.sheet); if (s2 >= 0) areas.push({ si: s2, r1: n.r, c1: n.c, r2: n.r, c2: n.c }); if (n.sheet2) vol = true; return; }
        case 'range': { const s2 = n.sheet == null ? si : this.sheetIndex(n.sheet); if (s2 >= 0) areas.push({ si: s2, r1: Math.min(n.a.r, n.b.r), c1: Math.min(n.a.c, n.b.c), r2: Math.max(n.a.r, n.b.r), c2: Math.max(n.a.c, n.b.c) }); if (n.sheet2) vol = true; return; }
        case 'name': { const k = n.name.toLowerCase(); if (!this.nameDeps.has(k)) this.nameDeps.set(k, new Set()); this.nameDeps.get(k).add(id); const def = this.getName(n.name, si); if (def) { const save = []; walkName(def.ast, save); } else vol = vol || false; return; }
        case 'sref': vol = true; return; // πίνακες: απλή προσέγγιση, επανυπολογίζονται πάντα
        case 'func': if (VOLATILE.has(n.name)) vol = true; n.args.forEach(walk); return;
        default: for (const k of ['a', 'b', 'e', 'fn']) if (n[k]) walk(n[k]); if (n.refs) n.refs.forEach(walk); if (n.args) n.args.forEach(walk);
      }
    };
    const seen = new Set();
    const walkName = (a) => { if (!a || seen.has(a)) return; seen.add(a); walk(a); };
    walk(ast);
    if (vol) this.volatile.add(id);
    this.prec.set(id, areas);
    for (const g of areas) {
      if (g.r1 === g.r2 && g.c1 === g.c2) { const cid = fid(g.si, key(g.r1, g.c1)); if (!this.cellDeps.has(cid)) this.cellDeps.set(cid, new Set()); this.cellDeps.get(cid).add(id); }
      else { if (!this.rangeDeps.has(g.si)) this.rangeDeps.set(g.si, new Map()); const m = this.rangeDeps.get(g.si); const e = { ...g, f: id }; for (let b = Math.floor(g.c1 / BUCKET); b <= Math.floor(g.c2 / BUCKET); b++) { if (!m.has(b)) m.set(b, []); m.get(b).push(e); } }
    }
  }
  unindex(id) {
    const areas = this.prec.get(id); this.volatile.delete(id);
    if (!areas) return;
    for (const g of areas) {
      if (g.r1 === g.r2 && g.c1 === g.c2) this.cellDeps.get(fid(g.si, key(g.r1, g.c1)))?.delete(id);
      else { const m = this.rangeDeps.get(g.si); if (m) for (let b = Math.floor(g.c1 / BUCKET); b <= Math.floor(g.c2 / BUCKET); b++) { const l = m.get(b); if (l) { const i = l.findIndex((e) => e.f === id); if (i >= 0) l.splice(i, 1); } } }
    }
    for (const s of this.nameDeps.values()) s.delete(id);
    this.prec.delete(id);
  }
  reindexOne(id) {
    const si = fidSheet(id); const k = fidKey(id); const cell = this.sheets[si]?.cells.get(k); this.unindex(id);
    if (cell?.f != null) this.index(id, cell.ast, si, keyRow(k), keyCol(k));
  }
  reindexAll() {
    this.prec.clear(); this.cellDeps.clear(); this.rangeDeps.clear(); this.nameDeps.clear(); this.volatile.clear();
    this.sheets.forEach((s, si) => { for (const [k, cell] of s.cells) if (cell.f != null) { this.index(fid(si, k), cell.ast, si, keyRow(k), keyCol(k)); this.dirty.add(fid(si, k)); } });
  }
  /** Οι τύποι που εξαρτώνται άμεσα από μια περιοχή. */
  directDependents(si, r1, c1, r2, c2, out = new Set()) {
    if (r1 === r2 && c1 === c2) { const s = this.cellDeps.get(fid(si, key(r1, c1))); if (s) for (const x of s) out.add(x); }
    else for (const [cid, s] of this.cellDeps) { if (fidSheet(cid) !== si) continue; const k = fidKey(cid); const r = keyRow(k); const c = keyCol(k); if (r >= r1 && r <= r2 && c >= c1 && c <= c2) for (const x of s) out.add(x); }
    const m = this.rangeDeps.get(si);
    if (m) for (let b = Math.floor(c1 / BUCKET); b <= Math.floor(c2 / BUCKET); b++) for (const e of m.get(b) || []) if (e.r1 <= r2 && e.r2 >= r1 && e.c1 <= c2 && e.c2 >= c1) out.add(e.f);
    return out;
  }
  markDependents(si, r1, c1, r2, c2) {
    const start = this.directDependents(si, r1, c1, r2, c2); this.dirtyDependentsOf([...start]);
  }
  dirtyDependentsOf(list) {
    const stack = [...list];
    while (stack.length) {
      const id = stack.pop(); if (this.dirty.has(id) && this.dirtyExpanded?.has(id)) continue;
      this.dirty.add(id); (this.dirtyExpanded ||= new Set()).add(id);
      const si = fidSheet(id); const k = fidKey(id); const r = keyRow(k); const c = keyCol(k);
      const ext = this.sheets[si]?.spills.get(k);
      const deps = this.directDependents(si, r, c, ext ? r + ext.rows - 1 : r, ext ? c + ext.cols - 1 : c);
      for (const d of deps) if (!this.dirty.has(d) || !this.dirtyExpanded.has(d)) stack.push(d);
    }
  }

  /* ---------- υπολογισμός ---------- */
  recalc() {
    if (this.props.calcMode === 'manual' && !this.forceCalc) { this.dirtyExpanded = null; return; }
    for (const v of this.volatile) this.dirty.add(v);
    if (this.volatile.size) this.dirtyDependentsOf([...this.volatile]);
    this.dirtyExpanded = null;
    this.circular.clear();
    const order = [...this.dirty];
    this.computing = new Set(); this.stack = [];
    let guard = 0;
    while (this.dirty.size && guard++ < 50) {
      for (const id of order) if (this.dirty.has(id)) this.computeOne(id);
      for (const id of [...this.dirty]) if (!order.includes(id)) order.push(id);
    }
    // επαναληπτικός υπολογισμός κυκλικών αναφορών (Αρχείο › Επιλογές › Ενεργοποίηση επαναληπτικού υπολογισμού)
    if (this.circular.size && this.props.iterate) {
      const ids = [...this.circular];
      for (let it = 0; it < this.props.maxIter; it++) {
        let delta = 0;
        for (const id of ids) {
          const si = fidSheet(id); const k = fidKey(id); const cell = this.sheets[si].cells.get(k); if (!cell) continue;
          const before = typeof cell.v === 'number' ? cell.v : 0;
          this.iterating = true; this.computing = new Set([id]);
          let v; try { v = this.ev.evalFormula(cell.ast, si, keyRow(k), keyCol(k)); } catch (e) { v = e instanceof XErr ? e : ERR.VALUE; }
          this.iterating = false;
          this.applyResult(si, k, cell, v);
          if (typeof cell.v === 'number') delta = Math.max(delta, Math.abs(cell.v - before));
        }
        if (delta < this.props.maxChange) break;
      }
      this.computing = null;
      // οι εξαρτώμενοι από τον κύκλο ξαναϋπολογίζονται με τις τελικές τιμές
      const outside = new Set(); for (const id of ids) { const si = fidSheet(id); const k = fidKey(id); this.directDependents(si, keyRow(k), keyCol(k), keyRow(k), keyCol(k), outside); }
      for (const id of ids) outside.delete(id);
      if (outside.size) { this.computing = new Set(); for (const id of outside) { this.dirty.add(id); } for (const id of outside) if (this.dirty.has(id)) this.computeOne(id); }
    }
    this.computing = null; this.stack = null;
  }
  recalcAll() { this.forEachFormula((s, k, cell, si) => this.dirty.add(fid(si, k))); const save = this.forceCalc; this.forceCalc = true; this.recalc(); this.forceCalc = save; this.emit({ type: 'recalc' }); }
  /** Υπολογισμός ενός τύπου· όσα κελιά διαβάζει και είναι «βρώμικα» υπολογίζονται πρώτα (αναδρομικά, με έλεγχο κύκλων). */
  computeOne(id) {
    const si = fidSheet(id); const k = fidKey(id); const sh = this.sheets[si]; const cell = sh?.cells.get(k);
    if (!cell || cell.f == null) { this.dirty.delete(id); return; }
    this.computing ||= new Set(); this.stack ||= [];
    if (this.computing.has(id)) {
      // κύκλος: όλα τα κελιά από το σημείο επανεισόδου και μετά ανήκουν σε αυτόν
      const i = this.stack.lastIndexOf(id); for (let j = Math.max(0, i); j < this.stack.length; j++) this.circular.add(this.stack[j]);
      return;
    }
    if (this.iterating) return;
    this.computing.add(id); this.stack.push(id); this.depth = (this.depth || 0) + 1;
    let v;
    try {
      if (this.depth > 2000) { // πολύ βαθιά αλυσίδα: υπολογίζονται πρώτα τα προηγούμενα κελιά (χωρίς αναδρομή)
        this.depth--; this.computing.delete(id); this.stack.pop(); this.deepChain(id); this.computing.add(id); this.stack.push(id); this.depth++;
      }
      // τύποι με συναρτήσεις που δεν υπάρχουν: κρατιέται η τιμή που είχε αποθηκεύσει το αρχείο
      v = cell.keepCached ? cell.cached ?? ERR.NAME : cell.ast instanceof XErr ? cell.ast : this.ev.evalFormula(cell.ast, si, keyRow(k), keyCol(k));
    } catch (e) { v = e instanceof XErr ? e : (console.warn('calc', e), ERR.VALUE); }
    this.computing.delete(id); this.stack.pop(); this.depth--;
    if (this.circular.has(id) && !this.props.iterate) v = 0;
    this.dirty.delete(id);
    this.applyResult(si, k, cell, v);
  }
  deepChain(id) {
    // σε αλυσίδες χιλιάδων κελιών: υπολογίζουμε τα προηγούμενα με τη σειρά, από το πρώτο προς το τελευταίο
    const chain = []; const seen = new Set([id]); let cur = id;
    for (;;) { const areas = this.prec.get(cur) || []; let nxt = null; for (const g of areas) { for (let r = g.r1; r <= g.r2 && !nxt; r++) for (let c = g.c1; c <= g.c2; c++) { const p = fid(g.si, key(r, c)); if (this.dirty.has(p) && !seen.has(p)) { nxt = p; break; } } if (nxt) break; } if (!nxt) break; seen.add(nxt); chain.push(nxt); cur = nxt; if (chain.length > 1e6) break; }
    for (let i = chain.length - 1; i >= 0; i--) if (this.dirty.has(chain[i])) this.computeOne(chain[i]);
  }
  applyResult(si, k, cell, v) {
    const sh = this.sheets[si];
    if (isRefLike(v)) v = this.ev.deref(v);
    // παλιό χύσιμο
    const old = sh.spills.get(k);
    if (old && !old.blocked) { for (let r = 0; r < old.rows; r++) for (let c = 0; c < old.cols; c++) if (r || c) sh.spill.delete(key(keyRow(k) + r, keyCol(k) + c)); }
    sh.spills.delete(k);
    if (isArr(v) && (v.rows > 1 || v.cols > 1)) {
      const r0 = keyRow(k); const c0 = keyCol(k); let blocked = r0 + v.rows > MAX_ROWS || c0 + v.cols > MAX_COLS;
      for (let r = 0; r < v.rows && !blocked; r++) for (let c = 0; c < v.cols; c++) { if (!r && !c) continue; const kk = key(r0 + r, c0 + c); const other = sh.cells.get(kk); const sp = sh.spill.get(kk); if ((other && (other.v != null || other.f != null)) || (sp != null && sp !== k)) { blocked = true; break; } }
      if (blocked) { sh.spills.set(k, { rows: v.rows, cols: v.cols, blocked: true }); cell.v = ERR.SPILL; }
      else { sh.spills.set(k, { rows: v.rows, cols: v.cols }); for (let r = 0; r < v.rows; r++) for (let c = 0; c < v.cols; c++) if (r || c) sh.spill.set(key(r0 + r, c0 + c), k); cell.v = v; }
      // οι εξαρτώμενοι από την περιοχή χυσίματος ξαναϋπολογίζονται
      const ext = sh.spills.get(k); const rows = Math.max(ext.rows, old?.rows || 1); const cols = Math.max(ext.cols, old?.cols || 1);
      if (!this.inSpillUpdate) { this.inSpillUpdate = true; const deps = this.directDependents(si, r0, c0, r0 + rows - 1, c0 + cols - 1); for (const d of deps) if (d !== fid(si, k)) this.dirty.add(d); this.inSpillUpdate = false; }
    } else {
      cell.v = isArr(v) ? v.get(0, 0) : v;
      if (old) { const r0 = keyRow(k); const c0 = keyCol(k); const deps = this.directDependents(si, r0, c0, r0 + old.rows - 1, c0 + old.cols - 1); for (const d of deps) if (d !== fid(si, k)) this.dirty.add(d); }
    }
  }

  /* ---------- γεγονότα ---------- */
  on(fn) { this.listeners.add(fn); return () => this.listeners.delete(fn); }
  emit(e) { if (this.batch && e.type === 'cell') return; for (const fn of this.listeners) fn(e); }
}
const isRefLike = (v) => v instanceof XRef;
export const VOLATILE = new Set(['NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'OFFSET', 'INDIRECT', 'CELL', 'INFO']);

export function safeParse(f) { try { return parse(f); } catch (e) { return e instanceof ParseError ? ERR.NAME : ERR.VALUE; } }
function guessFormat(s) {
  const t = s.trim();
  if (/%$/.test(t)) return /\.\d/.test(t) ? '0.00%' : '0%';
  if (/^[+-]?[$€£]/.test(t)) return t.includes('€') ? '#,##0.00 €' : '$#,##0.00';
  if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(t)) return 'yyyy-mm-dd';
  if (/^\d{4}-\d{1,2}-\d{1,2}[ T]\d/.test(t)) return 'yyyy-mm-dd hh:mm';
  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(t)) return 'm/d/yyyy';
  if (/^\d{1,2}:\d{2}(:\d{2})?\s*(am|pm)?$/i.test(t)) return /:\d{2}:\d{2}/.test(t) ? 'h:mm:ss' : 'h:mm';
  if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) return /\./.test(t) ? '#,##0.00' : '#,##0';
  if (/e/i.test(t) && /\d[eE][+-]?\d/.test(t)) return '0.00E+00';
  return null;
}
export { parseA1, parseRange };
