// Μοντέλο αντικειμένων του Excel για τις μακροεντολές VBA: Application, Workbook, Worksheets/Worksheet, Range
// (Value/Formula/Text, Cells, Offset, Resize, End, CurrentRegion, Font, Interior, NumberFormat, Borders, στοίχιση,
// Clear*, Copy, Insert/Delete, AutoFit, Merge, Sort, Find), WorksheetFunction. Αγγίζει μόνο το βιβλίο εργασίας.
import { VbaError, VbArray, NOPE } from './interp.js';
import { parseRange, parseA1, colName, MAX_ROWS, MAX_COLS, key } from '../engine/address.js';
import { isErr, isRef, isArr } from '../engine/values.js';
import { parse } from '../engine/parser.js';
import { intern, merge as mergeStyle } from '../core/styles.js';
import { cellLocked, allowed } from '../core/protect.js';

const lc = (s) => String(s).toLowerCase();
const argOf = (args, name, i) => { const n = args.find((a) => a.name && lc(a.name) === lc(name)); if (n) return n.v; const a = args[i]; return a && !a.missing && !a.name ? a.v : undefined; };
export const CONSTS = {
  vbcr: '\r', vblf: '\n', vbcrlf: '\r\n', vbnewline: '\r\n', vbtab: '\t', vbnullstring: '', vbnullchar: '\0',
  vbokonly: 0, vbokcancel: 1, vbabortretryignore: 2, vbyesnocancel: 3, vbyesno: 4, vbretrycancel: 5, vbcritical: 16, vbquestion: 32, vbexclamation: 48, vbinformation: 64,
  vbok: 1, vbcancel: 2, vbabort: 3, vbretry: 4, vbignore: 5, vbyes: 6, vbno: 7, vbtrue: -1, vbfalse: 0, vbbinarycompare: 0, vbtextcompare: 1, vbuppercase: 1, vblowercase: 2, vbpropercase: 3,
  vbblack: 0, vbred: 255, vbgreen: 65280, vbyellow: 65535, vbblue: 16711680, vbmagenta: 16711935, vbcyan: 16776960, vbwhite: 16777215,
  xlup: -4162, xldown: -4121, xltoleft: -4159, xltoright: -4161, xlshiftup: -4162, xlshifttoleft: -4159, xlshiftdown: -4121, xlshifttoright: -4161,
  xlleft: -4131, xlright: -4152, xlcenter: -4108, xlgeneral: 1, xljustify: -4130, xltop: -4160, xlbottom: -4107,
  xlascending: 1, xldescending: 2, xlyes: 1, xlno: 2, xlguess: 0, xlvalues: -4163, xlformulas: -4123, xlwhole: 1, xlpart: 2, xlbyrows: 1, xlbycolumns: 2, xlnext: 1, xlprevious: 2,
  xlcontinuous: 1, xldash: -4115, xldot: -4118, xldouble: -4119, xllinestylenone: -4142, xlnone: -4142, xlthin: 2, xlmedium: -4138, xlthick: 4, xlhairline: 1,
  xledgeleft: 7, xledgetop: 8, xledgebottom: 9, xledgeright: 10, xlinsidevertical: 11, xlinsidehorizontal: 12,
  xlcalculationautomatic: -4105, xlcalculationmanual: -4135, xlpastevalues: -4163, xlpasteformats: -4122, xlpasteall: -4104, xlcelltypeblanks: 4, xlcelltypelastcell: 11,
  xlsheetvisible: -1, xlsheethidden: 0, xlsheetveryhidden: 2, true: true, false: false,
};
const bgrToHex = (n) => { n = Math.round(+n); if (!(n >= 0)) return null; const r = n & 255; const g = (n >> 8) & 255; const b = (n >> 16) & 255; return '#' + [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join(''); };
const hexToBgr = (h) => { const m = String(h || '').match(/^#?([0-9a-f]{6})$/i); if (!m) return 16777215; const v = parseInt(m[1], 16); return ((v & 255) << 16) | (v & 0xff00) | (v >> 16); };
const COLOR_INDEX = [null, '#000000', '#ffffff', '#ff0000', '#00ff00', '#0000ff', '#ffff00', '#ff00ff', '#00ffff', '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#c0c0c0', '#808080', '#9999ff', '#993366', '#ffffcc', '#ccffff', '#660066', '#ff8080', '#0066cc', '#ccccff', '#000080', '#ff00ff', '#ffff00', '#00ffff', '#800080', '#800000', '#008080', '#0000ff', '#00ccff', '#ccffff', '#ccffcc', '#ffff99', '#99ccff', '#ff99cc', '#cc99ff', '#ffcc99', '#3366ff', '#33cccc', '#99cc00', '#ffcc00', '#ff9900', '#ff6600', '#666699', '#969696', '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333'];
const ALIGN_IN = { '-4131': 'left', '-4152': 'right', '-4108': 'center', 1: null, '-4130': 'justify', 7: 'centerContinuous' }; const ALIGN_OUT = { left: -4131, right: -4152, center: -4108, justify: -4130, centerContinuous: 7 };
const VALIGN_IN = { '-4160': 'top', '-4108': 'center', '-4107': 'bottom' }; const VALIGN_OUT = { top: -4160, center: -4108, bottom: -4107 };
const LINE = { 1: 'thin', '-4115': 'dashed', '-4118': 'dotted', '-4119': 'double' }; const WEIGHT = { 1: 'hair', 2: 'thin', '-4138': 'medium', 4: 'thick' };

class H {
  constructor(type, def) { this.vbType = type; this.defName = def || null; }
  vbGet(n, args, asStmt) {
    const k = lc(n); const m = this['m_' + k]; if (typeof m === 'function') return m.call(this, args || [], asStmt);
    const g = this['g_' + k]; if (typeof g === 'function') { const v = g.call(this); return args && args.length && v && v.vbIndex ? v.vbIndex(args.map((a) => a.v)) : v; }
    throw new VbaError(`Το αντικείμενο ${this.vbType} δεν υποστηρίζει την ιδιότητα ή μέθοδο «${n}»`, 438);
  }
  vbSet(n, v, args = []) {
    const s = this['s_' + lc(n)]; if (typeof s === 'function') return s.call(this, v, args);
    if (args.length || this['m_' + lc(n)]) { const o = this.vbGet(n, args); if (o && o.vbSetDefault) return o.vbSetDefault(v); }
    throw new VbaError(`Η ιδιότητα «${n}» του ${this.vbType} δεν μπορεί να οριστεί`, 438);
  }
  vbDefault() { if (this.defName) return this.vbGet(this.defName, []); return `[${this.vbType}]`; }
  vbIndex(ix) { if (this.m_item) return this.m_item(ix.map((v) => ({ v }))); throw new VbaError('Το αντικείμενο δεν είναι συλλογή', 438); }
  vbSame(o) { return this === o || (this.key && o?.key && this.key() === o.key()); }
}

/**
 * ctx: { wb, active() → si, setActive(si), sel() → {r,c,ranges}, select(si, g), status(t), changed(), userName(), fileName(), filePath(),
 *        save(), runMacro(name, args), calculate() }
 */
export function createExcel(ctx) {
  const wb = ctx.wb;
  const protect = (si, g) => { const sh = wb.sheets[si]; if (!sh.props.protection?.on) return; for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 5000); r++) for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 500); c++) if (cellLocked(wb, sh, r, c)) throw new VbaError('Το κελί ή το γράφημα που προσπαθείτε να αλλάξετε βρίσκεται σε προστατευμένο φύλλο.', 1004); };
  const sheetIdx = (x) => { if (typeof x === 'number') { const i = Math.round(x) - 1; if (!wb.sheets[i]) throw new VbaError('Ο δείκτης είναι εκτός περιοχής', 9); return i; } const i = wb.sheets.findIndex((s) => lc(s.name) === lc(x)); if (i < 0) throw new VbaError('Ο δείκτης είναι εκτός περιοχής', 9); return i; };
  const used = (si) => wb.sheets[si].usedRange() || { r1: 0, c1: 0, r2: 0, c2: 0 };
  const toVal = (v) => (isErr(v) ? v.code : v ?? '');
  const restyle = (si, g, patch) => { protectFmt(si); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const sh = wb.sheets[si]; const cell = sh.cells.get(key(r, c)); const st = mergeStyle(wb.styles[cell?.s || 0] || {}, patch); const s = intern(wb, st); if (cell) cell.s = s || undefined; else if (s) sh.cells.set(key(r, c), { v: null, f: null, s }); } ctx.changed(); };
  const protectFmt = (si) => { if (!allowed(wb.sheets[si], 'formatCells')) throw new VbaError('Η μορφοποίηση δεν επιτρέπεται σε προστατευμένο φύλλο.', 1004); };
  const styleOf = (si, r, c) => wb.styles[wb.sheets[si].cells.get(key(r, c))?.s || 0] || {};
  /** Αναφορά κειμένου → περιοχή στο φύλλο si */
  function resolveRef(si, text) {
    const t = String(text).trim(); let g = parseRange(t.replace(/\$/g, '').toUpperCase());
    if (g) return { si, g };
    const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(t); if (m) { const s2 = sheetIdx((m[1] || m[2]).replace(/''/g, "'")); g = parseRange(m[3].replace(/\$/g, '').toUpperCase()); if (g) return { si: s2, g }; }
    // όνομα (π.χ. «Πωλήσεις») ή πίνακας
    try { const v = wb.ev.eval(parse(t), { ev: wb.ev, wb, si, r: 0, c: 0, scope: null }); if (isRef(v)) return { si: v.sheet, g: { r1: v.r1, c1: v.c1, r2: v.r2, c2: v.c2 } }; } catch { /* */ }
    throw new VbaError(`Η μέθοδος Range απέτυχε («${t}»)`, 1004);
  }

  class Range extends H {
    constructor(si, g) { super('Range', 'value'); this.si = si; this.g = { r1: Math.max(0, g.r1), c1: Math.max(0, g.c1), r2: Math.min(MAX_ROWS - 1, g.r2), c2: Math.min(MAX_COLS - 1, g.c2) }; }
    key() { return `${this.si}:${this.g.r1},${this.g.c1},${this.g.r2},${this.g.c2}`; }
    get rows() { return this.g.r2 - this.g.r1 + 1; } get cols() { return this.g.c2 - this.g.c1 + 1; }
    clip() { if (this.rows * this.cols <= 2e6) return this.g; const u = used(this.si); return { r1: this.g.r1, c1: this.g.c1, r2: Math.min(this.g.r2, Math.max(this.g.r1, u.r2)), c2: Math.min(this.g.c2, Math.max(this.g.c1, u.c2)) }; }
    vbSetDefault(v) { return this.s_value(v); }
    vbEach() { const g = this.clip(); const out = []; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) out.push(new Range(this.si, { r1: r, c1: c, r2: r, c2: c })); return out; }
    vbIndex(ix) { return this.m_item(ix.map((v) => ({ v }))); }
    m_item(a) { const r = Math.round(+argOf(a, 'RowIndex', 0)); const c0 = argOf(a, 'ColumnIndex', 1); if (c0 === undefined) { const n = r - 1; return this.at(Math.floor(n / this.cols), n % this.cols); } const c = typeof c0 === 'string' ? (parseA1(c0.toUpperCase() + '1')?.c ?? 0) - this.g.c1 + 1 : Math.round(+c0); return this.at(r - 1, c - 1); }
    at(dr, dc) { const r = this.g.r1 + dr; const c = this.g.c1 + dc; return new Range(this.si, { r1: r, c1: c, r2: r, c2: c }); }
    g_value() { if (this.rows === 1 && this.cols === 1) return toVal(wb.getValue(this.si, this.g.r1, this.g.c1)); const g = this.clip(); const arr = new VbArray([{ lo: 1, hi: g.r2 - g.r1 + 1 }, { lo: 1, hi: g.c2 - g.c1 + 1 }]); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) arr.set([r - g.r1 + 1, c - g.c1 + 1], toVal(wb.getValue(this.si, r, c))); return arr; }
    g_value2() { return this.g_value(); }
    m_value() { return this.g_value(); }
    s_value(v) {
      const g = this.clip(); protect(this.si, g);
      const text = (x) => (x == null ? '' : typeof x === 'boolean' ? (x ? 'TRUE' : 'FALSE') : typeof x === 'number' ? String(x) : String(x));
      wb.transact(() => {
        if (v instanceof VbArray) { const d = v.dims; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const i = d[0].lo + (r - g.r1); const j = d.length > 1 ? d[1].lo + (c - g.c1) : null; let x; try { x = j == null ? (r === g.r1 ? v.get([d[0].lo + (c - g.c1)]) : undefined) : v.get([i, j]); } catch { x = '#N/A'; } setOne(this.si, r, c, x); } return; }
        for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) setOne(this.si, r, c, v);
      });
      ctx.changed();
      function setOne(si, r, c, x) { if (typeof x === 'number' || typeof x === 'boolean') { const cell = wb.sheets[si].cells.get(key(r, c)); wb.setCell(si, r, c, { v: x, f: null, s: cell?.s || 0 }); } else { const s = text(x); const cell = wb.sheets[si].cells.get(key(r, c)); if (s.startsWith('=') && s.length > 1) wb.setInput(si, r, c, s); else { wb.setCell(si, r, c, { v: s === '' ? null : s, f: null, s: cell?.s || 0 }); } } }
    }
    s_value2(v) { return this.s_value(v); }
    g_formula() { if (this.rows === 1 && this.cols === 1) return wb.getInput(this.si, this.g.r1, this.g.c1); const g = this.clip(); const arr = new VbArray([{ lo: 1, hi: g.r2 - g.r1 + 1 }, { lo: 1, hi: g.c2 - g.c1 + 1 }]); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) arr.set([r - g.r1 + 1, c - g.c1 + 1], wb.getInput(this.si, r, c)); return arr; }
    s_formula(v) {
      const g = this.clip(); protect(this.si, g); const base = String(v ?? '');
      wb.transact(() => { for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const cell = wb.sheets[this.si].cells.get(key(r, c)); let t = base; if (t.startsWith('=') && (r !== g.r1 || c !== g.c1)) t = ctx.offsetFormula(t, r - g.r1, c - g.c1); wb.setInput(this.si, r, c, t); const now = wb.sheets[this.si].cells.get(key(r, c)); if (now && cell?.s) now.s = cell.s; } });
      ctx.changed();
    }
    g_formulalocal() { return this.g_formula(); } s_formulalocal(v) { return this.s_formula(v); }
    g_hasformula() { return wb.sheets[this.si].cells.get(key(this.g.r1, this.g.c1))?.f != null; }
    g_text() { return ctx.displayText(this.si, this.g.r1, this.g.c1); }
    g_row() { return this.g.r1 + 1; } g_column() { return this.g.c1 + 1; }
    g_count() { return this.rows * this.cols; } g_countlarge() { return this.g_count(); }
    g_rows() { const self = this; const o = new Range(this.si, this.g); o.m_item = (a) => { const i = Math.round(+argOf(a, 'Index', 0)) - 1; return new Range(self.si, { r1: self.g.r1 + i, c1: self.g.c1, r2: self.g.r1 + i, c2: self.g.c2 }); }; o.g_count = () => self.rows; o.vbEach = () => Array.from({ length: Math.min(self.rows, 1e5) }, (_, i) => new Range(self.si, { r1: self.g.r1 + i, c1: self.g.c1, r2: self.g.r1 + i, c2: self.g.c2 })); return o; }
    g_columns() { const self = this; const o = new Range(this.si, this.g); o.m_item = (a) => { const x = argOf(a, 'Index', 0); const i = typeof x === 'string' ? (parseA1(x.toUpperCase() + '1')?.c ?? 0) - self.g.c1 : Math.round(+x) - 1; return new Range(self.si, { r1: self.g.r1, c1: self.g.c1 + i, r2: self.g.r2, c2: self.g.c1 + i }); }; o.g_count = () => self.cols; o.vbEach = () => Array.from({ length: Math.min(self.cols, 16384) }, (_, i) => new Range(self.si, { r1: self.g.r1, c1: self.g.c1 + i, r2: self.g.r2, c2: self.g.c1 + i })); return o; }
    g_cells() { const self = this; const o = new Range(this.si, this.g); o.m_item = (a) => self.m_item(a); return o; }
    m_cells(a) { if (!a.length) return this.g_cells(); return this.m_item(a); }
    m_range(a) { const x = argOf(a, 'Cell1', 0); const y = argOf(a, 'Cell2', 1); const base = typeof x === 'string' ? resolveRef(0, x) : { si: this.si, g: x.g }; let g = base.g; if (y) { const g2 = typeof y === 'string' ? resolveRef(0, y).g : y.g; g = { r1: Math.min(g.r1, g2.r1), c1: Math.min(g.c1, g2.c1), r2: Math.max(g.r2, g2.r2), c2: Math.max(g.c2, g2.c2) }; } return new Range(this.si, { r1: this.g.r1 + g.r1, c1: this.g.c1 + g.c1, r2: this.g.r1 + g.r2, c2: this.g.c1 + g.c2 }); }
    m_offset(a) { const dr = Math.round(+(argOf(a, 'RowOffset', 0) ?? 0)); const dc = Math.round(+(argOf(a, 'ColumnOffset', 1) ?? 0)); if (this.g.r1 + dr < 0 || this.g.c1 + dc < 0) throw new VbaError('Σφάλμα εφαρμογής ή αντικειμένου', 1004); return new Range(this.si, { r1: this.g.r1 + dr, c1: this.g.c1 + dc, r2: this.g.r2 + dr, c2: this.g.c2 + dc }); }
    m_resize(a) { const h = argOf(a, 'RowSize', 0); const w = argOf(a, 'ColumnSize', 1); return new Range(this.si, { r1: this.g.r1, c1: this.g.c1, r2: this.g.r1 + (h == null ? this.rows : Math.round(+h)) - 1, c2: this.g.c1 + (w == null ? this.cols : Math.round(+w)) - 1 }); }
    m_end(a) {
      const dir = Math.round(+argOf(a, 'Direction', 0)); const has = (r, c) => { const v = wb.getValue(this.si, r, c); return v != null && v !== ''; };
      let r = this.g.r1; let c = this.g.c1; const [dr, dc] = dir === -4162 ? [-1, 0] : dir === -4121 ? [1, 0] : dir === -4159 ? [0, -1] : [0, 1];
      const inb = (rr, cc) => rr >= 0 && cc >= 0 && rr < MAX_ROWS && cc < MAX_COLS; const u = used(this.si);
      const lim = (rr, cc) => (dr > 0 && rr > u.r2) || (dc > 0 && cc > u.c2);
      if (has(r, c) && inb(r + dr, c + dc) && has(r + dr, c + dc)) { while (inb(r + dr, c + dc) && has(r + dr, c + dc)) { r += dr; c += dc; } }
      else { r += dr; c += dc; while (inb(r, c) && !has(r, c) && !lim(r, c)) { r += dr; c += dc; } if (!inb(r, c)) { r -= dr; c -= dc; } if (lim(r, c)) { r = dr > 0 ? MAX_ROWS - 1 : r; c = dc > 0 ? MAX_COLS - 1 : c; } }
      return new Range(this.si, { r1: r, c1: c, r2: r, c2: c });
    }
    g_currentregion() { return new Range(this.si, ctx.currentRegion(this.si, this.g.r1, this.g.c1)); }
    g_entirerow() { return new Range(this.si, { r1: this.g.r1, c1: 0, r2: this.g.r2, c2: MAX_COLS - 1 }); }
    g_entirecolumn() { return new Range(this.si, { r1: 0, c1: this.g.c1, r2: MAX_ROWS - 1, c2: this.g.c2 }); }
    m_address(a) { const ra = argOf(a, 'RowAbsolute', 0) ?? true; const ca = argOf(a, 'ColumnAbsolute', 1) ?? true; const ext = argOf(a, 'External', 3); const one = (r, c) => `${ca ? '$' : ''}${colName(c)}${ra ? '$' : ''}${r + 1}`; const s = one(this.g.r1, this.g.c1) + (this.rows > 1 || this.cols > 1 ? ':' + one(this.g.r2, this.g.c2) : ''); return ext ? `[${ctx.fileName()}]${wb.sheets[this.si].name}!${s}` : s; }
    g_address() { return this.m_address([]); }
    g_worksheet() { return new Worksheet(this.si); } g_parent() { return this.g_worksheet(); }
    m_select() { ctx.select(this.si, this.g); return true; } m_activate() { ctx.select(this.si, this.g); return true; }
    m_clearcontents() { const g = this.clip(); protect(this.si, g); wb.transact(() => { for (const [k, cell] of [...wb.sheets[this.si].cells]) { const r = Math.floor(k / MAX_COLS); const c = k % MAX_COLS; if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) wb.setCell(this.si, r, c, { v: null, f: null, s: cell.s || 0 }); } }); ctx.changed(); }
    m_clear() { const g = this.clip(); protect(this.si, g); wb.transact(() => { for (const [k] of [...wb.sheets[this.si].cells]) { const r = Math.floor(k / MAX_COLS); const c = k % MAX_COLS; if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) wb.setCell(this.si, r, c, { v: null, f: null, s: 0 }); } }); ctx.changed(); }
    m_clearformats() { const g = this.clip(); protectFmt(this.si); for (const [k, cell] of wb.sheets[this.si].cells) { const r = Math.floor(k / MAX_COLS); const c = k % MAX_COLS; if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) cell.s = undefined; } ctx.changed(); }
    m_copy(a) { const dst = argOf(a, 'Destination', 0); if (!dst) { ctx.status('Η αντιγραφή στο πρόχειρο δεν υποστηρίζεται από μακροεντολή· χρησιμοποιήστε Destination.'); return; } const g = this.clip(); const d = dst.g; protect(dst.si, { r1: d.r1, c1: d.c1, r2: d.r1 + (g.r2 - g.r1), c2: d.c1 + (g.c2 - g.c1) }); ctx.copyRange(this.si, g, dst.si, d.r1, d.c1); }
    m_insert(a) { const sh = Math.round(+(argOf(a, 'Shift', 0) ?? -4121)); ctx.shiftCells(this.si, this.g, sh === -4161 ? 'right' : 'down'); }
    m_delete(a) { const sh = Math.round(+(argOf(a, 'Shift', 0) ?? -4162)); ctx.shiftCells(this.si, this.g, sh === -4159 ? 'left' : 'up'); }
    m_autofit() { ctx.autoFit(this.si, this.g); } m_merge() { protectFmt(this.si); ctx.merge(this.si, this.g, true); } m_unmerge() { protectFmt(this.si); ctx.merge(this.si, this.g, false); }
    g_mergecells() { return !!wb.sheets[this.si].merges.some((m) => m.r1 <= this.g.r1 && m.r2 >= this.g.r2 && m.c1 <= this.g.c1 && m.c2 >= this.g.c2); }
    s_mergecells(v) { (v ? this.m_merge : this.m_unmerge).call(this); }
    g_numberformat() { return styleOf(this.si, this.g.r1, this.g.c1).numFmt || 'General'; } s_numberformat(v) { restyle(this.si, this.clip(), { numFmt: String(v) === 'General' ? null : String(v) }); }
    g_numberformatlocal() { return this.g_numberformat(); } s_numberformatlocal(v) { this.s_numberformat(v); }
    g_horizontalalignment() { return ALIGN_OUT[styleOf(this.si, this.g.r1, this.g.c1).align?.h] ?? 1; } s_horizontalalignment(v) { restyle(this.si, this.clip(), { align: { h: ALIGN_IN[String(Math.round(+v))] ?? null } }); }
    g_verticalalignment() { return VALIGN_OUT[styleOf(this.si, this.g.r1, this.g.c1).align?.v] ?? -4107; } s_verticalalignment(v) { restyle(this.si, this.clip(), { align: { v: VALIGN_IN[String(Math.round(+v))] ?? null } }); }
    g_wraptext() { return !!styleOf(this.si, this.g.r1, this.g.c1).align?.wrap; } s_wraptext(v) { restyle(this.si, this.clip(), { align: { wrap: v ? true : null } }); }
    g_indentlevel() { return styleOf(this.si, this.g.r1, this.g.c1).align?.indent || 0; } s_indentlevel(v) { restyle(this.si, this.clip(), { align: { indent: +v || null } }); }
    g_locked() { return styleOf(this.si, this.g.r1, this.g.c1).locked !== false; } s_locked(v) { restyle(this.si, this.clip(), { locked: v ? null : false }); }
    g_font() { return new Font(this); } g_interior() { return new Interior(this); }
    g_borders() { return new Borders(this); } m_borders(a) { const i = argOf(a, 'Index', 0); return i == null ? new Borders(this) : new Border(this, Math.round(+i)); }
    g_columnwidth() { return Math.round(((wb.sheets[this.si].cols.get(this.g.c1)?.w ?? wb.sheets[this.si].props.defColW ?? 64) - 5) / 7 * 100) / 100; }
    s_columnwidth(v) { if (!allowed(wb.sheets[this.si], 'formatColumns')) throw new VbaError('Δεν επιτρέπεται σε προστατευμένο φύλλο.', 1004); for (let c = this.g.c1; c <= Math.min(this.g.c2, this.g.c1 + 16383); c++) ctx.setLine(this.si, 'col', c, { w: Math.round(+v * 7 + 5) }); ctx.changed(true); }
    g_rowheight() { return Math.round((wb.sheets[this.si].rows.get(this.g.r1)?.h ?? wb.sheets[this.si].props.defRowH ?? 20) * 0.75 * 100) / 100; }
    s_rowheight(v) { if (!allowed(wb.sheets[this.si], 'formatRows')) throw new VbaError('Δεν επιτρέπεται σε προστατευμένο φύλλο.', 1004); for (let r = this.g.r1; r <= Math.min(this.g.r2, this.g.r1 + 1e5); r++) ctx.setLine(this.si, 'row', r, { h: Math.round(+v / 0.75) }); ctx.changed(true); }
    g_hidden() { return !!(this.g.c1 === 0 && this.g.c2 === MAX_COLS - 1 ? wb.sheets[this.si].rows.get(this.g.r1)?.hidden : wb.sheets[this.si].cols.get(this.g.c1)?.hidden); }
    s_hidden(v) { const rowsMode = this.g.c1 === 0 && this.g.c2 === MAX_COLS - 1; if (rowsMode) for (let r = this.g.r1; r <= this.g.r2; r++) ctx.setLine(this.si, 'row', r, { hidden: !!v || null }); else for (let c = this.g.c1; c <= this.g.c2; c++) ctx.setLine(this.si, 'col', c, { hidden: !!v || null }); ctx.changed(true); }
    m_sort(a) { const k1 = argOf(a, 'Key1', 0); const o1 = Math.round(+(argOf(a, 'Order1', 1) ?? 1)); const hd = Math.round(+(argOf(a, 'Header', 13) ?? 2)); const keys = []; if (k1) keys.push({ index: k1.g.c1, desc: o1 === 2 }); const k2 = argOf(a, 'Key2', 3); if (k2) keys.push({ index: k2.g.c1, desc: Math.round(+(argOf(a, 'Order2', 5) ?? 1)) === 2 }); if (!allowed(wb.sheets[this.si], 'sort')) throw new VbaError('Δεν επιτρέπεται σε προστατευμένο φύλλο.', 1004); ctx.sort(this.si, this.clip(), keys.length ? keys : [{ index: this.g.c1 }], hd === 1); }
    m_find(a) { const what = String(argOf(a, 'What', 0) ?? '').toLowerCase(); const whole = Math.round(+(argOf(a, 'LookAt', 3) ?? 2)) === 1; const g = this.clip(); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const v = wb.getValue(this.si, r, c); if (v == null) continue; const s = String(isErr(v) ? v.code : v).toLowerCase(); if (whole ? s === what : s.includes(what)) return new Range(this.si, { r1: r, c1: c, r2: r, c2: c }); } return null; }
    m_specialcells(a) { const t = Math.round(+argOf(a, 'Type', 0)); if (t === 11) { const u = used(this.si); return new Range(this.si, { r1: u.r2, c1: u.c2, r2: u.r2, c2: u.c2 }); } throw new VbaError('Δεν βρέθηκαν κελιά.', 1004); }
    m_calculate() { ctx.calculate(); }
    g_name() { return null; }
  }
  class Font extends H {
    constructor(rg) { super('Font', 'name'); this.rg = rg; }
    f() { return styleOf(this.rg.si, this.rg.g.r1, this.rg.g.c1).font || {}; } set(p) { restyle(this.rg.si, this.rg.clip(), { font: p }); }
    g_bold() { return !!this.f().b; } s_bold(v) { this.set({ b: v ? true : null }); }
    g_italic() { return !!this.f().i; } s_italic(v) { this.set({ i: v ? true : null }); }
    g_underline() { return this.f().u ? 2 : -4142; } s_underline(v) { this.set({ u: +v === 2 || v === true ? 'single' : +v === -4119 ? 'double' : null }); }
    g_strikethrough() { return !!this.f().s; } s_strikethrough(v) { this.set({ s: v ? true : null }); }
    g_size() { return this.f().size || 11; } s_size(v) { this.set({ size: +v }); }
    g_name() { return this.f().name || 'Calibri'; } s_name(v) { this.set({ name: String(v) }); }
    g_color() { return hexToBgr(this.f().color || '#000000'); } s_color(v) { this.set({ color: bgrToHex(v) }); }
    g_colorindex() { const i = COLOR_INDEX.indexOf(this.f().color || '#000000'); return i < 0 ? 1 : i; } s_colorindex(v) { this.set({ color: COLOR_INDEX[Math.round(+v)] || null }); }
  }
  class Interior extends H {
    constructor(rg) { super('Interior', 'color'); this.rg = rg; }
    fc() { return styleOf(this.rg.si, this.rg.g.r1, this.rg.g.c1).fill?.color; }
    g_color() { return this.fc() ? hexToBgr(this.fc()) : 16777215; } s_color(v) { restyle(this.rg.si, this.rg.clip(), { fill: { color: bgrToHex(v) } }); }
    g_colorindex() { const c = this.fc(); return c ? Math.max(1, COLOR_INDEX.indexOf(c)) : -4142; } s_colorindex(v) { const n = Math.round(+v); restyle(this.rg.si, this.rg.clip(), { fill: n === -4142 || n === 0 ? null : { color: COLOR_INDEX[n] || null } }); }
    g_pattern() { return this.fc() ? 1 : -4142; } s_pattern(v) { if (Math.round(+v) === -4142) restyle(this.rg.si, this.rg.clip(), { fill: null }); }
  }
  class Border extends H {
    constructor(rg, idx) { super('Border', 'linestyle'); this.rg = rg; this.idx = idx; }
    sides() { return { 7: ['l'], 8: ['t'], 9: ['b'], 10: ['r'] }[this.idx] || ['l', 't', 'b', 'r']; }
    cur() { return styleOf(this.rg.si, this.rg.g.r1, this.rg.g.c1).border?.[this.sides()[0]]; }
    apply(p) { const b = {}; for (const s of this.sides()) b[s] = p; const g = this.rg.clip(); if (this.idx >= 7 && this.idx <= 10) { const edge = { 7: { ...g, c2: g.c1 }, 8: { ...g, r2: g.r1 }, 9: { ...g, r1: g.r2 }, 10: { ...g, c1: g.c2 } }[this.idx]; restyle(this.rg.si, edge, { border: b }); } else restyle(this.rg.si, g, { border: b }); }
    g_linestyle() { return this.cur() ? 1 : -4142; } s_linestyle(v) { const n = String(Math.round(+v)); this.apply(n === '-4142' ? null : { style: LINE[n] || 'thin', color: this.cur()?.color || '#000000' }); }
    g_weight() { return 2; } s_weight(v) { this.apply({ style: WEIGHT[String(Math.round(+v))] || 'thin', color: this.cur()?.color || '#000000' }); }
    g_color() { return hexToBgr(this.cur()?.color || '#000000'); } s_color(v) { this.apply({ style: this.cur()?.style || 'thin', color: bgrToHex(v) }); }
  }
  class Borders extends Border { constructor(rg) { super(rg, 0); this.vbType = 'Borders'; } m_item(a) { return new Border(this.rg, Math.round(+a[0].v)); } }
  class Worksheet extends H {
    constructor(si) { super('Worksheet', 'name'); this.si = si; this.ref = wb.sheets[si]; }
    get idx() { const i = wb.sheets.indexOf(this.ref); if (i < 0) throw new VbaError('Το φύλλο δεν υπάρχει πλέον', 424); return i; }
    key() { return 'ws:' + this.idx; }
    g_name() { return this.ref.name; } s_name(v) { ctx.structure(); ctx.renameSheet(this.idx, String(v)); }
    g_index() { return this.idx + 1; } g_codename() { return this.ref.props.codeName || `Sheet${this.idx + 1}`; }
    m_range(a) { const x = argOf(a, 'Cell1', 0); const y = argOf(a, 'Cell2', 1); const g1 = typeof x === 'string' ? resolveRef(this.idx, x).g : x.g; let g = g1; if (y != null) { const g2 = typeof y === 'string' ? resolveRef(this.idx, y).g : y.g; g = { r1: Math.min(g1.r1, g2.r1), c1: Math.min(g1.c1, g2.c1), r2: Math.max(g1.r2, g2.r2), c2: Math.max(g1.c2, g2.c2) }; } return new Range(this.idx, g); }
    m_cells(a) { const all = new Range(this.idx, { r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }); return a.length ? all.m_item(a) : all; }
    g_cells() { return this.m_cells([]); }
    m_rows(a) { if (!a.length) return new Range(this.idx, { r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }).g_rows(); const x = argOf(a, 'Index', 0); if (typeof x === 'string') { const g = parseRange(x.replace(/\$/g, '')); return new Range(this.idx, g); } const r = Math.round(+x) - 1; return new Range(this.idx, { r1: r, c1: 0, r2: r, c2: MAX_COLS - 1 }); }
    m_columns(a) { if (!a.length) return new Range(this.idx, { r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }).g_columns(); const x = argOf(a, 'Index', 0); if (typeof x === 'string') { const g = parseRange(x.replace(/\$/g, '').toUpperCase().includes(':') ? x.replace(/\$/g, '').toUpperCase() : `${x.toUpperCase()}:${x.toUpperCase()}`); return new Range(this.idx, g); } const c = Math.round(+x) - 1; return new Range(this.idx, { r1: 0, c1: c, r2: MAX_ROWS - 1, c2: c }); }
    g_usedrange() { return new Range(this.idx, used(this.idx)); }
    m_activate() { ctx.setActive(this.idx); } m_select() { ctx.setActive(this.idx); }
    g_visible() { return this.ref.hidden ? 0 : -1; } s_visible(v) { ctx.structure(); this.ref.hidden = !(v === true || +v === -1); ctx.changed(true); }
    m_delete() { ctx.structure(); ctx.deleteSheet(this.idx); }
    m_protect(a) { const pw = argOf(a, 'Password', 0); ctx.protect(this.idx, pw == null ? '' : String(pw)); }
    m_unprotect(a) { const pw = argOf(a, 'Password', 0); ctx.unprotect(this.idx, pw == null ? '' : String(pw)); }
    g_protectcontents() { return !!this.ref.props.protection?.on; }
    m_calculate() { ctx.calculate(); } g_parent() { return book; }
    m_copy() { throw new VbaError('Η αντιγραφή φύλλου από μακροεντολή δεν υποστηρίζεται ακόμα.', 1004); }
  }
  class Sheets extends H {
    constructor() { super('Sheets', null); }
    g_count() { return wb.sheets.length; }
    m_item(a) { return new Worksheet(sheetIdx(a[0].v)); }
    vbEach() { return wb.sheets.map((_, i) => new Worksheet(i)); }
    m_add(a) { ctx.structure(); const after = argOf(a, 'After', 1); const before = argOf(a, 'Before', 0); const at = after ? after.idx + 1 : before ? before.idx : ctx.active(); const si = ctx.addSheet(at); return new Worksheet(si); }
  }
  const sheets = new Sheets();
  class Workbook extends H {
    constructor() { super('Workbook', 'name'); }
    g_name() { return ctx.fileName(); } g_fullname() { return ctx.filePath() || ctx.fileName(); } g_path() { return (ctx.filePath() || '').replace(/[\\/][^\\/]*$/, ''); }
    g_worksheets() { return sheets; } g_sheets() { return sheets; } m_worksheets(a) { return a.length ? sheets.m_item(a) : sheets; } m_sheets(a) { return this.m_worksheets(a); }
    g_activesheet() { return new Worksheet(ctx.active()); }
    m_save() { return ctx.save(); } g_saved() { return !ctx.isDirty(); } s_saved() {}
    m_close() { ctx.status('Το κλείσιμο του βιβλίου από μακροεντολή δεν υποστηρίζεται.'); }
    m_protect(a) { ctx.protectBook(argOf(a, 'Password', 0)); } m_unprotect(a) { ctx.unprotectBook(argOf(a, 'Password', 0)); }
  }
  const book = new Workbook();
  class WorksheetFunction extends H {
    constructor() { super('WorksheetFunction', null); }
    vbGet(n, args) {
      const name = String(n).toUpperCase(); const fn = wb.functions?.get?.(name) || wb.ev.functions.get(name); if (!fn) throw new VbaError(`Η συνάρτηση φύλλου «${n}» δεν υπάρχει`, 438);
      // κάθε όρισμα γίνεται κείμενο τύπου: περιοχές ως αναφορές, πίνακες VBA ως σταθεροί πίνακες
      const parts = (args || []).map((a) => { const v = a.v; if (v instanceof Range) return `'${wb.sheets[v.si].name.replace(/'/g, "''")}'!${v.m_address([])}`; if (v instanceof VbArray) { const d = v.dims; const rows = []; for (let i = d[0].lo; i <= d[0].hi; i++) { const row = []; for (let j = d.length > 1 ? d[1].lo : 0; j <= (d.length > 1 ? d[1].hi : 0); j++) { const x = d.length > 1 ? v.get([i, j]) : v.get([i]); row.push(typeof x === 'number' ? x : typeof x === 'boolean' ? String(x).toUpperCase() : `"${String(x ?? '').replace(/"/g, '""')}"`); } rows.push(row.join(',')); } return `{${rows.join(';')}}`; } if (typeof v === 'number') return String(v); if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; if (v == null) return ''; return `"${String(v).replace(/"/g, '""')}"`; });
      let r; try { r = wb.ev.eval(parse(`${name}(${parts.join(',')})`), { ev: wb.ev, wb, si: ctx.active(), r: 0, c: 0, scope: null }); if (isRef(r)) r = wb.ev.deref(r); if (isArr(r)) r = r.get(0, 0); } catch (e) { throw new VbaError(`Η μέθοδος ${n} της κλάσης WorksheetFunction απέτυχε`, 1004); }
      if (isErr(r)) throw new VbaError(`Η μέθοδος ${n} της κλάσης WorksheetFunction απέτυχε (${r.code})`, 1004);
      return r;
    }
  }
  const wsf = new WorksheetFunction();
  class Application extends H {
    constructor() { super('Application', 'name'); }
    g_name() { return 'Microsoft Excel'; } g_version() { return '16.0'; } g_username() { return ctx.userName(); } s_username() {}
    g_activeworkbook() { return book; } g_thisworkbook() { return book; } g_workbooks() { const o = new H('Workbooks'); o.m_item = () => book; o.g_count = () => 1; o.vbEach = () => [book]; return o; }
    g_activesheet() { return new Worksheet(ctx.active()); } g_worksheets() { return sheets; } g_sheets() { return sheets; } m_worksheets(a) { return a.length ? sheets.m_item(a) : sheets; } m_sheets(a) { return this.m_worksheets(a); }
    g_activecell() { const s = ctx.sel(); return new Range(ctx.active(), { r1: s.r, c1: s.c, r2: s.r, c2: s.c }); }
    g_selection() { const s = ctx.sel(); const g = s.ranges[s.ranges.length - 1]; return new Range(ctx.active(), g); }
    m_range(a) { return new Worksheet(ctx.active()).m_range(a); } m_cells(a) { return new Worksheet(ctx.active()).m_cells(a); } g_cells() { return this.m_cells([]); }
    m_rows(a) { return new Worksheet(ctx.active()).m_rows(a); } m_columns(a) { return new Worksheet(ctx.active()).m_columns(a); }
    g_worksheetfunction() { return wsf; }
    g_screenupdating() { return true; } s_screenupdating() {} g_displayalerts() { return true; } s_displayalerts() {} g_enableevents() { return true; } s_enableevents() {}
    g_cutcopymode() { return false; } s_cutcopymode() {} g_statusbar() { return false; } s_statusbar(v) { if (v !== false) ctx.status(String(v)); }
    g_calculation() { return wb.props.calcMode === 'manual' ? -4135 : -4105; } s_calculation(v) { wb.props.calcMode = Math.round(+v) === -4135 ? 'manual' : undefined; }
    m_calculate() { ctx.calculate(); } m_wait() { return true; } m_ontime() { ctx.status('Το Application.OnTime δεν υποστηρίζεται.'); }
    m_run(a) { return ctx.runMacro(String(a[0].v), a.slice(1).map((x) => x.v)); }
    m_inputbox(a) { return ctx.inputBox(String(argOf(a, 'Prompt', 0) ?? ''), String(argOf(a, 'Title', 1) ?? 'Microsoft Excel'), String(argOf(a, 'Default', 2) ?? '')); }
    m_intersect(a) { let g = a[0].v.g; const si = a[0].v.si; for (const x of a.slice(1)) { const h = x.v.g; g = { r1: Math.max(g.r1, h.r1), c1: Math.max(g.c1, h.c1), r2: Math.min(g.r2, h.r2), c2: Math.min(g.c2, h.c2) }; if (g.r1 > g.r2 || g.c1 > g.c2) return null; } return new Range(si, g); }
  }
  const app = new Application();
  return {
    app, book, sheets,
    /** Καθολικά ονόματα: Application, ActiveSheet, Range, Cells, ThisWorkbook, Sheets("…"), σταθερές xl… */
    global(n, args) {
      const k = lc(n);
      if (k in CONSTS) return CONSTS[k];
      if (k === 'application') return app; if (k === 'thisworkbook' || k === 'activeworkbook') return book;
      if (k === 'me') return book;
      const doc = wb.sheets.findIndex((s, i) => lc(s.props.codeName || `sheet${i + 1}`) === k); if (doc >= 0 && !args?.length) return new Worksheet(doc);
      const m = app['m_' + k]; if (typeof m === 'function') return m.call(app, args || []);
      const g = app['g_' + k]; if (typeof g === 'function') { const v = g.call(app); return args?.length && v?.vbIndex ? v.vbIndex(args.map((a) => a.v)) : v; }
      return NOPE;
    },
  };
}
