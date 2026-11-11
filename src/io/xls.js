// Ανάγνωση παλιών αρχείων .xls (Excel 97–2003, BIFF8): σύνθετο αρχείο (CFB), εγγραφές, στυλ, τύποι από τα δυαδικά tokens.
// Η εγγραφή .xls δεν υποστηρίζεται: τα αρχεία αποθηκεύονται ως .xlsx (που ανοίγει σε κάθε έκδοση Excel από το 2007).
import { Workbook, safeParse } from '../engine/workbook.js';
import { key, colName, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { ERR_BY_CODE } from '../engine/values.js';
import { BUILTIN } from '../engine/numfmt.js';
import { intern } from '../core/styles.js';
import { offsetRefs } from '../engine/refedit.js';
import { cleanFormula } from './xlsx.js';

/* ======================= Σύνθετο αρχείο (CFB) ======================= */
export function readCFB(buf) {
  const b = buf instanceof Uint8Array ? buf : new Uint8Array(buf); const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const sig = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]; if (!sig.every((x, i) => b[i] === x)) throw new Error('Το αρχείο δεν είναι αρχείο Excel 97–2003 (.xls).');
  const ssz = 1 << dv.getUint16(30, true); const mssz = 1 << dv.getUint16(32, true);
  const nFat = dv.getUint32(44, true); const dirStart = dv.getInt32(48, true); const miniCutoff = dv.getUint32(56, true);
  const miniFatStart = dv.getInt32(60, true); const nMiniFat = dv.getUint32(64, true); let difStart = dv.getInt32(68, true); const nDif = dv.getUint32(72, true);
  const sec = (i) => 512 + i * ssz; // (μέγεθος κεφαλίδας 512 για τομείς 512· για 4096 ο πρώτος τομέας είναι στο 4096)
  const secOff = (i) => (ssz === 4096 ? 4096 + i * 4096 : sec(i));
  const fatSecs = []; for (let i = 0; i < 109 && fatSecs.length < nFat; i++) { const s = dv.getInt32(76 + i * 4, true); if (s >= 0) fatSecs.push(s); }
  for (let k = 0; k < nDif && difStart >= 0; k++) { const o = secOff(difStart); for (let i = 0; i < ssz / 4 - 1 && fatSecs.length < nFat; i++) { const s = dv.getInt32(o + i * 4, true); if (s >= 0) fatSecs.push(s); } difStart = dv.getInt32(o + ssz - 4, true); }
  const fat = new Int32Array(fatSecs.length * (ssz / 4)); fatSecs.forEach((s, j) => { const o = secOff(s); for (let i = 0; i < ssz / 4; i++) fat[j * (ssz / 4) + i] = dv.getInt32(o + i * 4, true); });
  const chain = (start, f) => { const out = []; let s = start; let guard = 0; while (s >= 0 && guard++ < 1e7) { out.push(s); s = f[s]; } return out; };
  const readChain = (start, size) => { const secs = chain(start, fat); const out = new Uint8Array(secs.length * ssz); secs.forEach((s, j) => out.set(b.subarray(secOff(s), secOff(s) + ssz), j * ssz)); return size != null ? out.subarray(0, size) : out; };
  const dirBytes = readChain(dirStart); const ddv = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
  const entries = [];
  for (let o = 0; o + 128 <= dirBytes.length; o += 128) { const nl = ddv.getUint16(o + 64, true); if (!nl) { entries.push(null); continue; } let name = ''; for (let i = 0; i < nl / 2 - 1; i++) name += String.fromCharCode(ddv.getUint16(o + i * 2, true)); entries.push({ name, type: dirBytes[o + 66], start: ddv.getInt32(o + 116, true), size: ddv.getUint32(o + 120, true) }); }
  const root = entries[0]; const ministream = root && root.start >= 0 ? readChain(root.start) : new Uint8Array(0);
  let minifat = new Int32Array(0); if (miniFatStart >= 0 && nMiniFat) { const mf = readChain(miniFatStart); minifat = new Int32Array(mf.buffer.slice(mf.byteOffset, mf.byteOffset + mf.byteLength)); }
  const stream = (name) => {
    const e = entries.find((x) => x && x.type === 2 && x.name.toLowerCase() === name.toLowerCase()); if (!e) return null;
    if (e.size < miniCutoff) { const secs = chain(e.start, minifat); const out = new Uint8Array(secs.length * mssz); secs.forEach((s, j) => out.set(ministream.subarray(s * mssz, s * mssz + mssz), j * mssz)); return out.subarray(0, e.size); }
    return readChain(e.start, e.size);
  };
  return { stream, entries };
}

/* ======================= Βοηθητικά ======================= */
const DEFAULT_PALETTE = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
const ERRS = { 0x00: '#NULL!', 0x07: '#DIV/0!', 0x0f: '#VALUE!', 0x17: '#REF!', 0x1d: '#NAME?', 0x24: '#NUM!', 0x2a: '#N/A', 0x2b: '#GETTING_DATA' };
const BORDER = [null, 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];
function rk(v) { let n; if (v & 2) n = v >> 2; else { const buf = new DataView(new ArrayBuffer(8)); buf.setUint32(4, v & 0xfffffffc, true); buf.setUint32(0, 0, true); n = buf.getFloat64(0, true); } return v & 1 ? n / 100 : n; }

/** Συνάρτηση → όνομα (πίνακας του BIFF8). */
const FTAB = ['COUNT', 'IF', 'ISNA', 'ISERROR', 'SUM', 'AVERAGE', 'MIN', 'MAX', 'ROW', 'COLUMN', 'NA', 'NPV', 'STDEV', 'DOLLAR', 'FIXED', 'SIN', 'COS', 'TAN', 'ATAN', 'PI', 'SQRT', 'EXP', 'LN', 'LOG10', 'ABS', 'INT', 'SIGN', 'ROUND', 'LOOKUP', 'INDEX', 'REPT', 'MID', 'LEN', 'VALUE', 'TRUE', 'FALSE', 'AND', 'OR', 'NOT', 'MOD', 'DCOUNT', 'DSUM', 'DAVERAGE', 'DMIN', 'DMAX', 'DSTDEV', 'VAR', 'DVAR', 'TEXT', 'LINEST', 'TREND', 'LOGEST', 'GROWTH', 'GOTO', 'HALT', 'RETURN', 'PV', 'FV', 'NPER', 'PMT', 'RATE', 'MIRR', 'IRR', 'RAND', 'MATCH', 'DATE', 'TIME', 'DAY', 'MONTH', 'YEAR', 'WEEKDAY', 'HOUR', 'MINUTE', 'SECOND', 'NOW', 'AREAS', 'ROWS', 'COLUMNS', 'OFFSET', 'ABSREF', 'RELREF', 'ARGUMENT', 'SEARCH', 'TRANSPOSE', 'ERROR', 'STEP', 'TYPE', 'ECHO', 'SET.NAME', 'CALLER', 'DEREF', 'WINDOWS', 'SERIES', 'DOCUMENTS', 'ACTIVE.CELL', 'SELECTION', 'RESULT', 'ATAN2', 'ASIN', 'ACOS', 'CHOOSE', 'HLOOKUP', 'VLOOKUP', 'LINKS', 'INPUT', 'ISREF', 'GET.FORMULA', 'GET.NAME', 'SET.VALUE', 'LOG', 'EXEC', 'CHAR', 'LOWER', 'UPPER', 'PROPER', 'LEFT', 'RIGHT', 'EXACT', 'TRIM', 'REPLACE', 'SUBSTITUTE', 'CODE', 'NAMES', 'DIRECTORY', 'FIND', 'CELL', 'ISERR', 'ISTEXT', 'ISNUMBER', 'ISBLANK', 'T', 'N', 'FOPEN', 'FCLOSE', 'FSIZE', 'FREADLN', 'FREAD', 'FWRITELN', 'FWRITE', 'FPOS', 'DATEVALUE', 'TIMEVALUE', 'SLN', 'SYD', 'DDB', 'GET.DEF', 'REFTEXT', 'TEXTREF', 'INDIRECT', 'REGISTER', 'CALL', 'ADD.BAR', 'ADD.MENU', 'ADD.COMMAND', 'ENABLE.COMMAND', 'CHECK.COMMAND', 'RENAME.COMMAND', 'SHOW.BAR', 'DELETE.MENU', 'DELETE.COMMAND', 'GET.CHART.ITEM', 'DIALOG.BOX', 'CLEAN', 'MDETERM', 'MINVERSE', 'MMULT', 'FILES', 'IPMT', 'PPMT', 'COUNTA', 'CANCEL.KEY', 'FOR', 'WHILE', 'BREAK', 'NEXT', 'INITIATE', 'REQUEST', 'POKE', 'EXECUTE', 'TERMINATE', 'RESTART', 'HELP', 'GET.BAR', 'PRODUCT', 'FACT', 'GET.CELL', 'GET.WORKSPACE', 'GET.WINDOW', 'GET.DOCUMENT', 'DPRODUCT', 'ISNONTEXT', 'GET.NOTE', 'NOTE', 'STDEVP', 'VARP', 'DSTDEVP', 'DVARP', 'TRUNC', 'ISLOGICAL', 'DCOUNTA', 'DELETE.BAR', 'UNREGISTER', '', '', 'USDOLLAR', 'FINDB', 'SEARCHB', 'REPLACEB', 'LEFTB', 'RIGHTB', 'MIDB', 'LENB', 'ROUNDUP', 'ROUNDDOWN', 'ASC', 'DBCS', 'RANK', '', '', 'ADDRESS', 'DAYS360', 'TODAY', 'VDB', 'ELSE', 'ELSE.IF', 'END.IF', 'FOR.CELL', 'MEDIAN', 'SUMPRODUCT', 'SINH', 'COSH', 'TANH', 'ASINH', 'ACOSH', 'ATANH', 'DGET', 'CREATE.OBJECT', 'VOLATILE', 'LAST.ERROR', 'CUSTOM.UNDO', 'CUSTOM.REPEAT', 'FORMULA.CONVERT', 'GET.LINK.INFO', 'TEXT.BOX', 'INFO', 'GROUP', 'GET.OBJECT', 'DB', 'PAUSE', '', '', 'RESUME', 'FREQUENCY', 'ADD.TOOLBAR', 'DELETE.TOOLBAR', 'User', 'RESET.TOOLBAR', 'EVALUATE', 'GET.TOOLBAR', 'GET.TOOL', 'SPELLING.CHECK', 'ERROR.TYPE', 'APP.TITLE', 'WINDOW.TITLE', 'SAVE.TOOLBAR', 'ENABLE.TOOL', 'PRESS.TOOL', 'REGISTER.ID', 'GET.WORKBOOK', 'AVEDEV', 'BETADIST', 'GAMMALN', 'BETAINV', 'BINOMDIST', 'CHIDIST', 'CHIINV', 'COMBIN', 'CONFIDENCE', 'CRITBINOM', 'EVEN', 'EXPONDIST', 'FDIST', 'FINV', 'FISHER', 'FISHERINV', 'FLOOR', 'GAMMADIST', 'GAMMAINV', 'CEILING', 'HYPGEOMDIST', 'LOGNORMDIST', 'LOGINV', 'NEGBINOMDIST', 'NORMDIST', 'NORMSDIST', 'NORMINV', 'NORMSINV', 'STANDARDIZE', 'ODD', 'PERMUT', 'POISSON', 'TDIST', 'WEIBULL', 'SUMXMY2', 'SUMX2MY2', 'SUMX2PY2', 'CHITEST', 'CORREL', 'COVAR', 'FORECAST', 'FTEST', 'INTERCEPT', 'PEARSON', 'RSQ', 'STEYX', 'SLOPE', 'TTEST', 'PROB', 'DEVSQ', 'GEOMEAN', 'HARMEAN', 'SUMSQ', 'KURT', 'SKEW', 'ZTEST', 'LARGE', 'SMALL', 'QUARTILE', 'PERCENTILE', 'PERCENTRANK', 'MODE', 'TRIMMEAN', 'TINV', '', 'MOVIE.COMMAND', 'GET.MOVIE', 'CONCATENATE', 'POWER', 'PIVOT.ADD.DATA', 'GET.PIVOT.TABLE', 'GET.PIVOT.FIELD', 'GET.PIVOT.ITEM', 'RADIANS', 'DEGREES', 'SUBTOTAL', 'SUMIF', 'COUNTIF', 'COUNTBLANK', 'SCENARIO.GET', 'OPTIONS.LISTS.GET', 'ISPMT', 'DATEDIF', 'DATESTRING', 'NUMBERSTRING', 'ROMAN', 'OPEN.DIALOG', 'SAVE.DIALOG', 'VIEW.GET', 'GETPIVOTDATA', 'HYPERLINK', 'PHONETIC', 'AVERAGEA', 'MAXA', 'MINA', 'STDEVPA', 'VARPA', 'STDEVA', 'VARA'];
/** Πλήθος ορισμάτων συναρτήσεων με σταθερό πλήθος (tFunc) που δεν προκύπτει από τη μηχανή. */
const FIXED_ARGS = { TRUE: 0, FALSE: 0, NA: 0, PI: 0, RAND: 0, NOW: 0, TODAY: 0, ISREF: 1, AREAS: 1, TRANSPOSE: 1, ROWS: 1, COLUMNS: 1, DATEDIF: 3, ISPMT: 4, COUNTBLANK: 1, ERROR_TYPE: 1 };

/* ======================= Ανάγνωση βιβλίου ======================= */
export function readXLS(bytes) {
  const cfb = readCFB(bytes); const data = cfb.stream('Workbook') || cfb.stream('Book');
  if (!data) throw new Error('Το αρχείο .xls δεν περιέχει βιβλίο εργασίας.');
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const recAt = (o) => ({ type: dv.getUint16(o, true), len: dv.getUint16(o + 2, true), o: o + 4 });
  // έκδοση
  const bof = recAt(0); if (bof.type !== 0x0809 || dv.getUint16(bof.o, true) !== 0x0600) {
    if (cfb.stream('Book')) throw new Error('Το αρχείο είναι πολύ παλιό (Excel 5/95). Άνοιξέ το στο Excel και αποθήκευσέ το ως .xlsx.');
    throw new Error('Μη υποστηριζόμενη έκδοση αρχείου .xls.');
  }
  if (cfb.entries.some((e) => e && /^(EncryptionInfo|EncryptedPackage)$/.test(e.name))) throw new Error('Το αρχείο είναι κρυπτογραφημένο με κωδικό· δεν υποστηρίζεται ακόμα.');
  const wb = new Workbook(); wb.styles = [{}]; wb._styleIndex = null; const warnings = new Set();
  const G = { sst: [], fonts: [], formats: { ...BUILTIN, 14: 'd/m/yyyy', 22: 'd/m/yyyy h:mm' }, xfs: [], palette: DEFAULT_PALETTE.slice(), sheets: [], names: [], externsheet: [], supbooks: [], externnames: [], date1904: false, xfMap: [] };
  // ---- καθολικές εγγραφές (μέχρι το πρώτο EOF) ----
  let o = 0; let filepass = false;
  const continued = (r) => { // δεδομένα εγγραφής + CONTINUE, με τα όρια για τα κείμενα
    const parts = [data.subarray(r.o, r.o + r.len)]; let n = r.o + r.len;
    while (n + 4 <= data.length && dv.getUint16(n, true) === 0x003c) { const len = dv.getUint16(n + 2, true); parts.push(data.subarray(n + 4, n + 4 + len)); n += 4 + len; }
    return parts;
  };
  while (o + 4 <= data.length) {
    const r = recAt(o); const p = r.o;
    switch (r.type) {
      case 0x002f: filepass = true; break;
      case 0x0022: G.date1904 = dv.getUint16(p, true) === 1; break;
      case 0x0085: { const pos = dv.getUint32(p, true); const vis = data[p + 4]; const kind = data[p + 5]; const name = shortStr(data, p + 6).s; G.sheets.push({ pos, vis, kind, name }); break; }
      case 0x00fc: G.sst = readSST(continued(r)); break;
      case 0x0031: G.fonts.push(readFont(data, dv, p)); if (G.fonts.length === 4) G.fonts.push(null); break; // ο δείκτης 4 δεν υπάρχει
      case 0x041e: { const id = dv.getUint16(p, true); if (!(id in BUILTIN) && id !== 14 && id !== 22) G.formats[id] = xlStr(data, p + 2).s; break; } // οι ενσωματωμένες μορφές γράφονται με τις ρυθμίσεις του υπολογιστή· κρατάμε τις δικές μας
      case 0x00e0: G.xfs.push(readXF(data, dv, p)); break;
      case 0x0092: { const n = dv.getUint16(p, true); for (let i = 0; i < n; i++) G.palette[8 + i] = [data[p + 2 + i * 4], data[p + 3 + i * 4], data[p + 4 + i * 4]].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase(); break; }
      case 0x01ae: { const ctab = dv.getUint16(p, true); const cch = dv.getUint16(p + 2, true); G.supbooks.push({ self: cch === 0x0401, addin: cch === 0x3a01, ctab, names: [] }); break; }
      case 0x0023: { const sb = G.supbooks[G.supbooks.length - 1]; if (sb) { const nm = shortStr(data, p + 6).s; sb.names.push(nm); } break; }
      case 0x0017: { const n = dv.getUint16(p, true); for (let i = 0; i < n; i++) G.externsheet.push({ sup: dv.getUint16(p + 2 + i * 6, true), first: dv.getInt16(p + 4 + i * 6, true), last: dv.getInt16(p + 6 + i * 6, true) }); break; }
      case 0x0018: { const raw = data.subarray(p, p + r.len); G.names.push({ raw, name: nameText(raw) }); break; }
      default: break;
    }
    o = r.o + r.len;
    if (r.type === 0x000a) break;
  }
  if (filepass) throw new Error('Το αρχείο .xls είναι προστατευμένο με κωδικό· δεν υποστηρίζεται ακόμα.');
  // ---- στυλ ----
  const color = (i) => (i >= 8 && i < 64 ? '#' + G.palette[i] : i < 8 ? '#' + DEFAULT_PALETTE[i] : null);
  G.xfMap = G.xfs.map((x, i) => {
    const st = {}; const f = G.fonts[x.font];
    if (f) { const ff = {}; if (f.name && f.name !== 'Arial' && f.name !== 'Calibri') ff.name = f.name; if (f.size && f.size !== 10 && f.size !== 11) ff.size = f.size; if (f.b) ff.b = true; if (f.i) ff.i = true; if (f.u) ff.u = f.u; if (f.s) ff.s = true; const c = f.color !== 0x7fff && f.color !== 8 ? color(f.color) : null; if (c && c !== '#000000') ff.color = c; if (Object.keys(ff).length) st.font = ff; }
    const fmt = G.formats[x.fmt]; if (x.fmt && fmt && fmt !== 'General') st.numFmt = fmt;
    const al = {}; const H = [null, 'left', 'center', 'right', 'fill', 'justify', 'center', 'distributed']; if (H[x.h]) al.h = H[x.h]; const V = ['top', 'center', null, 'justify', 'distributed']; if (V[x.v]) al.v = V[x.v]; if (x.wrap) al.wrap = true; if (x.indent) al.indent = x.indent; if (x.rot) al.rotate = x.rot; if (Object.keys(al).length) st.align = al;
    if (x.pattern && x.fg != null) { const c = x.pattern === 1 ? color(x.fg) : color(x.fg) || color(x.bg); if (c) st.fill = { color: c }; }
    const b = {}; for (const k of ['l', 'r', 't', 'b']) if (x.border[k]) b[k] = { style: BORDER[x.border[k]] || 'thin', color: color(x.bcolor[k]) || '#000000' }; if (Object.keys(b).length) st.border = b;
    if (x.locked === false) st.locked = false; if (x.hidden) st.hidden = true;
    if (i === 0) { wb.styles[0] = {}; wb._styleIndex = null; return 0; }
    return Object.keys(st).length ? intern(wb, st) : 0;
  });
  // ---- φύλλα ----
  for (const s of G.sheets) {
    const sh = wb.addSheet(uniq(wb, s.name)); if (s.vis) sh.hidden = true; if (s.vis === 2) sh.props.veryHidden = true;
    if (s.kind !== 0) { warnings.add('Φύλλα γραφημάτων/μακροεντολών δεν υποστηρίζονται· εμφανίζονται κενά.'); continue; }
    readSheet(data, dv, s.pos, sh, wb, G, warnings);
  }
  if (!wb.sheets.length) wb.addSheet('Φύλλο1');
  // ---- ονόματα ----
  G.names.forEach((n, i) => {
    const d = n.raw; const ndv = new DataView(d.buffer, d.byteOffset, d.byteLength);
    const flags = ndv.getUint16(0, true); const cch = d[3]; const cce = ndv.getUint16(4, true); const itab = ndv.getUint16(8, true);
    const hidden = flags & 1; const nameRaw = d.subarray(14); const high = nameRaw[0] & 1; const name = n.name;
    const rgce = nameRaw.subarray(1 + cch * (high ? 2 : 1));
    if (/_FilterDatabase/.test(name) || /^_xlfn\./i.test(name)) return;
    let f; try { f = decodeFormula(rgce.subarray(0, cce), rgce.subarray(cce), 0, 0, G, wb, false); } catch { return; }
    if (!f) return; const local = itab ? itab - 1 : null;
    wb.names.set((local == null ? '' : local + '!') + name.toLowerCase(), { name, formula: f, ast: safeParse(f), sheet: local, comment: '', hidden: !!hidden });
  });
  if (G.date1904) warnings.add('Το αρχείο χρησιμοποιεί το σύστημα ημερομηνιών 1904· οι ημερομηνίες μετατράπηκαν.');
  if (cfb.stream('_VBA_PROJECT_CUR') || cfb.entries.some((e) => e && e.name === '_VBA_PROJECT_CUR')) warnings.add('Το αρχείο περιέχει μακροεντολές VBA· δεν εκτελούνται.');
  wb.reindexAll(); wb.recalcAll();
  return { wb, warnings: [...warnings] };
}
const BUILTIN_NAMES = ['Consolidate_Area', 'Auto_Open', 'Auto_Close', 'Extract', 'Database', 'Criteria', 'Print_Area', 'Print_Titles', 'Recorder', 'Data_Form', 'Auto_Activate', 'Auto_Deactivate', 'Sheet_Title', '_FilterDatabase'];
function nameText(d) { const flags = d[0] | (d[1] << 8); const cch = d[3]; const raw = d.subarray(14); const high = raw[0] & 1; let name = ''; for (let k = 0; k < cch; k++) name += String.fromCharCode(high ? raw[1 + k * 2] | (raw[2 + k * 2] << 8) : raw[1 + k]); if (flags & 0x20) name = '_xlnm.' + (BUILTIN_NAMES[name.charCodeAt(0)] || name); return name; }
function uniq(wb, n) { let name = n || 'Φύλλο'; let i = 2; while (wb.sheetIndex(name) >= 0) name = `${n} (${i++})`; return name; }
/** ShortXLUnicodeString: cch(u8) flags(u8) chars */
function shortStr(d, o) { const cch = d[o]; const hi = d[o + 1] & 1; let s = ''; for (let i = 0; i < cch; i++) s += String.fromCharCode(hi ? d[o + 2 + i * 2] | (d[o + 3 + i * 2] << 8) : d[o + 2 + i]); return { s, len: 2 + cch * (hi ? 2 : 1) }; }
/** XLUnicodeString: cch(u16) flags(u8) [cRun][cbExt] chars */
function xlStr(d, o) { const cch = d[o] | (d[o + 1] << 8); const fl = d[o + 2]; const hi = fl & 1; let p = o + 3; let runs = 0; let ext = 0; if (fl & 8) { runs = d[p] | (d[p + 1] << 8); p += 2; } if (fl & 4) { ext = d[p] | (d[p + 1] << 8) | (d[p + 2] << 16) | (d[p + 3] << 24); p += 4; } let s = ''; for (let i = 0; i < cch; i++) s += String.fromCharCode(hi ? d[p + i * 2] | (d[p + 1 + i * 2] << 8) : d[p + i]); p += cch * (hi ? 2 : 1) + runs * 4 + ext; return { s, len: p - o }; }
/** Πίνακας κοινόχρηστων κειμένων, με κείμενα που συνεχίζονται σε εγγραφές CONTINUE. */
function readSST(parts) {
  let pi = 0; let d = parts[0]; let p = 8; const out = [];
  const total = d[4] | (d[5] << 8) | (d[6] << 16) | (d[7] << 24);
  const next = () => { pi++; d = parts[pi]; p = 0; };
  const byte = () => { if (p >= d.length) next(); return d[p++]; };
  for (let k = 0; k < total; k++) {
    if (p >= d.length) { if (pi + 1 >= parts.length) break; next(); }
    const cch = byte() | (byte() << 8); let fl = byte(); let runs = 0; let ext = 0;
    if (fl & 8) runs = byte() | (byte() << 8);
    if (fl & 4) ext = byte() | (byte() << 8) | (byte() << 16) | (byte() << 24);
    let s = ''; let left = cch;
    while (left > 0) {
      if (p >= d.length) { next(); fl = d[p++]; } // νέα σημαία στην αρχή του CONTINUE
      const hi = fl & 1; const avail = hi ? (d.length - p) >> 1 : d.length - p; const n = Math.min(left, avail);
      for (let i = 0; i < n; i++) s += String.fromCharCode(hi ? d[p + i * 2] | (d[p + 1 + i * 2] << 8) : d[p + i]);
      p += n * (hi ? 2 : 1); left -= n;
    }
    let skip = runs * 4 + ext; while (skip > 0) { if (p >= d.length) next(); const n = Math.min(skip, d.length - p); p += n; skip -= n; }
    out.push(s);
  }
  return out;
}
function readFont(d, dv, p) {
  const h = dv.getUint16(p, true); const grbit = dv.getUint16(p + 2, true); const icv = dv.getUint16(p + 4, true); const bls = dv.getUint16(p + 6, true); const uls = d[p + 10];
  return { size: h / 20, i: !!(grbit & 2), s: !!(grbit & 8), color: icv, b: bls >= 700, u: uls === 1 || uls === 0x21 ? true : uls === 2 || uls === 0x22 ? 'double' : undefined, name: shortStr(d, p + 14).s };
}
function readXF(d, dv, p) {
  const font = dv.getUint16(p, true); const fmt = dv.getUint16(p + 2, true); const prot = dv.getUint16(p + 4, true); const al = d[p + 6]; const rot = d[p + 7]; const ind = d[p + 8];
  const b1 = dv.getUint32(p + 10, true); const b2 = dv.getUint32(p + 14, true); const fill = dv.getUint16(p + 18, true);
  return { font, fmt, locked: !!(prot & 1), hidden: !!(prot & 2), h: al & 7, wrap: !!(al & 8), v: (al >> 4) & 7, rot: rot === 255 ? 0 : rot > 90 ? 90 - rot : rot, indent: ind & 15, border: { l: b1 & 15, r: (b1 >> 4) & 15, t: (b1 >> 8) & 15, b: (b1 >> 12) & 15 }, bcolor: { l: (b1 >> 16) & 127, r: (b1 >> 23) & 127, t: b2 & 127, b: (b2 >> 7) & 127 }, pattern: (b2 >>> 26) & 63, fg: fill & 127, bg: (fill >> 7) & 127 };
}
function readSheet(data, dv, start, sh, wb, G, warnings) {
  let o = start; const shared = new Map(); let pendingString = null; const arrays = []; const pendingShared = []; const colinfo = []; let stdWidth = null; let defW = null;
  const xf = (i) => G.xfMap[i] || 0;
  const put = (r, c, v, s) => { if (r >= MAX_ROWS || c >= MAX_COLS) return; if (typeof v === 'number' && G.date1904 && isDate(wb, s)) v += 1462; const cell = { v, f: null }; if (s) cell.s = s; if (v == null && !s) return; sh.cells.set(key(r, c), cell); };
  let first = true;
  while (o + 4 <= data.length) {
    const type = dv.getUint16(o, true); const len = dv.getUint16(o + 2, true); const p = o + 4; o = p + len;
    if (first) { first = false; if (type !== 0x0809) break; continue; }
    if (type === 0x000a) break; // EOF
    if (pendingString && type !== 0x0207 && type !== 0x04bc && type !== 0x0221) { pendingString = null; }
    switch (type) {
      case 0x0203: put(dv.getUint16(p, true), dv.getUint16(p + 2, true), dv.getFloat64(p + 6, true), xf(dv.getUint16(p + 4, true))); break; // NUMBER
      case 0x027e: put(dv.getUint16(p, true), dv.getUint16(p + 2, true), rk(dv.getInt32(p + 6, true)), xf(dv.getUint16(p + 4, true))); break; // RK
      case 0x00bd: { const r = dv.getUint16(p, true); let c = dv.getUint16(p + 2, true); const n = (len - 6) / 6; for (let i = 0; i < n; i++, c++) put(r, c, rk(dv.getInt32(p + 6 + i * 6, true)), xf(dv.getUint16(p + 4 + i * 6, true))); break; } // MULRK
      case 0x00fd: put(dv.getUint16(p, true), dv.getUint16(p + 2, true), G.sst[dv.getUint32(p + 6, true)] ?? '', xf(dv.getUint16(p + 4, true))); break; // LABELSST
      case 0x0204: put(dv.getUint16(p, true), dv.getUint16(p + 2, true), xlStr(data, p + 6).s, xf(dv.getUint16(p + 4, true))); break; // LABEL
      case 0x0205: { const v = data[p + 6]; const isErr = data[p + 7]; put(dv.getUint16(p, true), dv.getUint16(p + 2, true), isErr ? ERR_BY_CODE[ERRS[v] || '#VALUE!'] : !!v, xf(dv.getUint16(p + 4, true))); break; } // BOOLERR
      case 0x0201: { const s = xf(dv.getUint16(p + 4, true)); if (s) put(dv.getUint16(p, true), dv.getUint16(p + 2, true), null, s); break; } // BLANK
      case 0x00be: { const r = dv.getUint16(p, true); let c = dv.getUint16(p + 2, true); const n = (len - 6) / 2; for (let i = 0; i < n; i++, c++) { const s = xf(dv.getUint16(p + 4 + i * 2, true)); if (s) put(r, c, null, s); } break; } // MULBLANK
      case 0x0006: { // FORMULA
        const r = dv.getUint16(p, true); const c = dv.getUint16(p + 2, true); const s = xf(dv.getUint16(p + 4, true));
        let v; if (dv.getUint16(p + 12, true) === 0xffff) { const t = data[p + 6]; v = t === 0 ? '' : t === 1 ? !!data[p + 8] : t === 2 ? ERR_BY_CODE[ERRS[data[p + 8]] || '#VALUE!'] : ''; if (t === 0) pendingString = { r, c }; } else v = dv.getFloat64(p + 6, true);
        const cce = dv.getUint16(p + 20, true); const rgce = data.subarray(p + 22, p + 22 + cce); const extra = data.subarray(p + 22 + cce, p + len);
        let f = null;
        try {
          if (rgce[0] === 0x01 && cce === 5) { const sr = rgce[1] | (rgce[2] << 8); const sc = rgce[3] | (rgce[4] << 8); const k = sr * 256 + sc; const def = shared.get(k); if (def) f = decodeFormula(def.rgce, def.extra, r, c, G, wb, true); else { pendingShared.push({ r, c, k, s, v }); } }
          else f = decodeFormula(rgce, extra, r, c, G, wb, false);
        } catch (e) { if (globalThis.__xlsDebug) console.log('decode', r, c, e.message, Buffer.from(rgce).toString('hex')); warnings.add('Κάποιοι τύποι δεν αναγνωρίστηκαν· κρατήθηκαν οι τιμές τους.'); f = null; }
        if (typeof v === 'number' && G.date1904 && isDate(wb, s)) v += 1462;
        if (f && /^#[A-Z0-9/]+[!?A]$/.test(f) && !(v && v.code)) { f = null; warnings.add('Κάποιοι τύποι είχαν αποθηκευτεί ως σφάλμα από το πρόγραμμα που έγραψε το αρχείο· κρατήθηκαν οι τιμές τους.'); }
        if (f) { const cell = { v: null, f, s: s || undefined, cached: v }; cell.ast = safeParse(f); if (cell.ast?.code) { cell.f = null; cell.v = v; warnings.add('Κάποιοι τύποι δεν αναγνωρίστηκαν· κρατήθηκαν οι τιμές τους.'); } else if (hasUnknownFn(cell.ast, wb)) { cell.keepCached = true; } sh.cells.set(key(r, c), cell); }
        else if (!(rgce[0] === 0x01 && cce === 5)) put(r, c, v, s);
        break;
      }
      case 0x0207: if (pendingString) { const s = xlStr(data, p).s; const cell = sh.cells.get(key(pendingString.r, pendingString.c)); if (cell) { if (cell.f != null) cell.cached = s; else cell.v = s; } pendingString = null; } break; // STRING
      case 0x04bc: { // SHRFMLA
        const r1 = dv.getUint16(p, true); const c1 = data[p + 4]; const cce = dv.getUint16(p + 8, true);
        // το «κλειδί» είναι το πρώτο κελί που το χρησιμοποιεί (εκεί που δείχνει το ptgExp)
        const k = r1 * 256 + c1;
        shared.set(k, { rgce: data.subarray(p + 10, p + 10 + cce), extra: data.subarray(p + 10 + cce, p + len) });
        for (const ps of pendingShared.splice(0)) { const def = shared.get(ps.k); if (!def) continue; try { const f = decodeFormula(def.rgce, def.extra, ps.r, ps.c, G, wb, true); const cell = { v: null, f, s: ps.s || undefined, cached: ps.v, ast: safeParse(f) }; if (cell.ast?.code) { cell.f = null; cell.v = ps.v; } sh.cells.set(key(ps.r, ps.c), cell); } catch { put(ps.r, ps.c, ps.v, ps.s); } }
        break;
      }
      case 0x0221: { const r1 = dv.getUint16(p, true); const r2 = dv.getUint16(p + 2, true); const c1 = data[p + 4]; const c2 = data[p + 5]; const cce = dv.getUint16(p + 12, true); try { const f = decodeFormula(data.subarray(p + 14, p + 14 + cce), data.subarray(p + 14 + cce, p + len), r1, c1, G, wb, false); arrays.push({ r1, c1, r2, c2, f }); } catch { /* */ } break; } // ARRAY
      case 0x0208: { const r = dv.getUint16(p, true); const h = dv.getUint16(p + 6, true) & 0x7fff; const fl = dv.getUint16(p + 12, true); const o2 = {}; if (fl & 0x20) o2.hidden = true; if ((fl & 0x40) && h !== 300) o2.h = Math.round((h / 20) * (96 / 72)); if (fl & 0x80) { const ix = dv.getUint16(p + 14, true) & 0xfff; if (xf(ix)) o2.s = xf(ix); } if (Object.keys(o2).length) sh.rows.set(r, o2); break; } // ROW
      case 0x007d: colinfo.push({ c1: dv.getUint16(p, true), c2: Math.min(dv.getUint16(p + 2, true), MAX_COLS - 1), px: Math.trunc(((dv.getUint16(p + 4, true) + 18) / 256) * 7), s: xf(dv.getUint16(p + 6, true)), hidden: !!(dv.getUint16(p + 8, true) & 1) }); break; // COLINFO
      case 0x0099: stdWidth = Math.trunc(((dv.getUint16(p, true) + 18) / 256) * 7); break; // STANDARDWIDTH
      case 0x0862: if (len >= 20 && dv.getUint16(p + 12, true) >= 20) { const icv = dv.getUint32(p + 16, true) & 0x7f; if (icv !== 0x7f && icv >= 8) sh.props.tabColor = '#' + G.palette[icv]; } break; // SHEETEXT
      case 0x0055: { const w = dv.getUint16(p, true); defW = w * 7 + 5; break; } // DEFCOLWIDTH (χαρακτήρες + περιθώριο)
      case 0x0225: { const h = dv.getUint16(p + 2, true); if (h && h !== 300 && h !== 255) sh.props.defRowH = Math.round((h / 20) * (96 / 72)); break; } // DEFAULTROWHEIGHT
      case 0x00e5: { const n = dv.getUint16(p, true); for (let i = 0; i < n; i++) { const q = p + 2 + i * 8; sh.merges.push({ r1: dv.getUint16(q, true), r2: dv.getUint16(q + 2, true), c1: dv.getUint16(q + 4, true), c2: dv.getUint16(q + 6, true) }); } break; } // MERGECELLS
      case 0x023e: { const fl = dv.getUint16(p, true); if (!(fl & 2)) sh.props.showGrid = false; if (!(fl & 4)) sh.props.showHead = false; sh._frozen = !!(fl & 8); if (fl & 0x40) sh.props.rtl = true; break; } // WINDOW2
      case 0x0041: { if (sh._frozen) { const x = dv.getUint16(p, true); const y = dv.getUint16(p + 2, true); if (x || y) sh.props.freeze = { r: y, c: x }; } break; } // PANE
      case 0x0012: if (dv.getUint16(p, true)) sh.props.protection = { on: true }; break; // PROTECT
      case 0x01b1: warnings.add('Το αρχείο περιέχει μορφοποίηση υπό όρους· θα υποστηριχθεί στη Φάση 4.'); break;
      case 0x01b2: warnings.add('Το αρχείο περιέχει κανόνες επικύρωσης· θα υποστηριχθούν στη Φάση 5.'); break;
      case 0x001c: warnings.add('Το αρχείο περιέχει σχόλια· δεν εμφανίζονται ακόμα (Φάση 9).'); break;
      case 0x005d: warnings.add('Το αρχείο περιέχει γραφήματα ή εικόνες· δεν εμφανίζονται ακόμα.'); break;
      default: break;
    }
  }
  // παλιοί πίνακες τύπων: τύπος στο πρώτο κελί, τα υπόλοιπα από το χύσιμο
  for (const a of arrays) { const cell = sh.cells.get(key(a.r1, a.c1)); if (cell && a.f) { cell.f = a.f; cell.ast = safeParse(a.f); } for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) if (r !== a.r1 || c !== a.c1) { const x = sh.cells.get(key(r, c)); if (x && x.f != null) { if (x.s) { x.f = null; x.ast = null; x.v = null; } else sh.cells.delete(key(r, c)); } } }
  // στήλες: το πλάτος που καλύπτει τις περισσότερες στήλες θεωρείται προεπιλογή του φύλλου (το LibreOffice γράφει COLINFO ως τη στήλη 256)
  let def = stdWidth ?? defW ?? 64; const count = new Map(); for (const ci of colinfo) count.set(ci.px, (count.get(ci.px) || 0) + ci.c2 - ci.c1 + 1);
  for (const [px, n] of count) if (n > 100 && n > (count.get(def) || 0)) def = px;
  if (def !== 64) sh.props.defColW = def;
  for (const ci of colinfo) { const o2 = {}; if (ci.px !== def) o2.w = ci.px; if (ci.hidden) o2.hidden = true; if (ci.s) o2.s = ci.s; if (!Object.keys(o2).length) continue; for (let c = ci.c1; c <= ci.c2 && c - ci.c1 < 1024; c++) sh.cols.set(c, { ...o2 }); }
  delete sh._frozen;
}
const isDate = (wb, s) => { const f = wb.styles[s]?.numFmt; return !!f && /[dmyhs]/i.test(f.replace(/"[^"]*"|\[[^\]]*\]/g, '')); };
function hasUnknownFn(ast, wb) { let bad = false; const w = (n) => { if (!n || typeof n !== 'object' || bad) return; if (n.t === 'func' && !wb.functions.has(n.name)) bad = true; for (const k of ['a', 'b', 'e', 'fn']) if (n[k]) w(n[k]); for (const x of n.args || []) w(x); for (const x of n.refs || []) w(x); }; w(ast); return bad; }

/* ======================= Τύποι: tokens → κείμενο ======================= */
function sheetQ(n) { return /^[A-Za-z_Ͱ-Ͽ][\w.Ͱ-Ͽ]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`; }
/**
 * rgce: tokens σε αντίστροφη πολωνική σημειογραφία. r,c: το κελί (για σχετικές αναφορές των κοινών τύπων).
 * Επιστρέφει κείμενο τύπου χωρίς «=».
 */
export function decodeFormula(rgce, extra, r, c, G, wb, sharedRel) {
  const d = rgce; const dv = new DataView(d.buffer, d.byteOffset, d.byteLength); let p = 0; const st = []; let ex = 0; const edv = new DataView(extra.buffer, extra.byteOffset, extra.byteLength);
  const ref = (rw, col, relN) => {
    const rowRel = !!(col & 0x8000); const colRel = !!(col & 0x4000); let cc = col & 0x3fff; let rr = rw;
    if (relN) { if (rowRel) rr = r + ((rw << 16) >> 16); if (colRel) cc = c + (((cc & 0xff) << 24) >> 24); rr = ((rr % 65536) + 65536) % 65536; cc = ((cc % 256) + 256) % 256; }
    return (colRel ? '' : '$') + colName(cc) + (rowRel ? '' : '$') + (rr + 1);
  };
  const xti = (i) => { const x = G.externsheet[i]; if (!x) return '#REF'; const sb = G.supbooks[x.sup]; if (sb && !sb.self) return '[ext]'; if (x.first < 0 || x.first >= G.sheets.length) return '#REF'; const a = G.sheets[x.first].name; const b = x.last !== x.first && x.last >= 0 ? G.sheets[x.last]?.name : null; return b ? sheetQ(a + ':' + b).replace(/^'(.*)'$/, "'$1'") : sheetQ(a); };
  const bin = (op) => { const b = st.pop(); const a = st.pop(); st.push(a + op + b); };
  while (p < d.length) {
    const t = d[p++]; const base = t & 0x1f; const cls = t >= 0x20 ? (t & 0x1f) | 0x20 : t;
    if (t < 0x20) {
      switch (t) {
        case 0x01: throw new Error('ptgExp'); case 0x02: throw new Error('ptgTbl');
        case 0x03: bin('+'); break; case 0x04: bin('-'); break; case 0x05: bin('*'); break; case 0x06: bin('/'); break; case 0x07: bin('^'); break; case 0x08: bin('&'); break;
        case 0x09: bin('<'); break; case 0x0a: bin('<='); break; case 0x0b: bin('='); break; case 0x0c: bin('>='); break; case 0x0d: bin('>'); break; case 0x0e: bin('<>'); break;
        case 0x0f: bin(' '); break; case 0x10: bin(','); break; case 0x11: bin(':'); break;
        case 0x12: st.push('+' + st.pop()); break; case 0x13: st.push('-' + st.pop()); break; case 0x14: st.push(st.pop() + '%'); break; case 0x15: st.push('(' + st.pop() + ')'); break;
        case 0x16: st.push(''); break;
        case 0x17: { const s = shortStr(d, p); p += s.len; st.push('"' + s.s.replace(/"/g, '""') + '"'); break; }
        case 0x18: throw new Error('ptgExtend');
        case 0x19: { const g = d[p]; const w = dv.getUint16(p + 1, true); p += 3; if (g & 0x04) p += (w + 1) * 2; if (g & 0x10) st.push('SUM(' + st.pop() + ')'); break; }
        case 0x1c: st.push(ERRS[d[p]] || '#VALUE!'); p++; break;
        case 0x1d: st.push(d[p] ? 'TRUE' : 'FALSE'); p++; break;
        case 0x1e: st.push(String(dv.getUint16(p, true))); p += 2; break;
        case 0x1f: st.push(String(+dv.getFloat64(p, true).toPrecision(15))); p += 8; break;
        default: throw new Error('ptg ' + t);
      }
      continue;
    }
    switch (cls) {
      case 0x20: { p += 7; const cols = extra[ex] + 1; const rows = edv.getUint16(ex + 1, true) + 1; ex += 3; const out = []; for (let i = 0; i < rows; i++) { const row = []; for (let j = 0; j < cols; j++) { const ty = extra[ex++]; if (ty === 1) { row.push(String(+edv.getFloat64(ex, true).toPrecision(15))); ex += 8; } else if (ty === 2) { const s = xlStr(extra, ex); ex += s.len; row.push('"' + s.s.replace(/"/g, '""') + '"'); } else if (ty === 4) { row.push(extra[ex] ? 'TRUE' : 'FALSE'); ex += 8; } else if (ty === 16) { row.push(ERRS[extra[ex]] || '#N/A'); ex += 8; } else { row.push('0'); ex += 8; } } out.push(row.join(',')); } st.push('{' + out.join(';') + '}'); break; }
      case 0x21: { const i = dv.getUint16(p, true); p += 2; const name = FTAB[i] || 'UNKNOWN'; const def = wb.functions.get(name); const n = FIXED_ARGS[name] ?? (def ? def.min : 0); const args = st.splice(st.length - n, n); st.push(name + '(' + args.join(',') + ')'); break; }
      case 0x22: { const n = d[p] & 0x7f; const i = dv.getUint16(p + 1, true) & 0x7fff; p += 3; const args = st.splice(st.length - n, n); if (i === 255) { const fn = args.shift(); st.push(fn + '(' + args.join(',') + ')'); } else st.push((FTAB[i] || 'UNKNOWN') + '(' + args.join(',') + ')'); break; }
      case 0x23: { const i = dv.getUint32(p, true); p += 4; st.push(G.names[i - 1]?.name || '#NAME?'); break; }
      case 0x24: { const rw = dv.getUint16(p, true); const col = dv.getUint16(p + 2, true); p += 4; st.push(ref(rw, col, false)); break; }
      case 0x25: { const r1 = dv.getUint16(p, true); const r2 = dv.getUint16(p + 2, true); const c1 = dv.getUint16(p + 4, true); const c2 = dv.getUint16(p + 6, true); p += 8; st.push(area(r1, r2, c1, c2, false)); break; }
      case 0x26: { p += 6; // ptgMemArea: τα δεδομένα στο extra
        const cnt = edv.getUint16(ex, true); ex += 2 + cnt * 8; break; }
      case 0x27: case 0x28: p += 6; break; // MemErr, MemNoMem
      case 0x29: case 0x2e: case 0x2f: p += 2; break; // MemFunc, MemAreaN, MemNoMemN
      case 0x2a: p += 4; st.push('#REF!'); break; case 0x2b: p += 8; st.push('#REF!'); break;
      case 0x2c: { const rw = dv.getUint16(p, true); const col = dv.getUint16(p + 2, true); p += 4; st.push(ref(rw, col, true)); break; }
      case 0x2d: { const r1 = dv.getUint16(p, true); const r2 = dv.getUint16(p + 2, true); const c1 = dv.getUint16(p + 4, true); const c2 = dv.getUint16(p + 6, true); p += 8; st.push(area(r1, r2, c1, c2, true)); break; }
      case 0x39: { const ix = dv.getUint16(p, true); const ni = dv.getUint32(p + 2, true); p += 6; const x = G.externsheet[ix]; const sb = x && G.supbooks[x.sup]; st.push(sb && sb.addin ? sb.names[ni - 1] || '#NAME?' : sb && sb.self ? G.names[ni - 1]?.name || '#NAME?' : '#REF!'); break; }
      case 0x3a: { const ix = dv.getUint16(p, true); const rw = dv.getUint16(p + 2, true); const col = dv.getUint16(p + 4, true); p += 6; st.push(xti(ix) + '!' + ref(rw, col, sharedRel)); break; }
      case 0x3b: { const ix = dv.getUint16(p, true); const r1 = dv.getUint16(p + 2, true); const r2 = dv.getUint16(p + 4, true); const c1 = dv.getUint16(p + 6, true); const c2 = dv.getUint16(p + 8, true); p += 10; st.push(xti(ix) + '!' + area(r1, r2, c1, c2, sharedRel)); break; }
      case 0x3c: p += 6; st.push('#REF!'); break; case 0x3d: p += 10; st.push('#REF!'); break;
      default: throw new Error('ptg ' + t.toString(16));
    }
  }
  function area(r1, r2, c1, c2, relN) {
    // ολόκληρες στήλες/γραμμές
    if (r1 === 0 && r2 === 0xffff) return colOnly(c1, relN) + ':' + colOnly(c2, relN);
    if ((c1 & 0xff) === 0 && (c2 & 0xff) === 0xff) return rowOnly(r1, c1, relN) + ':' + rowOnly(r2, c2, relN);
    return ref(r1, c1, relN) + ':' + ref(r2, c2, relN);
  }
  function colOnly(col, relN) { const s = ref(0, col | 0x8000, relN); return s.replace(/\d+$/, ''); }
  function rowOnly(rw, col, relN) { const s = ref(rw, (col & 0x8000) | 0x4000, relN); return s.replace(/^\$?[A-Z]+/, ''); }
  if (st.length !== 1) throw new Error('τύπος');
  return cleanFormula(st[0]);
}
export { offsetRefs };
