// Πληροφοριακές συναρτήσεις και συναρτήσεις βάσης δεδομένων (D*).
import { ERR, XUnion, XLambda, isErr, isArr, isRef, MISSING, num, int, str, arr, scalar, criterion, mean, sum } from './util.js';
import { colName } from '../address.js';
import { ERR_BY_CODE } from '../values.js';

export default function (ev) {
  const d = ev.def.bind(ev);
  const cat = 'info';
  const L = { lift: true, cat };
  const raw = (ctx, v) => (v === MISSING ? null : isRef(v) ? (v.single ? ctx.ev.cellValue(v.sheet, v.r1, v.c1) : ctx.ev.deref(v)) : v);
  const is = (name, pred) => d(name, (ctx, v) => pred(v === MISSING ? null : v), { min: 1, max: 1, ...L });
  is('ISBLANK', (v) => v == null);
  is('ISERR', (v) => isErr(v) && v !== ERR.NA);
  is('ISERROR', (v) => isErr(v));
  is('ISNA', (v) => v === ERR.NA);
  is('ISLOGICAL', (v) => typeof v === 'boolean');
  is('ISNUMBER', (v) => typeof v === 'number');
  is('ISTEXT', (v) => typeof v === 'string');
  is('ISNONTEXT', (v) => typeof v !== 'string');
  d('ISEVEN', (ctx, v) => Math.trunc(num(ctx, v)) % 2 === 0, { min: 1, max: 1, ...L });
  d('ISODD', (ctx, v) => Math.abs(Math.trunc(num(ctx, v))) % 2 === 1, { min: 1, max: 1, ...L });
  d('ISREF', (ctx, v) => isRef(v) || v instanceof XUnion, { min: 1, max: 1, cat });
  d('ISFORMULA', (ctx, v) => { if (!isRef(v)) throw ERR.VALUE; return ctx.wb.sheets[v.sheet].cell(v.r1, v.c1)?.f != null; }, { min: 1, max: 1, cat });
  d('N', (ctx, v) => { const x = raw(ctx, v); if (isArr(x)) return typeof x.get(0, 0) === 'number' ? x.get(0, 0) : 0; if (isErr(x)) return x; return typeof x === 'number' ? x : x === true ? 1 : 0; }, { min: 1, max: 1, cat });
  d('NA', () => ERR.NA, { cat });
  d('ERROR.TYPE', (ctx, v) => { const x = raw(ctx, v); const codes = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA']; if (!isErr(x)) return ERR.NA; const i = codes.indexOf(x.code); if (i >= 0) return i + 1; return { '#SPILL!': 9, '#CALC!': 14 }[x.code] ?? ERR.NA; }, { min: 1, max: 1, lift: true, cat });
  d('TYPE', (ctx, v) => { const x = v === MISSING ? null : isRef(v) && !v.single ? ctx.ev.deref(v) : raw(ctx, v); if (isArr(x)) return 64; if (x instanceof XLambda) return 128; if (x == null || typeof x === 'number') return 1; if (typeof x === 'string') return 2; if (typeof x === 'boolean') return 4; if (isErr(x)) return 16; return 1; }, { min: 1, max: 1, cat });
  d('SHEET', (ctx, v) => { if (v === undefined || v === MISSING) return ctx.si + 1; if (isRef(v)) return v.sheet + 1; const s = scalar(ctx, v); if (typeof s === 'string') { const i = ctx.wb.sheetIndex(s); if (i < 0) throw ERR.NA; return i + 1; } throw ERR.VALUE; }, { min: 0, max: 1, cat });
  d('SHEETS', (ctx, v) => (v === undefined || v === MISSING ? ctx.wb.sheets.length : isRef(v) ? Math.abs((v.sheetEnd ?? v.sheet) - v.sheet) + 1 : (() => { throw ERR.VALUE; })()), { min: 0, max: 1, cat });
  d('CELL', (ctx, t, ref) => {
    const type = str(ctx, t).toLowerCase(); const r = ref === undefined || ref === MISSING ? { sheet: ctx.si, r1: ctx.r, c1: ctx.c } : ref;
    if (!isRef(r) && r.r1 == null) throw ERR.VALUE;
    const sh = ctx.wb.sheets[r.sheet]; const cell = sh.cell(r.r1, r.c1); const v = ctx.ev.cellValue(r.sheet, r.r1, r.c1);
    switch (type) {
      case 'address': return '$' + colName(r.c1) + '$' + (r.r1 + 1);
      case 'row': return r.r1 + 1; case 'col': return r.c1 + 1;
      case 'contents': return v ?? 0;
      case 'type': return v == null ? 'b' : typeof v === 'string' ? 'l' : 'v';
      case 'filename': return (ctx.wb.props.path || '') ? `${ctx.wb.props.path}[${ctx.wb.props.fileName || ''}]${sh.name}` : '';
      case 'sheetname': return sh.name;
      case 'width': return Math.round((sh.cols.get(r.c1)?.w ?? 64) / 7);
      case 'protect': return ctx.wb.styles[cell?.s || 0]?.locked === false ? 0 : 1;
      case 'format': { const f = ctx.wb.styles[cell?.s || 0]?.numFmt || 'General'; return cellFormatCode(f); }
      case 'prefix': { const al = ctx.wb.styles[cell?.s || 0]?.align?.h; return typeof v !== 'string' ? '' : al === 'right' ? '"' : al === 'center' ? '^' : "'"; }
      case 'color': return 0; case 'parentheses': return 0;
      default: throw ERR.VALUE;
    }
  }, { min: 1, max: 2, cat, volatile: true });
  d('INFO', (ctx, t) => { const k = str(ctx, t).toLowerCase(); switch (k) { case 'numfile': return ctx.wb.sheets.length; case 'recalc': return ctx.wb.props.calcMode === 'manual' ? 'Manual' : 'Automatic'; case 'release': return '16.0'; case 'system': return 'pcdos'; case 'osversion': return 'Windows'; case 'origin': return '$A:$A$1'; case 'directory': return ctx.wb.props.dir || ''; default: throw ERR.VALUE; } }, { min: 1, max: 1, cat, volatile: true });
  d('ERROR', (ctx, code) => ERR_BY_CODE[str(ctx, code)] || ERR.VALUE, { min: 1, max: 1, cat });

  /* ---------- βάση δεδομένων ---------- */
  /** Γραμμές της βάσης που ικανοποιούν τον πίνακα κριτηρίων (γραμμές = OR, στήλες = AND). */
  const dbRows = (ctx, db, field, crit) => {
    const g = arr(ctx, db); const hdr = g.data[0].map((h) => String(h ?? '').toLowerCase());
    let fi = -1;
    if (field !== undefined && field !== MISSING) { const f = scalar(ctx, field); if (typeof f === 'number') fi = Math.trunc(f) - 1; else fi = hdr.indexOf(String(f ?? '').toLowerCase()); if (fi < 0 || fi >= hdr.length) throw ERR.VALUE; }
    const c = arr(ctx, crit); const ch = c.data[0].map((h) => String(h ?? '').toLowerCase());
    const conds = c.data.slice(1).map((r) => r.map((v, j) => (v == null || v === '' ? null : { col: hdr.indexOf(ch[j]), f: criterion(v) })).filter(Boolean));
    if (conds.some((cs) => cs.some((x) => x.col < 0))) { /* στήλη κριτηρίου που δεν υπάρχει: καμία αντιστοίχιση */ }
    const rows = g.data.slice(1).filter((r) => !conds.length || conds.some((cs) => cs.every((x) => x.col >= 0 && x.f(r[x.col]))));
    return { rows, fi };
  };
  const dnums = (ctx, a, b, c) => { const { rows, fi } = dbRows(ctx, a, b, c); return rows.map((r) => r[fi]).filter((v) => typeof v === 'number'); };
  const D = { min: 3, max: 3, cat: 'database' };
  d('DSUM', (ctx, a, b, c) => sum(dnums(ctx, a, b, c)), D);
  d('DAVERAGE', (ctx, a, b, c) => { const l = dnums(ctx, a, b, c); if (!l.length) throw ERR.DIV0; return mean(l); }, D);
  d('DCOUNT', (ctx, a, b, c) => { if (b === MISSING) return dbRows(ctx, a, MISSING, c).rows.filter((r) => r.some((v) => typeof v === 'number')).length; return dnums(ctx, a, b, c).length; }, { ...D, min: 2 });
  d('DCOUNTA', (ctx, a, b, c) => { const { rows, fi } = dbRows(ctx, a, b, c); return fi < 0 ? rows.length : rows.filter((r) => r[fi] != null && r[fi] !== '').length; }, { ...D, min: 2 });
  d('DMAX', (ctx, a, b, c) => { const l = dnums(ctx, a, b, c); return l.length ? Math.max(...l) : 0; }, D);
  d('DMIN', (ctx, a, b, c) => { const l = dnums(ctx, a, b, c); return l.length ? Math.min(...l) : 0; }, D);
  d('DPRODUCT', (ctx, a, b, c) => { const l = dnums(ctx, a, b, c); return l.length ? l.reduce((x, y) => x * y, 1) : 0; }, D);
  d('DGET', (ctx, a, b, c) => { const { rows, fi } = dbRows(ctx, a, b, c); if (!rows.length) throw ERR.VALUE; if (rows.length > 1) throw ERR.NUM; return rows[0][fi]; }, D);
  const vr = (l, s) => { if (l.length < (s ? 2 : 1)) throw ERR.DIV0; const m = mean(l); return sum(l.map((x) => (x - m) ** 2)) / (l.length - (s ? 1 : 0)); };
  d('DVAR', (ctx, a, b, c) => vr(dnums(ctx, a, b, c), true), D);
  d('DVARP', (ctx, a, b, c) => vr(dnums(ctx, a, b, c), false), D);
  d('DSTDEV', (ctx, a, b, c) => Math.sqrt(vr(dnums(ctx, a, b, c), true)), D);
  d('DSTDEVP', (ctx, a, b, c) => Math.sqrt(vr(dnums(ctx, a, b, c), false)), D);
  void int;
}
function cellFormatCode(f) {
  if (f === 'General') return 'G'; if (/^0$/.test(f)) return 'F0'; if (/^#,##0$/.test(f)) return ',0'; if (/^0\.00$/.test(f)) return 'F2'; if (/^#,##0\.00$/.test(f)) return ',2';
  if (/\$/.test(f)) return /\.00/.test(f) ? 'C2' : 'C0'; if (/%/.test(f)) return /\.00/.test(f) ? 'P2' : 'P0'; if (/E\+/i.test(f)) return 'S2';
  if (/d.*m.*y|m.*d.*y/i.test(f)) return 'D1'; if (/d.*m/i.test(f) && !/y/i.test(f)) return 'D2'; if (/m.*y/i.test(f)) return 'D3'; if (/h.*m.*s/i.test(f)) return 'D6'; if (/h.*m/i.test(f)) return 'D9';
  return 'G';
}
