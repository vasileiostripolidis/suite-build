// Συναρτήσεις κειμένου.
import { ERR, isErr, isArr, isRef, MISSING, num, int, str, bool, arr, flat, values, scalar, A, row, col, wildcardRe, round } from './util.js';
import { toText, parseNumberText, numberToText, XArray } from '../values.js';
import { format } from '../numfmt.js';

export default function (ev) {
  const d = ev.def.bind(ev);
  const cat = 'text';
  const L = { lift: true, cat };
  const chars = (s) => Array.from(s);
  d('LEN', (ctx, t) => chars(str(ctx, t)).length, { min: 1, max: 1, ...L, alias: ['LENB'] });
  d('LEFT', (ctx, t, n) => { const k = int(ctx, n, 1); if (k < 0) throw ERR.VALUE; return chars(str(ctx, t)).slice(0, k).join(''); }, { min: 1, max: 2, ...L, alias: ['LEFTB'] });
  d('RIGHT', (ctx, t, n) => { const k = int(ctx, n, 1); if (k < 0) throw ERR.VALUE; const c = chars(str(ctx, t)); return k ? c.slice(-k).join('') : ''; }, { min: 1, max: 2, ...L, alias: ['RIGHTB'] });
  d('MID', (ctx, t, s, n) => { const a = int(ctx, s); const k = int(ctx, n); if (a < 1 || k < 0) throw ERR.VALUE; return chars(str(ctx, t)).slice(a - 1, a - 1 + k).join(''); }, { min: 3, max: 3, ...L, alias: ['MIDB'] });
  d('UPPER', (ctx, t) => str(ctx, t).toUpperCase(), { min: 1, max: 1, ...L });
  d('LOWER', (ctx, t) => str(ctx, t).toLowerCase(), { min: 1, max: 1, ...L });
  d('PROPER', (ctx, t) => str(ctx, t).toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (m, a, b) => a + b.toUpperCase()), { min: 1, max: 1, ...L });
  d('TRIM', (ctx, t) => str(ctx, t).replace(/ +/g, ' ').replace(/^ | $/g, ''), { min: 1, max: 1, ...L });
  d('CLEAN', (ctx, t) => str(ctx, t).replace(/[\x00-\x1f]/g, ''), { min: 1, max: 1, ...L });
  d('REPT', (ctx, t, n) => { const k = int(ctx, n); if (k < 0) throw ERR.VALUE; const s = str(ctx, t); if (s.length * k > 32767) throw ERR.VALUE; return s.repeat(k); }, { min: 2, max: 2, ...L });
  d('EXACT', (ctx, a, b) => str(ctx, a) === str(ctx, b), { min: 2, max: 2, ...L });
  d('CHAR', (ctx, n) => { const k = int(ctx, n); if (k < 1 || k > 255) throw ERR.VALUE; return String.fromCharCode(WIN1252[k] || k); }, { min: 1, max: 1, ...L });
  d('CODE', (ctx, t) => { const s = str(ctx, t); if (!s) throw ERR.VALUE; const c = s.charCodeAt(0); const i = WIN1252.indexOf(c); return i > 0 ? i : c > 255 ? 63 : c; }, { min: 1, max: 1, ...L });
  d('UNICHAR', (ctx, n) => { const k = int(ctx, n); if (k < 1 || k > 0x10ffff || (k >= 0xd800 && k <= 0xdfff)) throw ERR.VALUE; return String.fromCodePoint(k); }, { min: 1, max: 1, ...L });
  d('UNICODE', (ctx, t) => { const s = str(ctx, t); if (!s) throw ERR.VALUE; return s.codePointAt(0); }, { min: 1, max: 1, ...L });
  const find = (ctx, f, t, s, ci) => {
    const needle = str(ctx, f); const hay = str(ctx, t); const st = int(ctx, s, 1); const hc = chars(hay);
    if (st < 1 || st > hc.length + 1) throw ERR.VALUE;
    const off = hc.slice(0, st - 1).join('').length;
    let idx;
    if (ci) { if (needle === '') return st; const re = new RegExp(wildcardRe(needle).source.slice(1, -1), 'i'); const m = re.exec(hay.slice(off)); idx = m ? off + m.index : -1; }
    else idx = hay.indexOf(needle, off);
    if (idx < 0) throw ERR.VALUE;
    return chars(hay.slice(0, idx)).length + 1;
  };
  d('FIND', (ctx, f, t, s) => find(ctx, f, t, s, false), { min: 2, max: 3, ...L, alias: ['FINDB'] });
  d('SEARCH', (ctx, f, t, s) => find(ctx, f, t, s, true), { min: 2, max: 3, ...L, alias: ['SEARCHB'] });
  d('REPLACE', (ctx, t, s, n, nt) => { const c = chars(str(ctx, t)); const a = int(ctx, s); const k = int(ctx, n); if (a < 1 || k < 0) throw ERR.VALUE; return c.slice(0, a - 1).join('') + str(ctx, nt) + c.slice(a - 1 + k).join(''); }, { min: 4, max: 4, ...L, alias: ['REPLACEB'] });
  d('SUBSTITUTE', (ctx, t, o, n, i) => {
    const s = str(ctx, t); const old = str(ctx, o); const nw = str(ctx, n); if (!old) return s;
    if (i === undefined || i === MISSING) return s.split(old).join(nw);
    const k = int(ctx, i); if (k < 1) throw ERR.VALUE; let pos = -1; for (let j = 0; j < k; j++) { pos = s.indexOf(old, pos + 1); if (pos < 0) return s; }
    return s.slice(0, pos) + nw + s.slice(pos + old.length);
  }, { min: 3, max: 4, ...L });
  d('CONCATENATE', (ctx, ...a) => { let s = ''; for (const x of a) s += str(ctx, x); if (s.length > 32767) throw ERR.VALUE; return s; }, { min: 1, max: 255, ...L });
  d('CONCAT', (ctx, ...a) => { let s = ''; values(ctx, a, (v) => { if (isErr(v)) throw v; s += v === MISSING ? '' : toText(v); }); if (s.length > 32767) throw ERR.VALUE; return s; }, { min: 1, max: 254, cat });
  d('TEXTJOIN', (ctx, dl, ign, ...a) => {
    const dels = flat(ctx, dl).map((x) => toText(x)); const ig = bool(ctx, ign); const parts = [];
    values(ctx, a, (v) => { if (isErr(v)) throw v; const s = v === MISSING ? '' : toText(v); if (ig && s === '') return; parts.push(s); });
    let out = ''; parts.forEach((p, i) => { out += (i ? dels[(i - 1) % dels.length] : '') + p; });
    if (out.length > 32767) throw ERR.VALUE; return out;
  }, { min: 3, max: 255, cat });
  d('T', (ctx, v) => { const s = scalar(ctx, v); if (isErr(s)) return s; return typeof s === 'string' ? s : ''; }, { min: 1, max: 1, ...L });
  d('VALUE', (ctx, v) => { const s = scalar(ctx, v); if (isErr(s)) return s; if (typeof s === 'number') return s; if (s == null) return 0; if (typeof s === 'boolean') throw ERR.VALUE; const n = parseValue(String(s)); if (n == null) throw ERR.VALUE; return n; }, { min: 1, max: 1, ...L });
  d('NUMBERVALUE', (ctx, t, ds, gs) => {
    let s = str(ctx, t).replace(/\s/g, ''); const dsep = str(ctx, ds, '.')[0] || '.'; const gsep = str(ctx, gs, dsep === ',' ? '.' : ',')[0] || ',';
    if (dsep === gsep) throw ERR.VALUE; if (!s) return 0;
    let pct = 0; while (s.endsWith('%')) { pct++; s = s.slice(0, -1); }
    const di = s.indexOf(dsep); if (di >= 0 && s.slice(di + 1).includes(gsep)) throw ERR.VALUE;
    s = s.split(gsep).join(''); s = s.replace(dsep, '.');
    if (!/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(s)) throw ERR.VALUE;
    return +s / 100 ** pct;
  }, { min: 1, max: 3, ...L });
  d('TEXT', (ctx, v, f) => {
    const x = scalar(ctx, v); if (isErr(x)) return x; const fm = str(ctx, f);
    let val = x; if (typeof x === 'string') { const n = parseNumberText(x); if (n != null) val = n; }
    if (val == null) val = 0;
    return format(val, fm, { width: 255 }).text;
  }, { min: 2, max: 2, ...L });
  d('FIXED', (ctx, v, n, nc) => { const x = num(ctx, v); const k = int(ctx, n, 2); const r = round(x, k); const s = Math.max(0, k).toString(); const fmt = (bool(ctx, nc, false) ? '0' : '#,##0') + (k > 0 ? '.' + '0'.repeat(+s) : ''); return format(r, fmt).text; }, { min: 1, max: 3, ...L });
  d('DOLLAR', (ctx, v, n) => { const x = num(ctx, v); const k = int(ctx, n, 2); const r = round(x, k); const dec = k > 0 ? '.' + '0'.repeat(k) : ''; return format(r, `$#,##0${dec};($#,##0${dec})`).text; }, { min: 1, max: 2, ...L, alias: ['USDOLLAR'] });
  d('ASC', (ctx, t) => str(ctx, t).replace(/[！-～]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0)).replace(/　/g, ' '), { min: 1, max: 1, ...L });
  d('DBCS', (ctx, t) => str(ctx, t).replace(/[!-~]/g, (c) => String.fromCharCode(c.charCodeAt(0) + 0xfee0)).replace(/ /g, '　'), { min: 1, max: 1, ...L, alias: ['JIS'] });
  /* ---------- νεότερες ---------- */
  const textAB = (after) => (ctx, t, dl, inst, mode, mEnd, nf) => {
    const s = str(ctx, t); const ds = flat(ctx, dl).map((x) => toText(x)); let n = int(ctx, inst, 1); const ci = int(ctx, mode, 0) === 1; const me = int(ctx, mEnd, 0) === 1;
    if (n === 0 || Math.abs(n) > s.length + 1 && s.length) { if (nf !== undefined && nf !== MISSING) return ctx.ev.val(nf); throw ERR.VALUE; }
    if (ds.some((x) => x === '')) { return after ? (n > 0 ? s : '') : n > 0 ? '' : s; }
    const H = ci ? s.toLowerCase() : s; const finds = [];
    let i = 0; while (i <= H.length) { let best = -1; let bl = 0; for (const x of ds) { const k = H.indexOf(ci ? x.toLowerCase() : x, i); if (k >= 0 && (best < 0 || k < best)) { best = k; bl = x.length; } } if (best < 0) break; finds.push([best, bl]); i = best + Math.max(1, bl); }
    if (me) { if (n > 0) finds.push([s.length, 0]); else finds.unshift([0, 0]); }
    const pos = n > 0 ? finds[n - 1] : finds[finds.length + n];
    if (!pos) { if (nf !== undefined && nf !== MISSING) return ctx.ev.val(nf); throw ERR.NA; }
    return after ? s.slice(pos[0] + pos[1]) : s.slice(0, pos[0]);
  };
  d('TEXTBEFORE', textAB(false), { min: 2, max: 6, lift: [0], cat });
  d('TEXTAFTER', textAB(true), { min: 2, max: 6, lift: [0], cat });
  d('TEXTSPLIT', (ctx, t, cd, rd, ign, mode, pad) => {
    const s = str(ctx, t); const ci = int(ctx, mode, 0) === 1; const ig = bool(ctx, ign, false); const pv = pad === undefined || pad === MISSING ? ERR.NA : ctx.ev.val(pad);
    const list = (x) => (x === undefined || x === MISSING ? [] : flat(ctx, x).map((y) => toText(y)).filter((y) => y !== ''));
    const cds = list(cd); const rds = list(rd); if (!cds.length && !rds.length) throw ERR.VALUE;
    const split = (str2, dl) => { if (!dl.length) return [str2]; const re = new RegExp(dl.map((x) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|'), ci ? 'gi' : 'g'); let parts = str2.split(re); if (ig) parts = parts.filter((p) => p !== ''); return parts; };
    const rows = split(s, rds).map((r) => split(r, cds)); const C = Math.max(...rows.map((r) => r.length));
    return A(rows.map((r) => { const x = r.slice(); while (x.length < C) x.push(pv); return x; }));
  }, { min: 2, max: 6, cat });
  d('VALUETOTEXT', (ctx, v, f) => { const x = scalar(ctx, v); const strict = int(ctx, f, 0) === 1; if (isErr(x)) return x.code; return strict && typeof x === 'string' ? '"' + x.replace(/"/g, '""') + '"' : toText(x); }, { min: 1, max: 2, ...L });
  d('ARRAYTOTEXT', (ctx, a, f) => { const g = arr(ctx, a); const strict = int(ctx, f, 0) === 1; const tx = (x) => (isErr(x) ? x.code : strict && typeof x === 'string' ? '"' + x.replace(/"/g, '""') + '"' : toText(x)); if (!strict) return g.data.flat().map(tx).join(', '); return '{' + g.data.map((r) => r.map(tx).join(',')).join(';') + '}'; }, { min: 1, max: 2, cat });
  /* ---------- κανονικές εκφράσεις (Excel 365) ---------- */
  const mkRe = (ctx, p, cs, g) => { try { return new RegExp(str(ctx, p), (int(ctx, cs, 0) === 1 ? 'i' : '') + (g ? 'g' : '') + 'u'); } catch { throw ERR.VALUE; } };
  d('REGEXTEST', (ctx, t, p, cs) => mkRe(ctx, p, cs).test(str(ctx, t)), { min: 2, max: 3, lift: [0], cat });
  d('REGEXREPLACE', (ctx, t, p, r, occ, cs) => {
    const s = str(ctx, t); const rep = str(ctx, r).replace(/\$(\d+)/g, '$$$1'); const k = int(ctx, occ, 0); const re = mkRe(ctx, p, cs, true);
    if (k === 0) return s.replace(re, rep);
    const ms = [...s.matchAll(re)]; const m = k > 0 ? ms[k - 1] : ms[ms.length + k]; if (!m) return s;
    return s.slice(0, m.index) + m[0].replace(new RegExp(re.source, re.flags.replace('g', '')), rep) + s.slice(m.index + m[0].length);
  }, { min: 3, max: 5, lift: [0], cat });
  d('REGEXEXTRACT', (ctx, t, p, rm, cs) => {
    const s = str(ctx, t); const mode = int(ctx, rm, 0); const re = mkRe(ctx, p, cs, mode === 1);
    if (mode === 0) { const m = re.exec(s); if (!m) throw ERR.NA; return m[0]; }
    if (mode === 1) { const ms = [...s.matchAll(re)]; if (!ms.length) throw ERR.NA; return col(ms.map((m) => m[0])); }
    const m = re.exec(s); if (!m) throw ERR.NA; if (m.length < 2) throw ERR.NA; return row(m.slice(1).map((x) => x ?? ''));
  }, { min: 2, max: 4, lift: [0], cat });
  d('ENCODEURL', (ctx, t) => encodeURIComponent(str(ctx, t)).replace(/[!'()*]/g, (c) => '%' + c.charCodeAt(0).toString(16).toUpperCase()), { min: 1, max: 1, ...L });
  void isArr; void isRef; void XArray; void numberToText;
}
/** VALUE(): αριθμοί, ποσοστά, νομίσματα, ημερομηνίες/ώρες σε κείμενο. */
export function parseValue(s) {
  const n = parseNumberText(s); if (n != null) return n;
  const t = s.trim();
  let m = /^\((\d[\d,]*(?:\.\d+)?)\)$/.exec(t); if (m) return -+m[1].replace(/,/g, '');
  m = /^(\d{1,2})[-/ ]([A-Za-z]{3,})[-/ ](\d{2,4})$/.exec(t); if (m) { const mi = MON.indexOf(m[2].slice(0, 3).toLowerCase()); if (mi >= 0) { let y = +m[3]; if (y < 100) y += y < 30 ? 2000 : 1900; return dateFrom(y, mi + 1, +m[1]); } }
  m = /^([A-Za-z]{3,})\s+(\d{1,2}),?\s+(\d{4})$/.exec(t); if (m) { const mi = MON.indexOf(m[1].slice(0, 3).toLowerCase()); if (mi >= 0) return dateFrom(+m[3], mi + 1, +m[2]); }
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{2})$/.exec(t); if (m) { let y = +m[3]; y += y < 30 ? 2000 : 1900; return dateFrom(y, +m[1], +m[2]); }
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i.exec(t); if (m) { let h = +m[4]; if (m[7]) { h %= 12; if (/pm/i.test(m[7])) h += 12; } return dateFrom(+m[3], +m[1], +m[2]) + (h * 3600 + +m[5] * 60 + +(m[6] || 0)) / 86400; }
  return null;
}
const MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
import { dateSerial } from '../values.js';
const dateFrom = (y, m, d) => dateSerial(y, m, d);
// CP1252 για CHAR/CODE (128–159)
const WIN1252 = (() => { const a = Array.from({ length: 256 }, (_, i) => i); const hi = [0x20ac, 0x81, 0x201a, 0x192, 0x201e, 0x2026, 0x2020, 0x2021, 0x2c6, 0x2030, 0x160, 0x2039, 0x152, 0x8d, 0x17d, 0x8f, 0x90, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x2dc, 0x2122, 0x161, 0x203a, 0x153, 0x9d, 0x17e, 0x178]; hi.forEach((c, i) => { a[128 + i] = c; }); return a; })();
