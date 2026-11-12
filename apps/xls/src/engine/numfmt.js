// Μορφές αριθμών του Excel: «0.00», «#,##0», «0%», «0.00E+00», «# ?/?», ημερομηνίες/ώρες, [Red], [>100], 4 ενότητες, @.
import { fromSerial, numberToText, isErr } from './values.js';

const LOCALES = {
  en: {
    months: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
    days: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    am: 'AM', pm: 'PM', dec: '.', grp: ',',
  },
  el: {
    months: ['Ιανουάριος', 'Φεβρουάριος', 'Μάρτιος', 'Απρίλιος', 'Μάιος', 'Ιούνιος', 'Ιούλιος', 'Αύγουστος', 'Σεπτέμβριος', 'Οκτώβριος', 'Νοέμβριος', 'Δεκέμβριος'],
    monthsGen: ['Ιανουαρίου', 'Φεβρουαρίου', 'Μαρτίου', 'Απριλίου', 'Μαΐου', 'Ιουνίου', 'Ιουλίου', 'Αυγούστου', 'Σεπτεμβρίου', 'Οκτωβρίου', 'Νοεμβρίου', 'Δεκεμβρίου'],
    monthsShort: ['Ιαν', 'Φεβ', 'Μαρ', 'Απρ', 'Μαΐ', 'Ιουν', 'Ιουλ', 'Αυγ', 'Σεπ', 'Οκτ', 'Νοε', 'Δεκ'],
    days: ['Κυριακή', 'Δευτέρα', 'Τρίτη', 'Τετάρτη', 'Πέμπτη', 'Παρασκευή', 'Σάββατο'],
    daysShort: ['Κυρ', 'Δευ', 'Τρι', 'Τετ', 'Πεμ', 'Παρ', 'Σαβ'],
    am: 'πμ', pm: 'μμ', dec: ',', grp: '.',
  },
};
let current = { locale: 'en', date1904: false };
/** Ρυθμίσεις εμφάνισης (γλώσσα ονομάτων μηνών/ημερών, διαχωριστικά). */
export function setFormatLocale(opts) { current = { ...current, ...opts }; cache.clear(); }
export function getFormatLocale() { return current; }

/** Ενσωματωμένες μορφές του Excel (numFmtId). */
export const BUILTIN = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
  5: '"$"#,##0_);\\("$"#,##0\\)', 6: '"$"#,##0_);[Red]\\("$"#,##0\\)', 7: '"$"#,##0.00_);\\("$"#,##0.00\\)', 8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)', 42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)', 44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
};

const COLORS = { black: '#000000', blue: '#0000FF', cyan: '#00FFFF', green: '#00FF00', magenta: '#FF00FF', red: '#FF0000', white: '#FFFFFF', yellow: '#FFFF00' };
const INDEXED = ['#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF', '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080', '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF', '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF', '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99', '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696', '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333'];

const cache = new Map();
/** Ανάλυση μορφής σε ενότητες (με κρυφή μνήμη). */
export function compile(fmt) {
  if (fmt == null || fmt === '') fmt = 'General';
  let c = cache.get(fmt); if (c) return c;
  c = splitSections(fmt).map(parseSection);
  if (cache.size > 2000) cache.clear();
  cache.set(fmt, c); return c;
}
function splitSections(f) {
  const out = []; let cur = ''; let q = false; let br = 0;
  for (let i = 0; i < f.length; i++) {
    const ch = f[i];
    if (q) { cur += ch; if (ch === '"') q = false; continue; }
    if (ch === '"') { q = true; cur += ch; continue; }
    if (ch === '\\' || ch === '_' || ch === '*') { cur += ch + (f[i + 1] ?? ''); i++; continue; }
    if (ch === '[') br++; else if (ch === ']') br = Math.max(0, br - 1);
    if (ch === ';' && !br) { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur); return out.slice(0, 4);
}
function parseSection(src) {
  const sec = { src, toks: [], color: null, cond: null, date: false, elapsed: false, text: false, general: false, pct: 0, ampm: false, sub: false, fill: null };
  let s = src;
  // ειδικά locale κωδικοποιημένα long date/time
  if (/\[\$-F800\]/i.test(s)) s = 'dddd, mmmm d, yyyy';
  if (/\[\$-F400\]/i.test(s)) s = 'h:mm:ss AM/PM';
  const T = sec.toks;
  const lit = (v) => { const l = T[T.length - 1]; if (l && l.t === 'lit') l.v += v; else T.push({ t: 'lit', v }); };
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]; const rest = s.slice(i); const lo = rest.toLowerCase();
    if (ch === '"') { const j = s.indexOf('"', i + 1); lit(s.slice(i + 1, j < 0 ? s.length : j)); i = j < 0 ? s.length : j; continue; }
    if (ch === '\\') { lit(s[i + 1] ?? ''); i++; continue; }
    if (ch === '_') { lit(' '); i++; continue; }
    if (ch === '*') { sec.fill = s[i + 1]; T.push({ t: 'fill', v: s[i + 1] }); i++; continue; }
    if (ch === '[') {
      const j = s.indexOf(']', i); const inner = s.slice(i + 1, j); i = j;
      const il = inner.toLowerCase();
      if (COLORS[il]) sec.color = COLORS[il];
      else if (/^color\s*\d+$/i.test(inner)) sec.color = INDEXED[(+inner.replace(/\D/g, '') - 1) % INDEXED.length] || null;
      else if (/^(<=|>=|<>|<|>|=)\s*-?[\d.]+(e[+-]?\d+)?$/i.test(inner)) { const m = /^(<=|>=|<>|<|>|=)\s*(.+)$/.exec(inner); sec.cond = { op: m[1], v: +m[2] }; }
      else if (/^(h+|m+|s+)$/i.test(inner)) { T.push({ t: 'el', v: il[0], n: inner.length }); sec.date = true; sec.elapsed = true; }
      else if (inner.startsWith('$')) { const cur = inner.slice(1).split('-')[0]; if (cur) lit(cur); }
      continue;
    }
    if (lo.startsWith('general')) { sec.general = true; T.push({ t: 'gen' }); i += 6; continue; }
    if (lo.startsWith('am/pm')) { T.push({ t: 'ampm', v: rest.slice(0, 5) }); sec.ampm = true; sec.date = true; i += 4; continue; }
    if (lo.startsWith('a/p')) { T.push({ t: 'ap', v: rest.slice(0, 3) }); sec.ampm = true; sec.date = true; i += 2; continue; }
    if (/[ymdhse]/i.test(ch) && !(ch.toLowerCase() === 'e' && /^e[+-]/i.test(rest))) {
      if (ch.toLowerCase() === 'e' && !sec.date && !/[ymdhs]/i.test(s.replace(/"[^"]*"/g, ''))) { lit(ch); continue; }
      let j = i; while (j < s.length && s[j].toLowerCase() === ch.toLowerCase()) j++;
      T.push({ t: 'dt', v: ch.toLowerCase() === 'e' ? 'y' : ch.toLowerCase(), n: ch.toLowerCase() === 'e' ? 4 : j - i }); sec.date = true; i = j - 1; continue;
    }
    if (ch === 'g' || ch === 'G' || ch === 'b' || ch === 'B') { if (/^(b1|b2)/i.test(rest)) { i++; continue; } lit(ch); continue; }
    if (ch === '0' || ch === '#' || ch === '?') { T.push({ t: 'ph', v: ch }); continue; }
    if (ch === '.') { if (sec.date || T.some((t) => t.t === 'dt' && t.v === 's')) { let j = i + 1; while (s[j] === '0') j++; if (j > i + 1) { T.push({ t: 'fs', n: j - i - 1 }); i = j - 1; continue; } } T.push({ t: 'dot' }); continue; }
    if (ch === ',') { T.push({ t: 'comma' }); continue; }
    if (ch === '%') { T.push({ t: 'pct' }); sec.pct++; continue; }
    if ((ch === 'E' || ch === 'e') && /^[eE][+-]/.test(rest)) { T.push({ t: 'exp', sign: rest[1] }); i++; continue; }
    if (ch === '/') { T.push({ t: 'slash' }); continue; }
    if (ch === '@') { T.push({ t: 'at' }); sec.text = true; continue; }
    if (/\d/.test(ch)) { T.push({ t: 'digit', v: ch }); continue; }
    lit(ch);
  }
  // «m» ως λεπτά: μετά από h ή πριν από s
  const dts = T.filter((t) => t.t === 'dt' || t.t === 'el');
  dts.forEach((t, k) => { if (t.t === 'dt' && t.v === 'm' && t.n <= 2) { const prev = dts[k - 1]; const next = dts[k + 1]; if ((prev && (prev.v === 'h')) || (next && next.v === 's')) t.v = 'M'; } });
  if (sec.date) for (const t of T) if (t.t === 'digit') { t.t = 'lit'; }
  return sec;
}

/** Μορφοποίηση τιμής. Επιστρέφει { text, color, align? }. */
export function format(v, fmt, opts = {}) {
  const loc = LOCALES[opts.locale || current.locale] || LOCALES.en;
  if (v == null) return { text: '' };
  if (isErr(v)) return { text: v.code, align: 'center' };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE', align: 'center' };
  const secs = compile(fmt);
  if (typeof v === 'string') {
    const s = secs[3] || (secs.length === 1 && secs[0].text ? secs[0] : null);
    if (!s) return { text: v };
    return { text: renderText(s, v), color: s.color };
  }
  if (!Number.isFinite(v)) return { text: '#NUM!' };
  // επιλογή ενότητας
  let sec; let val = v; let neg = false;
  const hasCond = secs.some((s) => s.cond);
  if (hasCond) {
    const test = (c, x) => { switch (c.op) { case '<': return x < c.v; case '>': return x > c.v; case '<=': return x <= c.v; case '>=': return x >= c.v; case '=': return x === c.v; case '<>': return x !== c.v; } return false; };
    if (secs[0].cond ? test(secs[0].cond, v) : false) sec = secs[0];
    else if (secs[1] && (secs[1].cond ? test(secs[1].cond, v) : !secs[2])) sec = secs[1];
    else sec = secs[2] || secs[1] || secs[0];
    val = Math.abs(v);
    neg = v < 0 && !(sec.cond && (sec.cond.op === '<' || sec.cond.op === '<=') && sec.cond.v <= 0);
  } else if (v < 0 && secs[1]) { sec = secs[1]; val = -v; }
  else if (v === 0 && secs[2]) { sec = secs[2]; }
  else { sec = secs[0]; if (v < 0) { neg = true; val = -v; } }
  if (sec.text && !sec.toks.some((t) => t.t === 'ph' || t.t === 'gen')) return { text: renderText(sec, numberToText(v)), color: sec.color };
  if (sec.general || !sec.toks.length) {
    const g = generalNum(val, opts.width); const pre = []; const post = []; let seen = false;
    for (const t of sec.toks) { if (t.t === 'gen') { seen = true; continue; } if (t.t === 'lit') (seen ? post : pre).push(t.v); }
    return { text: (neg ? '-' : '') + pre.join('') + g + post.join(''), color: sec.color };
  }
  let text;
  if (sec.date) text = renderDate(sec, v, loc, opts);
  else text = renderNumber(sec, val, neg, loc, opts);
  return { text, color: sec.color };
}
function renderText(sec, s) { let out = ''; for (const t of sec.toks) { if (t.t === 'at') out += s; else if (t.t === 'lit') out += t.v; else if (t.t === 'digit') out += t.v; } return out; }

/** «General»: έως 11 χαρακτήρες σε στενά κελιά (ή πλήρες 15 ψηφίων). */
export function generalNum(v, width = 11) {
  let s = numberToText(v);
  if (s.length <= width) return s;
  const a = Math.abs(v);
  if (a >= 1e11 || (a < 1e-9 && a > 0)) { for (let p = Math.max(1, width - 6); p >= 0; p--) { const t = v.toExponential(p).replace(/e([+-])(\d)$/, 'E$10$2').replace('e', 'E'); if (t.length <= width) return t.replace(/\.?0+E/, 'E'); } return v.toExponential(0).toUpperCase(); }
  // λιγότερα δεκαδικά για να χωρέσει
  const intLen = String(Math.trunc(a)).length + (v < 0 ? 1 : 0);
  const dec = Math.max(0, width - intLen - 1);
  return String(+v.toFixed(dec));
}

function renderNumber(sec, v, neg, loc, opts) {
  const T = sec.toks.filter((t) => t.t !== 'fill');
  if (T.some((t) => t.t === 'slash') && T.some((t) => t.t === 'ph')) return (neg ? '-' : '') + renderFraction(T, v);
  for (let i = 0; i < sec.pct; i++) v *= 100;
  const iDot = T.findIndex((t) => t.t === 'dot'); const iExp = T.findIndex((t) => t.t === 'exp');
  const endInt = iDot >= 0 ? iDot : iExp >= 0 ? iExp : T.length;
  let intT = T.slice(0, endInt); const decT = iDot >= 0 ? T.slice(iDot + 1, iExp >= 0 ? iExp : T.length) : []; const expT = iExp >= 0 ? T.slice(iExp + 1) : [];
  // διαχωριστικό χιλιάδων και κλιμάκωση (κόμματα στο τέλος)
  let thousands = false; let scale = 0;
  const phIdx = intT.map((t, i) => (t.t === 'ph' ? i : -1)).filter((i) => i >= 0);
  const lastPh = phIdx.length ? phIdx[phIdx.length - 1] : -1; const firstPh = phIdx.length ? phIdx[0] : -1;
  intT.forEach((t, i) => { if (t.t === 'comma') { if (i > firstPh && i < lastPh && firstPh >= 0) thousands = true; else if (i > lastPh && lastPh >= 0) scale++; else if (firstPh < 0) { /* κόμμα χωρίς ψηφία: κυριολεκτικό */ } } });
  if (iDot < 0 && iExp < 0) { /* κόμματα μετά το τελευταίο ψηφίο */ }
  // κόμματα αμέσως πριν από την υποδιαστολή μετρούν ως κλιμάκωση
  if (iDot >= 0) { let k = endInt - 1; while (k >= 0 && intT[k].t === 'comma') { k--; } }
  intT = intT.map((t, i) => (t.t === 'comma' && !(i > lastPh) && !(i > firstPh && i < lastPh) && firstPh < 0 ? { t: 'lit', v: ',' } : t)).filter((t) => t.t !== 'comma');
  // κόμματα σε δεκαδικό/εκθετικό τμήμα
  { const lp = decT.map((t) => t.t === 'ph').lastIndexOf(true); decT.forEach((t, i) => { if (t.t === 'comma' && i > lp) scale++; }); }
  const decTT = decT.filter((t) => t.t !== 'comma');
  for (let i = 0; i < scale; i++) v /= 1000;
  const nDec = decTT.filter((t) => t.t === 'ph').length;
  let e = 0;
  if (iExp >= 0) {
    const nInt = intT.filter((t) => t.t === 'ph').length || 1;
    if (v !== 0) { e = Math.floor(Math.log10(v)); if (nInt > 1 && intT.some((t) => t.t === 'ph' && t.v === '#')) e = Math.floor(e / nInt) * nInt; else e = e - (nInt - 1); }
    v = v / Math.pow(10, e);
    const rr = roundTo(v, nDec); if (rr >= Math.pow(10, nInt) && intT.every((t) => t.t !== 'ph' || t.v !== '#')) { e += 1; v = v / 10; }
  }
  const fixed = toFixedStr(v, nDec); let [ip, dp = ''] = fixed.split('.');
  if (ip === '0' && !intT.some((t) => t.t === 'ph' && t.v === '0')) ip = '';
  // ακέραιο τμήμα
  const intPh = intT.filter((t) => t.t === 'ph'); const digits = ip.split('');
  const filled = new Array(intPh.length).fill('');
  let di = digits.length - 1;
  for (let k = intPh.length - 1; k >= 0; k--) {
    if (di >= 0) { filled[k] = k === 0 ? digits.slice(0, di + 1).join('') : digits[di]; di = k === 0 ? -1 : di - 1; }
    else filled[k] = intPh[k].v === '0' ? '0' : intPh[k].v === '?' ? ' ' : '';
  }
  if (!intPh.length && ip) filled.push(ip);
  let intOut = '';
  if (thousands) {
    const pre = []; const post = []; let seen = false; let k = 0;
    for (const t of intT) { if (t.t === 'ph') { seen = true; k++; continue; } const s = t.t === 'lit' || t.t === 'digit' ? t.v : t.t === 'pct' ? '%' : ''; (seen && k === intPh.length ? post : seen ? [] : pre).push(s); }
    const raw = filled.join(''); const lead = raw.match(/^ */)[0]; const body = raw.slice(lead.length);
    intOut = pre.join('') + lead + group(body, loc.grp === '.' && opts.locale === 'el' ? '.' : ',') + post.join('');
  } else {
    let k = 0; for (const t of intT) { if (t.t === 'ph') { intOut += filled[k++]; } else if (t.t === 'lit' || t.t === 'digit') intOut += t.v; else if (t.t === 'pct') intOut += '%'; else if (t.t === 'at') intOut += ''; }
  }
  // δεκαδικό τμήμα
  let decOut = '';
  if (iDot >= 0) {
    const dph = decTT.filter((t) => t.t === 'ph'); const dd = dp.padEnd(dph.length, '0').split('');
    for (let k = dph.length - 1; k >= 0; k--) { if (dd[k] === '0') { if (dph[k].v === '#') dd[k] = ''; else if (dph[k].v === '?') dd[k] = ' '; else break; } else break; }
    let k = 0; decOut = '.';
    for (const t of decTT) { if (t.t === 'ph') decOut += dd[k++] ?? ''; else if (t.t === 'lit' || t.t === 'digit') decOut += t.v; else if (t.t === 'pct') decOut += '%'; }
    if (opts.locale === 'el') decOut = ',' + decOut.slice(1);
  }
  // εκθέτης
  let expOut = '';
  if (iExp >= 0) {
    const sign = e < 0 ? '-' : T[iExp].sign === '+' ? '+' : '';
    const eph = expT.filter((t) => t.t === 'ph'); const minD = eph.filter((t) => t.v === '0').length;
    let ds = String(Math.abs(e)).padStart(minD, '0');
    expOut = 'E' + sign; let used = false;
    for (const t of expT) { if (t.t === 'ph') { if (!used) { expOut += ds; used = true; } } else if (t.t === 'lit' || t.t === 'digit') expOut += t.v; else if (t.t === 'pct') expOut += '%'; }
  }
  return (neg && /[1-9]/.test(intOut + decOut) ? '-' : neg ? '-' : '') + intOut + decOut + expOut;
}
function group(s, sep) { if (!/^\d+$/.test(s)) return s; return s.replace(/\B(?=(\d{3})+(?!\d))/g, sep); }
function roundTo(v, n) { const m = Math.pow(10, n); return Math.round(+(v * m).toPrecision(15)) / m; }
function toFixedStr(v, n) {
  if (v >= 1e21) { return BigInt(Math.round(v)).toString() + (n ? '.' + '0'.repeat(n) : ''); }
  const r = roundTo(v, n);
  return r.toFixed(n);
}
function renderFraction(T, v) {
  const iSl = T.findIndex((t) => t.t === 'slash');
  // παρονομαστής: ψηφία (σταθερός) ή placeholders
  const denT = []; let j = iSl + 1; while (j < T.length && (T[j].t === 'ph' || T[j].t === 'digit')) denT.push(T[j++]);
  const after = T.slice(j);
  // αριθμητής: placeholders αμέσως πριν από «/»
  let k = iSl - 1; const numT = []; while (k >= 0 && T[k].t === 'ph') numT.unshift(T[k--]);
  const before = T.slice(0, k + 1);
  const hasInt = before.some((t) => t.t === 'ph');
  let whole = 0; let frac = v;
  if (hasInt) { whole = Math.floor(v); frac = v - whole; }
  let n; let dn;
  if (denT.length && denT.every((t) => t.t === 'digit')) { dn = +denT.map((t) => t.v).join(''); n = Math.round(frac * dn); }
  else { const maxD = Math.pow(10, denT.length) - 1; [n, dn] = approx(frac, maxD); }
  if (hasInt && n === dn) { whole += 1; n = 0; }
  const fill = (ph, s) => { const out = []; let di = s.length - 1; for (let q = ph.length - 1; q >= 0; q--) { if (di >= 0) { out.unshift(q === 0 ? s.slice(0, di + 1) : s[di]); di = q === 0 ? -1 : di - 1; } else out.unshift(ph[q].v === '0' ? '0' : ph[q].v === '?' ? ' ' : ''); } return out.join(''); };
  let pre = ''; const intPh = before.filter((t) => t.t === 'ph');
  if (hasInt) { const ws = whole === 0 && intPh.every((t) => t.v === '#') ? '' : String(whole); let used = false; for (const t of before) { if (t.t === 'ph') { if (!used) { pre += fill(intPh, ws); used = true; } } else if (t.t === 'lit') pre += t.v; } }
  else for (const t of before) if (t.t === 'lit') pre += t.v;
  if (hasInt && n === 0) { const w = fill(numT, '').length + 1 + (denT.length || 1); return (pre.trimEnd() || (intPh.some((t) => t.v === '0') ? '0' : '')) + ' '.repeat(w + (pre.length - pre.trimEnd().length)) + after.map((t) => (t.t === 'lit' ? t.v : '')).join(''); }
  const ns = fill(numT, String(n)); const ds = denT.every((t) => t.t === 'digit') ? String(dn) : String(dn).padEnd(denT.length, ' ');
  return pre + ns + '/' + ds + after.map((t) => (t.t === 'lit' ? t.v : '')).join('');
}
/** Βέλτιστη ρητή προσέγγιση με παρονομαστή ≤ maxD (Stern–Brocot / συνεχή κλάσματα). */
export function approx(x, maxD) {
  if (x === 0) return [0, 1];
  let [a, b, c, d] = [0, 1, 1, 0]; let best = [Math.round(x), 1];
  let y = x;
  for (let i = 0; i < 64; i++) {
    const t = Math.floor(y); const e = t * c + a; const f = t * d + b;
    if (f > maxD) { // ημι-συγκλίνουσα
      const k = Math.floor((maxD - b) / d); const n1 = k * c + a; const d1 = k * d + b;
      if (d1 > 0 && Math.abs(x - n1 / d1) < Math.abs(x - best[0] / best[1])) best = [n1, d1];
      break;
    }
    a = c; b = d; c = e; d = f; best = [c, d];
    if (Math.abs(y - t) < 1e-12) break; y = 1 / (y - t);
  }
  return best;
}

function renderDate(sec, v, loc, opts) {
  if (v < 0 || v > 2958465.9999) return '#'.repeat(10);
  const hasFs = sec.toks.find((t) => t.t === 'fs');
  const rv = hasFs ? v : Math.round(v * 86400) / 86400;
  const p = fromSerial(rv + (opts.date1904 || current.date1904 ? 1462 : 0));
  const T = sec.toks; let out = '';
  const months = loc.months; const short = (i) => (loc.monthsShort ? loc.monthsShort[i] : months[i].slice(0, 3));
  const hasDay = T.some((t) => t.t === 'dt' && t.v === 'd' && t.n <= 2);
  for (let i = 0; i < T.length; i++) {
    const t = T[i];
    switch (t.t) {
      case 'lit': out += t.v; break;
      case 'digit': out += t.v; break;
      case 'dt': {
        const n = t.n;
        if (t.v === 'y') out += n <= 2 ? String(p.y % 100).padStart(2, '0') : String(p.y);
        else if (t.v === 'm') out += n === 1 ? p.m : n === 2 ? String(p.m).padStart(2, '0') : n === 3 ? short(p.m - 1) : n === 5 ? months[p.m - 1][0] : hasDay && loc.monthsGen ? loc.monthsGen[p.m - 1] : months[p.m - 1];
        else if (t.v === 'M') out += n === 1 ? p.mi : String(p.mi).padStart(2, '0');
        else if (t.v === 'd') out += n === 1 ? p.d : n === 2 ? String(p.d).padStart(2, '0') : n === 3 ? (loc.daysShort ? loc.daysShort[p.dow] : loc.days[p.dow].slice(0, 3)) : loc.days[p.dow];
        else if (t.v === 'h') { let h = p.h; if (sec.ampm) { h %= 12; if (h === 0) h = 12; } out += n === 1 ? h : String(h).padStart(2, '0'); }
        else if (t.v === 's') out += n === 1 ? p.s : String(p.s).padStart(2, '0');
        break;
      }
      case 'el': {
        const totalSec = v * 86400; let x;
        if (t.v === 'h') x = Math.floor(totalSec / 3600 + 1e-9); else if (t.v === 'm') x = Math.floor(totalSec / 60 + 1e-9); else x = Math.round(totalSec);
        out += String(x).padStart(t.n, '0'); break;
      }
      case 'fs': { const fsec = (p.ms / 1000).toFixed(t.n).slice(1); out += fsec; break; }
      case 'ampm': out += p.h < 12 ? loc.am : loc.pm; break;
      case 'ap': out += p.h < 12 ? 'A' : 'P'; break;
      case 'ph': out += t.v === '0' ? '0' : ''; break;
      case 'dot': out += '.'; break;
      case 'slash': out += '/'; break;
      case 'comma': out += ','; break;
      case 'pct': out += '%'; break;
      default: break;
    }
  }
  return out;
}

/** Κατηγορία μορφής (για το πλαίσιο «Μορφή κελιών» και την αυτόματη στοίχιση). */
export function formatKind(fmt) {
  const s = compile(fmt)[0];
  if (s.general) return 'general'; if (s.date) return s.toks.some((t) => t.t === 'dt' && 'ymd'.includes(t.v)) ? 'date' : 'time';
  if (s.text && !s.toks.some((t) => t.t === 'ph')) return 'text'; if (s.pct) return 'percent'; if (s.toks.some((t) => t.t === 'exp')) return 'scientific';
  if (s.toks.some((t) => t.t === 'slash')) return 'fraction'; if (/[$€£¥]/.test(fmt)) return 'currency'; return 'number';
}
/** Είναι μορφή ημερομηνίας; */
export const isDateFormat = (fmt) => compile(fmt)[0].date;
