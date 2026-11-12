// Μηχανή πεδίων τύπου Word: κωδικοί πεδίων (DATE, PAGE, SEQ, REF, =, IF …), ένθετα πεδία {…}, διακόπτες \* \# \@.
// Δεν εκτελεί ποτέ κώδικα· τα MACROBUTTON εμφανίζουν μόνο το κείμενό τους.

/* ---------- Αριθμοί σε λέξεις / λατινικά / γράμματα ---------- */
const UNITS = ['μηδέν', 'ένα', 'δύο', 'τρία', 'τέσσερα', 'πέντε', 'έξι', 'επτά', 'οκτώ', 'εννέα', 'δέκα', 'έντεκα', 'δώδεκα', 'δεκατρία', 'δεκατέσσερα', 'δεκαπέντε', 'δεκαέξι', 'δεκαεπτά', 'δεκαοκτώ', 'δεκαεννέα'];
const TENS = ['', '', 'είκοσι', 'τριάντα', 'σαράντα', 'πενήντα', 'εξήντα', 'εβδομήντα', 'ογδόντα', 'ενενήντα'];
const HUND = ['', 'εκατό', 'διακόσια', 'τριακόσια', 'τετρακόσια', 'πεντακόσια', 'εξακόσια', 'επτακόσια', 'οκτακόσια', 'εννιακόσια'];
export function greekWords(n) {
  n = Math.floor(Math.abs(n));
  if (n < 20) return UNITS[n];
  if (n < 100) return TENS[Math.floor(n / 10)] + (n % 10 ? ' ' + UNITS[n % 10] : '');
  if (n < 1000) { const h = Math.floor(n / 100); return (h === 1 && n % 100 ? 'εκατόν' : HUND[h]) + (n % 100 ? ' ' + greekWords(n % 100) : ''); }
  if (n < 1e6) { const t = Math.floor(n / 1000); return (t === 1 ? 'χίλια' : greekWords(t).replace(/ένα$/, 'ένα').replace(/τρία$/, 'τρεις').replace(/τέσσερα$/, 'τέσσερις') + ' χιλιάδες') + (n % 1000 ? ' ' + greekWords(n % 1000) : ''); }
  const m = Math.floor(n / 1e6); return (m === 1 ? 'ένα εκατομμύριο' : greekWords(m) + ' εκατομμύρια') + (n % 1e6 ? ' ' + greekWords(n % 1e6) : '');
}
const ORD = ['μηδενικός', 'πρώτος', 'δεύτερος', 'τρίτος', 'τέταρτος', 'πέμπτος', 'έκτος', 'έβδομος', 'όγδοος', 'ένατος', 'δέκατος', 'ενδέκατος', 'δωδέκατος'];
export function greekOrdinalWords(n) { return n < ORD.length ? ORD[n] : greekWords(n) + 'ος'; }
export function roman(n) {
  if (n <= 0 || n > 3999) return String(n);
  const t = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
  let s = ''; for (const [v, r] of t) while (n >= v) { s += r; n -= v; } return s;
}
export function alpha(n) { let s = ''; while (n > 0) { n--; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); } return s || 'A'; }

/* ---------- Μορφή ημερομηνίας \@ ---------- */
const MONTHS = Array.from({ length: 12 }, (_, i) => new Date(2000, i, 1).toLocaleDateString('el-GR', { month: 'long' }));
const MONTHS_GEN = Array.from({ length: 12 }, (_, i) => new Date(2000, i, 15).toLocaleDateString('el-GR', { day: 'numeric', month: 'long' }).replace(/^\d+\s*/, ''));
const DAYS = Array.from({ length: 7 }, (_, i) => new Date(2000, 0, 2 + i).toLocaleDateString('el-GR', { weekday: 'long' }));
export function formatDate(d, pic) {
  if (!(d instanceof Date) || isNaN(d)) return '';
  if (!pic) return d.toLocaleDateString('el-GR');
  const hasDay = /d/.test(pic.replace(/dddd|ddd/g, ''));
  let out = ''; let i = 0;
  while (i < pic.length) {
    const c = pic[i];
    if (c === "'") { const j = pic.indexOf("'", i + 1); out += pic.slice(i + 1, j < 0 ? undefined : j); i = j < 0 ? pic.length : j + 1; continue; }
    const run = pic.slice(i).match(/^(dddd|ddd|dd|d|MMMM|MMM|MM|M|yyyy|yy|HH|H|hh|h|mm|m|ss|s|AM\/PM|am\/pm|A\/P|a\/p)/);
    if (!run) { out += c; i++; continue; }
    const t = run[1]; i += t.length;
    const h12 = d.getHours() % 12 || 12;
    switch (t) {
      case 'dddd': out += DAYS[d.getDay()]; break; case 'ddd': out += DAYS[d.getDay()].slice(0, 3); break;
      case 'dd': out += String(d.getDate()).padStart(2, '0'); break; case 'd': out += d.getDate(); break;
      case 'MMMM': out += hasDay ? MONTHS_GEN[d.getMonth()] : MONTHS[d.getMonth()]; break; case 'MMM': out += MONTHS[d.getMonth()].slice(0, 3); break;
      case 'MM': out += String(d.getMonth() + 1).padStart(2, '0'); break; case 'M': out += d.getMonth() + 1; break;
      case 'yyyy': out += d.getFullYear(); break; case 'yy': out += String(d.getFullYear()).slice(-2); break;
      case 'HH': out += String(d.getHours()).padStart(2, '0'); break; case 'H': out += d.getHours(); break;
      case 'hh': out += String(h12).padStart(2, '0'); break; case 'h': out += h12; break;
      case 'mm': out += String(d.getMinutes()).padStart(2, '0'); break; case 'm': out += d.getMinutes(); break;
      case 'ss': out += String(d.getSeconds()).padStart(2, '0'); break; case 's': out += d.getSeconds(); break;
      default: out += d.getHours() < 12 ? (t[0] === 'a' ? 'πμ' : 'ΠΜ') : (t[0] === 'a' ? 'μμ' : 'ΜΜ');
    }
  }
  return out;
}
/** Αριθμός από κείμενο: 1234.5 ή 1.234,5 ή 1234,5. */
export function parseNum(t) {
  const s = String(t).trim().replace(/\s|€|\$|%/g, '');
  if (/^-?\d+(\.\d+)?$/.test(s)) return parseFloat(s);
  return parseFloat(s.replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.'));
}
/** Ημερομηνία από κείμενο (d/M/yyyy, yyyy-MM-dd, κ.λπ.). */
export function parseDateLoose(t) {
  const s = String(t).trim(); let m = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/);
  if (m) { const y = +m[3] < 100 ? 2000 + +m[3] : +m[3]; return new Date(y, +m[2] - 1, +m[1]); }
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/); if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  const d = new Date(s); return isNaN(d) ? null : d;
}
/* ---------- Μορφή αριθμού \# ---------- */
export function formatNumber(v, pic) {
  if (pic == null) return String(Math.round(v * 1e10) / 1e10).replace('.', ',');
  const parts = pic.split(';'); const p = v < 0 && parts[1] ? parts[1] : v === 0 && parts[2] ? parts[2] : parts[0];
  const m = p.match(/[#0][#0.,]*%?/); if (!m) return p;
  const core = m[0]; const pct = core.endsWith('%'); const dec = (core.split('.')[1] || '').replace(/[^#0]/g, '');
  const minDec = (dec.match(/0/g) || []).length; const maxDec = dec.length;
  const val = Math.abs(pct ? v * 100 : v) * (v < 0 && parts[1] ? 1 : Math.sign(v) || 1);
  const s = val.toLocaleString('el-GR', { minimumFractionDigits: minDec, maximumFractionDigits: maxDec, useGrouping: core.split('.')[0].includes(',') });
  return p.replace(core, s + (pct ? '%' : '')).replace(/'([^']*)'/g, '$1');
}
/* ---------- Γενική μορφή \* ---------- */
export function formatGeneral(val, sw) {
  const n = parseFloat(String(val).replace(',', '.'));
  switch (sw) {
    case 'Upper': return String(val).toLocaleUpperCase('el-GR');
    case 'Lower': return String(val).toLocaleLowerCase('el-GR');
    case 'Caps': return String(val).toLocaleLowerCase('el-GR').replace(/(^|\s)(\S)/g, (_, a, b) => a + b.toLocaleUpperCase('el-GR'));
    case 'FirstCap': { const s = String(val); return s.charAt(0).toLocaleUpperCase('el-GR') + s.slice(1); }
    case 'roman': return isNaN(n) ? val : roman(n).toLowerCase();
    case 'ROMAN': return isNaN(n) ? val : roman(n);
    case 'alphabetic': return isNaN(n) ? val : alpha(n).toLowerCase();
    case 'ALPHABETIC': return isNaN(n) ? val : alpha(n);
    case 'Arabic': return isNaN(n) ? val : String(n);
    case 'CardText': return isNaN(n) ? val : greekWords(n);
    case 'OrdText': return isNaN(n) ? val : greekOrdinalWords(n);
    case 'Ordinal': return isNaN(n) ? val : n + 'ος';
    case 'Hex': return isNaN(n) ? val : Math.floor(n).toString(16).toUpperCase();
    case 'DollarText': { if (isNaN(n)) return val; const c = Math.round((n % 1) * 100); return greekWords(n) + ' ευρώ' + (c ? ' και ' + greekWords(c) + ' λεπτά' : ''); }
    default: return val;
  }
}

/* ---------- Ανάλυση κωδικού ---------- */
export function tokenize(code) {
  const toks = []; const re = /"((?:[^"\\]|\\.)*)"|“([^”]*)”|(\\[*#@!]?[A-Za-z]*)|(\S+)/g; let m;
  while ((m = re.exec(code))) toks.push(m[1] != null ? { q: m[1] } : m[2] != null ? { q: m[2] } : m[3] != null ? { sw: m[3] } : { w: m[4] });
  return toks;
}
export function parseField(code) {
  const toks = tokenize(code.trim());
  const name = (toks.shift()?.w || toks[0]?.q || '').toUpperCase();
  const args = []; const sw = {}; const fmt = [];
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.sw) {
      const k = t.sw; const nx = toks[i + 1];
      if (k === '\\*') { if (nx) { fmt.push(nx.w || nx.q); i++; } continue; }
      if (k === '\\#' || k === '\\@') { if (nx) { sw[k] = nx.q ?? nx.w; i++; } continue; }
      if (nx && !nx.sw && /^\\[a-z]$/i.test(k) && ['\\r', '\\s', '\\c', '\\f', '\\l', '\\b', '\\t', '\\d', '\\u', '\\x', '\\y'].includes(k.toLowerCase()) && !(name === 'SEQ' && k.toLowerCase() === '\\c')) { sw[k] = nx.q ?? nx.w; i++; continue; }
      sw[k] = true; continue;
    }
    args.push(t.q ?? t.w);
  }
  return { name, args, sw, fmt };
}
/** Αντικαθιστά τα ένθετα πεδία {…} με τις τιμές τους (από τα εσωτερικά προς τα εξωτερικά). */
export function resolveNested(code, evalFn, depth = 0) {
  if (depth > 8) return code;
  let out = code; let guard = 0;
  while (guard++ < 50) {
    const m = out.match(/\{([^{}]*)\}/); if (!m) break;
    out = out.slice(0, m.index) + evalFn(m[1], depth + 1) + out.slice(m.index + m[0].length);
  }
  return out;
}

/* ---------- Αριθμητικές εκφράσεις (= και IF) ---------- */
export function evalExpr(src, vars = {}) {
  let i = 0; const s = src.replace(/,/g, (c, k) => (/\d,\d/.test(src.slice(k - 1, k + 2)) ? '.' : ';'));
  const ws = () => { while (/\s/.test(s[i])) i++; };
  const num = (v) => (typeof v === 'number' ? v : parseFloat(String(v).replace(/[^\d.\-]/g, '')) || 0);
  function primary() {
    ws();
    if (s[i] === '(') { i++; const v = cmp(); ws(); if (s[i] === ')') i++; return v; }
    if (s[i] === '-') { i++; return -num(primary()); }
    if (s[i] === '+') { i++; return num(primary()); }
    const n = s.slice(i).match(/^\d+(\.\d+)?%?/); if (n) { i += n[0].length; return n[0].endsWith('%') ? parseFloat(n[0]) / 100 : parseFloat(n[0]); }
    const id = s.slice(i).match(/^[A-Za-zΑ-Ωα-ωΆ-ώ_][\wΑ-Ωα-ωΆ-ώ]*(:[A-Za-z]+\d+)?/);
    if (id) {
      i += id[0].length; ws(); const name = id[0].toUpperCase();
      if (s[i] === '(') {
        i++; const list = []; ws();
        while (i < s.length && s[i] !== ')') { list.push(cmpRange()); ws(); if (s[i] === ';') i++; ws(); }
        i++;
        const flat = list.flat().map(num);
        switch (name) {
          case 'SUM': return flat.reduce((a, b) => a + b, 0);
          case 'AVERAGE': return flat.length ? flat.reduce((a, b) => a + b, 0) / flat.length : 0;
          case 'MIN': return Math.min(...flat); case 'MAX': return Math.max(...flat);
          case 'PRODUCT': return flat.reduce((a, b) => a * b, 1); case 'COUNT': return flat.length;
          case 'ABS': return Math.abs(flat[0]); case 'INT': return Math.trunc(flat[0]); case 'SIGN': return Math.sign(flat[0]);
          case 'ROUND': { const p = 10 ** (flat[1] || 0); return Math.round(flat[0] * p) / p; }
          case 'MOD': return flat[0] % flat[1];
          case 'IF': return flat[0] ? flat[1] : flat[2];
          case 'AND': return flat.every(Boolean) ? 1 : 0; case 'OR': return flat.some(Boolean) ? 1 : 0; case 'NOT': return flat[0] ? 0 : 1;
          case 'DEFINED': return 1;
          default: return 0;
        }
      }
      if (name === 'TRUE') return 1; if (name === 'FALSE') return 0;
      const v = vars[name] ?? vars[id[0]]; return Array.isArray(v) ? v.reduce((a, b) => a + num(b), 0) : num(v ?? 0);
    }
    i++; return 0;
  }
  function cmpRange() {
    ws(); const id = s.slice(i).match(/^(ABOVE|BELOW|LEFT|RIGHT|[A-Z]+\d+:[A-Z]+\d+)\b/i);
    if (id) { i += id[0].length; const v = vars[id[0].toUpperCase()]; return Array.isArray(v) ? v : [v ?? 0]; }
    return [cmp()];
  }
  function pow() { let v = primary(); ws(); while (s[i] === '^') { i++; v = num(v) ** num(primary()); ws(); } return v; }
  function term() { let v = pow(); ws(); while (s[i] === '*' || s[i] === '/') { const o = s[i++]; const r = num(pow()); v = o === '*' ? num(v) * r : num(v) / r; ws(); } return v; }
  function sum() { let v = term(); ws(); while (s[i] === '+' || s[i] === '-') { const o = s[i++]; const r = num(term()); v = o === '+' ? num(v) + r : num(v) - r; ws(); } return v; }
  function cmp() {
    let v = sum(); ws();
    const op = s.slice(i).match(/^(<=|>=|<>|=|<|>)/);
    if (op) { i += op[0].length; const r = num(sum()); v = num(v); return { '<=': v <= r, '>=': v >= r, '<>': v !== r, '=': v === r, '<': v < r, '>': v > r }[op[0]] ? 1 : 0; }
    return v;
  }
  const r = cmp(); return typeof r === 'number' ? r : num(r);
}
function compare(a, op, b) {
  const na = parseFloat(String(a).replace(',', '.')); const nb = parseFloat(String(b).replace(',', '.'));
  if (!isNaN(na) && !isNaN(nb) && op !== '=' && op !== '<>') return { '<': na < nb, '>': na > nb, '<=': na <= nb, '>=': na >= nb }[op];
  if (op === '=' || op === '<>') {
    let eq;
    if (!isNaN(na) && !isNaN(nb)) eq = na === nb;
    else { const re = new RegExp('^' + String(b).replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i'); eq = re.test(String(a)); }
    return op === '=' ? eq : !eq;
  }
  return { '<': a < b, '>': a > b, '<=': a <= b, '>=': a >= b }[op];
}

/* ---------- Κατάλογος πεδίων (για τον διάλογο «Πεδίο») ---------- */
export const FIELD_CATALOG = {
  'Ημερομηνία και ώρα': { CREATEDATE: 'Ημερομηνία δημιουργίας του εγγράφου', DATE: 'Η σημερινή ημερομηνία', EDITTIME: 'Συνολικός χρόνος επεξεργασίας (λεπτά)', PRINTDATE: 'Ημερομηνία τελευταίας εκτύπωσης', SAVEDATE: 'Ημερομηνία τελευταίας αποθήκευσης', TIME: 'Η τρέχουσα ώρα' },
  'Πληροφορίες εγγράφου': { AUTHOR: 'Ο συντάκτης', COMMENTS: 'Τα σχόλια (περιγραφή) του εγγράφου', DOCPROPERTY: 'Τιμή ιδιότητας εγγράφου', FILENAME: 'Το όνομα του αρχείου', FILESIZE: 'Το μέγεθος του αρχείου', KEYWORDS: 'Οι λέξεις-κλειδιά', LASTSAVEDBY: 'Ποιος αποθήκευσε τελευταίος', NUMCHARS: 'Αριθμός χαρακτήρων', NUMPAGES: 'Αριθμός σελίδων', NUMWORDS: 'Αριθμός λέξεων', SUBJECT: 'Το θέμα', TEMPLATE: 'Το όνομα του προτύπου', TITLE: 'Ο τίτλος' },
  'Αρίθμηση': { AUTONUM: 'Αυτόματη αρίθμηση παραγράφων', LISTNUM: 'Αρίθμηση μέσα σε παράγραφο', PAGE: 'Ο αριθμός της σελίδας', REVNUM: 'Αριθμός αναθεώρησης (αποθηκεύσεων)', SECTION: 'Ο αριθμός της ενότητας', SECTIONPAGES: 'Σελίδες της ενότητας', SEQ: 'Αρίθμηση ακολουθίας (π.χ. Εικόνα 1, 2, 3)', BARCODE: 'Γραμμωτός κώδικας (παλαιός)' },
  'Σύνδεσμοι και αναφορές': { GOTOBUTTON: 'Κουμπί μετάβασης σε σελιδοδείκτη', HYPERLINK: 'Υπερ-σύνδεση', INCLUDEPICTURE: 'Εικόνα από αρχείο ή διεύθυνση', INCLUDETEXT: 'Κείμενο από άλλο αρχείο', NOTEREF: 'Αριθμός υποσημείωσης σελιδοδείκτη', PAGEREF: 'Σελίδα όπου βρίσκεται ένας σελιδοδείκτης', QUOTE: 'Κείμενο', REF: 'Το κείμενο ενός σελιδοδείκτη', STYLEREF: 'Κείμενο της πλησιέστερης παραγράφου με το στυλ' },
  'Τύποι και συναρτήσεις': { '=': 'Υπολογισμός τύπου (π.χ. =SUM(ABOVE))', ADVANCE: 'Μετατόπιση κειμένου', EQ: 'Απλή εξίσωση', IF: 'Συνθήκη: IF τιμή1 τελεστής τιμή2 "αληθές" "ψευδές"', COMPARE: 'Σύγκριση δύο τιμών (1/0)', SYMBOL: 'Χαρακτήρας με κωδικό', DISPLAYBARCODE: 'Γραμμωτός κώδικας (QR, CODE128, EAN13…)' },
  'Πληροφορίες χρήστη': { USERADDRESS: 'Η διεύθυνση του χρήστη', USERINITIALS: 'Τα αρχικά του χρήστη', USERNAME: 'Το όνομα του χρήστη' },
  'Αυτοματισμός εγγράφου': { DOCVARIABLE: 'Μεταβλητή εγγράφου', MACROBUTTON: 'Κουμπί μακροεντολής (δεν εκτελείται ποτέ)', PRINT: 'Εντολή εκτυπωτή (αγνοείται)' },
  'Συγχώνευση αλληλογραφίας': { MERGEFIELD: 'Πεδίο συγχώνευσης', MERGEREC: 'Αριθμός εγγραφής', NEXT: 'Επόμενη εγγραφή', ASK: 'Ερώτηση (εμφανίζει την προεπιλογή)', FILLIN: 'Συμπλήρωση (εμφανίζει την προεπιλογή)', SET: 'Ορισμός σελιδοδείκτη' },
};
export const LEGACY_KIND = { date: 'DATE \\@ "d MMMM yyyy"', time: 'TIME \\@ "HH:mm"', filename: 'FILENAME', numpages: 'NUMPAGES', numwords: 'NUMWORDS', author: 'AUTHOR', title: 'TITLE', subject: 'SUBJECT', user: 'USERNAME', page: 'PAGE' };

/**
 * Υπολογίζει ένα πεδίο. ctx: { doc info, seq counters, bookmarks, pageAt(pos), pos, tableVars(pos), barcode(type,data) }.
 * Επιστρέφει string ή {html} (για εικόνες/γραμμωτούς κώδικες).
 */
export function evaluateField(code, ctx, depth = 0) {
  const flat = resolveNested(code, (inner, d) => { const r = evaluateField(inner, ctx, d); return typeof r === 'string' ? r : r.text || ''; }, depth);
  const f = parseField(flat);
  let v = compute(f, ctx);
  if (v && typeof v === 'object') return v;
  v = v == null ? '' : v;
  if (f.name === 'MERGEFIELD' && f.sw['\\@'] && v) { const dd = parseDateLoose(v); if (dd) v = formatDate(dd, f.sw['\\@']); }
  if (f.sw['\\#'] != null) { const n = typeof v === 'number' ? v : parseNum(v); if (!isNaN(n)) v = formatNumber(n, f.sw['\\#']); }
  if (typeof v === 'number') v = formatNumber(v);
  for (const s of f.fmt) v = formatGeneral(v, s);
  return String(v);
}
function compute(f, c) {
  const a0 = f.args[0]; const pic = f.sw['\\@'];
  const d = (x) => (x ? formatDate(new Date(x), pic || 'd/M/yyyy') : '');
  switch (f.name) {
    case 'DATE': return formatDate(new Date(), pic || 'd/M/yyyy');
    case 'TIME': return formatDate(new Date(), pic || 'HH:mm');
    case 'CREATEDATE': return d(c.props.created || c.created);
    case 'SAVEDATE': return d(c.props.modified || c.saved);
    case 'PRINTDATE': return c.printed ? d(c.printed) : formatDate(new Date(0), pic || 'd/M/yyyy').replace(/.*/, '0/0/0000');
    case 'EDITTIME': return Math.round((c.editMinutes || 0));
    case 'AUTHOR': return c.props.author || c.user || '';
    case 'LASTSAVEDBY': return c.props.lastModifiedBy || c.user || '';
    case 'TITLE': return c.props.title || c.title || '';
    case 'SUBJECT': return c.props.subject || '';
    case 'KEYWORDS': return c.props.keywords || '';
    case 'COMMENTS': return c.props.description || c.props.comments || '';
    case 'TEMPLATE': return c.template || 'Normal.dotm';
    case 'FILENAME': return f.sw['\\p'] ? (c.path || c.filename) : c.filename;
    case 'FILESIZE': { const b = c.filesize || 0; return f.sw['\\k'] ? Math.round(b / 1024) : f.sw['\\m'] ? Math.round(b / 1048576) : b; }
    case 'NUMPAGES': return c.numpages;
    case 'NUMWORDS': return c.numwords;
    case 'NUMCHARS': return c.numchars;
    case 'DOCPROPERTY': { const k = (a0 || '').toLowerCase(); const map = { title: 'title', subject: 'subject', author: 'author', keywords: 'keywords', comments: 'description', category: 'category', company: 'company', manager: 'manager', status: 'status' }; return c.props[map[k] || a0] ?? c.custom?.[a0] ?? ({ pages: c.numpages, words: c.numwords, characters: c.numchars }[k] ?? ''); }
    case 'DOCVARIABLE': return c.vars?.[a0] ?? '';
    case 'USERNAME': return a0 ?? c.user ?? '';
    case 'USERINITIALS': return a0 ?? (c.initials || (c.user || '').split(/\s+/).map((w) => w[0] || '').join('').toUpperCase());
    case 'USERADDRESS': return a0 ?? c.address ?? '';
    case 'PAGE': return c.pageAt(c.pos);
    case 'SECTION': return c.sectionAt ? c.sectionAt(c.pos) : 1;
    case 'SECTIONPAGES': return c.numpages;
    case 'REVNUM': return c.revision || 1;
    case 'SEQ': {
      const id = a0 || 'Default'; const cur = c.seq[id] || 0; let v;
      if (f.sw['\\r'] != null) v = parseInt(f.sw['\\r'], 10) || 1;
      else if (f.sw['\\c']) v = cur || 1;
      else v = cur + 1;
      if (f.sw['\\s'] != null) { const lv = parseInt(f.sw['\\s'], 10); if (c.headingResets?.[id] !== c.headingCount?.(c.pos, lv)) { c.headingResets = c.headingResets || {}; c.headingResets[id] = c.headingCount?.(c.pos, lv); if (!f.sw['\\c']) v = 1; } }
      if (!f.sw['\\c']) c.seq[id] = v;
      return f.sw['\\h'] ? '' : v;
    }
    case 'AUTONUM': c.autonum = (c.autonum || 0) + 1; return c.autonum + (f.sw['\\s'] ?? '.');
    case 'AUTONUMLGL': c.autonum = (c.autonum || 0) + 1; return c.autonum + '.';
    case 'AUTONUMOUT': c.autonum = (c.autonum || 0) + 1; return roman(c.autonum) + '.';
    case 'LISTNUM': { const id = a0 || 'NumberDefault'; c.listnum = c.listnum || {}; c.listnum[id] = f.sw['\\s'] != null ? +f.sw['\\s'] : (c.listnum[id] || 0) + 1; return c.listnum[id] + ')'; }
    case 'REF': {
      const bp = c.bookmarkPos?.(a0); const rel = f.sw['\\p'] != null && bp != null && c.pos != null ? (bp < c.pos ? 'παραπάνω' : 'παρακάτω') : null;
      if (f.sw['\\p'] != null && f.args.length <= 1 && !f.sw['\\n'] && !f.sw['\\r'] && !f.sw['\\w']) return rel ?? '';
      let t = c.bookmarkText(a0) ?? c.vars?.[a0];
      if (t == null) return 'Σφάλμα! Δεν έχει οριστεί σελιδοδείκτης.';
      if (f.sw['\\n'] != null || f.sw['\\r'] != null || f.sw['\\w'] != null) { const ln = c.listNumberAt?.(a0); if (ln != null) t = ln; else { const m = String(t).match(/^\s*([\dIVXivx]+[.)]?|[α-ωa-z][.)])/); t = m ? m[1].replace(/[.)]$/, '') : t; } }
      if (f.sw['\\l'] != null) { const m = String(t).match(/^(.*?\d+)/); t = m ? m[1] : t; }
      return rel ? `${t} ${rel}` : t;
    }
    case 'PAGEREF': { const p = c.bookmarkPos(a0); return p == null ? 'Σφάλμα! Δεν έχει οριστεί σελιδοδείκτης.' : c.pageAt(p); }
    case 'NOTEREF': { const p = c.bookmarkPos(a0); return p == null ? 'Σφάλμα! Δεν έχει οριστεί σελιδοδείκτης.' : c.footnoteAt(p); }
    case 'STYLEREF': return c.styleRef(a0, c.pos, !!f.sw['\\l']) ?? 'Σφάλμα! Δεν υπάρχει κείμενο με το καθορισμένο στυλ στο έγγραφο.';
    case 'QUOTE': return f.args.join(' ');
    case 'SYMBOL': { const n = /^0x/i.test(a0) ? parseInt(a0, 16) : parseInt(a0, 10); return isNaN(n) ? '' : String.fromCodePoint(n); }
    case 'MACROBUTTON': return f.args.slice(1).join(' ');
    case 'GOTOBUTTON': return f.args.slice(1).join(' ');
    case 'HYPERLINK': return f.sw['\\o'] || a0 || '';
    case 'ADVANCE': case 'PRINT': return '';
    case 'NEXT': c.onNext?.(); return '';
    case 'NEXTIF': case 'SKIPIF': { const [x, op, y] = f.args; const ok = ['<=', '>=', '<>', '=', '<', '>'].includes(op) ? compare(x, op, y) : !!evalExpr(String(x)); if (ok) { if (f.name === 'NEXTIF') c.onNext?.(); else c.skip = true; } return ''; }
    case 'SET': { if (a0) (c.vars || (c.vars = {}))[a0] = f.args[1] ?? ''; return ''; }
    case 'ASK': return '';
    case 'FILLIN': return c.fillins?.[a0 || ''] ?? f.sw['\\d'] ?? '';
    case 'MERGEFIELD': { if (!c.record) return '«' + (a0 || '') + '»'; const v = String(c.record[a0] ?? ''); return v ? (f.sw['\\b'] ?? '') + v + (f.sw['\\f'] ?? '') : ''; }
    case 'MERGEREC': return c.mergeRec ?? 1;
    case 'MERGESEQ': return c.mergeSeq ?? 1;
    case 'EQ': return eqField(f);
    case 'IF': {
      // IF a op b "αληθές" "ψευδές"  ή  IF έκφραση "αληθές" "ψευδές"
      const ops = ['<=', '>=', '<>', '=', '<', '>'];
      const [x, op, y, t, e] = f.args;
      if (ops.includes(op)) return compare(x, op, y) ? (t ?? '') : (e ?? '');
      return evalExpr(String(x)) ? (op ?? '') : (y ?? '');
    }
    case 'COMPARE': { const [x, op, y] = f.args; return compare(x, op, y) ? 1 : 0; }
    case '=': return evalExpr(f.args.join(' '), c.tableVars ? c.tableVars(c.pos) : {});
    case 'INCLUDETEXT': return c.included?.[a0] ?? `[Κείμενο από: ${a0 || ''} — F9 για φόρτωση]`;
    case 'INCLUDEPICTURE': return a0 && /^(https?:|data:)/.test(a0) ? { html: `<img src="${a0.replace(/"/g, '&quot;')}" style="max-width:100%">`, text: '' } : `[Εικόνα: ${a0 || ''}]`;
    case 'DISPLAYBARCODE': case 'MERGEBARCODE': case 'BARCODE': return c.barcode ? c.barcode(f.name === 'BARCODE' ? 'POSTNET' : (f.args[1] || 'QR'), a0 || '', f) : a0;
    case 'LINK': case 'EMBED': return `[${f.name} ${a0 || ''}]`;
    default:
      if (/^=/.test(f.name)) return evalExpr(f.name.slice(1) + ' ' + f.args.join(' '), c.tableVars ? c.tableVars(c.pos) : {});
      return `Σφάλμα! Άγνωστο πεδίο: ${f.name}`;
  }
}
function eqField(f) {
  // υποστήριξη \f(α,β) κλάσμα, \r(n,x) ρίζα, \s\up(x)/\do(x)
  const raw = f.args.join(' ') + Object.keys(f.sw).join('');
  const fr = raw.match(/\\f\(([^,]*),([^)]*)\)/i); if (fr) return { html: `<span class="eq-frac"><span>${fr[1]}</span><span>${fr[2]}</span></span>`, text: `${fr[1]}/${fr[2]}` };
  const rt = raw.match(/\\r\(([^,)]*)(?:,([^)]*))?\)/i); if (rt) return { html: `${rt[2] ? `<sup>${rt[1]}</sup>` : ''}√<span style="text-decoration:overline">${rt[2] || rt[1]}</span>`, text: '√' + (rt[2] || rt[1]) };
  return f.args.join(' ');
}
