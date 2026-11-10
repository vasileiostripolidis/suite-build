// Αυτόματη συμπλήρωση (λαβή συμπλήρωσης): σειρές αριθμών, ημερομηνιών, κειμένου με αριθμό, ημερών/μηνών, αντιγραφή τύπων.
import { offsetRefs } from '../engine/refedit.js';

const LISTS = [
  ['Δευτέρα', 'Τρίτη', 'Τετάρτη', 'Πέμπτη', 'Παρασκευή', 'Σάββατο', 'Κυριακή'],
  ['Δευ', 'Τρι', 'Τετ', 'Πεμ', 'Παρ', 'Σαβ', 'Κυρ'],
  ['Ιανουάριος', 'Φεβρουάριος', 'Μάρτιος', 'Απρίλιος', 'Μάιος', 'Ιούνιος', 'Ιούλιος', 'Αύγουστος', 'Σεπτέμβριος', 'Οκτώβριος', 'Νοέμβριος', 'Δεκέμβριος'],
  ['Ιαν', 'Φεβ', 'Μαρ', 'Απρ', 'Μαΐ', 'Ιουν', 'Ιουλ', 'Αυγ', 'Σεπ', 'Οκτ', 'Νοε', 'Δεκ'],
  ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'],
  ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'],
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
  ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['Q1', 'Q2', 'Q3', 'Q4'], ['Τ1', 'Τ2', 'Τ3', 'Τ4'],
];
const findList = (s) => { const lo = String(s).toLowerCase(); for (const l of LISTS) { const i = l.findIndex((x) => x.toLowerCase() === lo); if (i >= 0) return { l, i, upper: s === String(s).toUpperCase() && s !== String(s).toLowerCase() }; } return null; };

/**
 * Παράγει τιμές για τη συμπλήρωση. src: λίστα δεδομένων κελιών της πηγής κατά τη διεύθυνση συμπλήρωσης
 * ({v,f,s,q} ή null). n: πόσα νέα κελιά. step: (dr,dc) ανά βήμα για τους τύπους. copy: απλή αντιγραφή (Ctrl).
 * Επιστρέφει λίστα δεδομένων κελιών μήκους n.
 */
export function fillSeries(src, n, { dr = 1, dc = 0, copy = false, reverse = false } = {}) {
  const k = src.length; const out = [];
  const nums = src.map((d) => (d && d.f == null && typeof d.v === 'number' ? d.v : null));
  const allNum = nums.every((x) => x != null);
  // γραμμική τάση από ≥2 αριθμούς (ή βήμα 1 όταν συμπληρώνεται ένας αριθμός με Ctrl — όπως στο Excel, το ένα κελί αντιγράφεται)
  let trend = null;
  if (!copy && allNum && k >= 2) { const xs = nums.map((_, i) => i); const mx = (k - 1) / 2; const my = nums.reduce((a, b) => a + b, 0) / k; let sxy = 0; let sxx = 0; xs.forEach((x, i) => { sxy += (x - mx) * (nums[i] - my); sxx += (x - mx) ** 2; }); const b = sxy / sxx; trend = { a: my - b * mx, b }; }
  if (copy && allNum && k === 1) trend = { a: nums[0], b: 1 };
  for (let j = 0; j < n; j++) {
    const idx = j % k; const d = src[reverse ? (k - 1 - idx) : idx]; const cyc = Math.floor(j / k) + 1;
    const pos = reverse ? -(j + 1) : k + j; // θέση σε σχέση με την αρχή της πηγής
    if (!d) { out.push(null); continue; }
    if (d.f != null) { const steps = reverse ? -(Math.floor(j / k) + 1) * k : (Math.floor(j / k) + 1) * k; out.push({ ...d, f: offsetRefs(d.f, dr * steps, dc * steps) }); continue; }
    if (trend) { out.push({ ...d, v: +(trend.a + trend.b * pos).toPrecision(15) }); continue; }
    if (typeof d.v === 'string' && !copy) {
      const L = findList(d.v);
      if (L) {
        const idxs = src.map((x) => (x && typeof x.v === 'string' ? findList(x.v) : null));
        const same = idxs.every((x) => x && x.l === L.l); const N = L.l.length;
        const step = same && k > 1 ? ((idxs[1].i - idxs[0].i) % N + N) % N || 1 : 1;
        const base = reverse ? (same ? idxs[0].i : L.i) : (same ? idxs[k - 1].i : L.i);
        let v = L.l[(((base + (reverse ? -1 : 1) * (j + 1) * step) % N) + N) % N]; if (L.upper) v = v.toUpperCase();
        out.push({ ...d, v }); continue;
      }
      const m = /^(.*?)(\d+)(\D*)$/.exec(d.v);
      if (m) { const w = m[2].length; const num = +m[2] + (reverse ? -cyc : cyc); if (num >= 0) { out.push({ ...d, v: m[1] + String(num).padStart(m[2].startsWith('0') ? w : 1, '0') + m[3] }); continue; } }
    }
    if (typeof d.v === 'number' && k === 1 && !copy && isDateStyle(d)) { out.push({ ...d, v: d.v + (reverse ? -(j + 1) : j + 1) }); continue; }
    out.push({ ...d });
  }
  return out;
}
let dateTest = () => false;
/** Η εφαρμογή ορίζει πώς αναγνωρίζεται κελί με μορφή ημερομηνίας (οι ημερομηνίες αυξάνονται κατά μία ημέρα). */
export function setDateTest(fn) { dateTest = fn; }
const isDateStyle = (d) => dateTest(d);
