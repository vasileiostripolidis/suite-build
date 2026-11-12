// Αριθμητικές ρουτίνες για κατανομές: erf, ελλιπής γάμμα/βήτα, αντίστροφες με Newton/διχοτόμηση.
import { gammaln } from './math.js';

export function erf(x) {
  // υψηλή ακρίβεια: σειρά για |x|<2.5, αλλιώς συνεχές κλάσμα μέσω erfc
  const ax = Math.abs(x);
  if (ax < 2.5) { let sum = x; let term = x; const x2 = x * x; for (let n = 1; n < 200; n++) { term *= -x2 / n; const t = term / (2 * n + 1); sum += t; if (Math.abs(t) < 1e-17 * Math.abs(sum)) break; } return (2 / Math.sqrt(Math.PI)) * sum; }
  return Math.sign(x) * (1 - erfc(ax));
}
export function erfc(x) {
  if (x < 2.5) return 1 - erf(x);
  // συνεχές κλάσμα (Lentz)
  const tiny = 1e-300; let f = x; let C = x; let D = 0;
  for (let n = 1; n < 500; n++) { const an = n / 2; D = x + an * D; if (Math.abs(D) < tiny) D = tiny; C = x + an / C; if (Math.abs(C) < tiny) C = tiny; D = 1 / D; const delta = C * D; f *= delta; if (Math.abs(delta - 1) < 1e-16) break; }
  return Math.exp(-x * x) / (f * Math.sqrt(Math.PI));
}
export const normsdist = (z) => 0.5 * erfc(-z / Math.SQRT2);
export const normpdf = (z) => Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);
/** Αντίστροφη τυπικής κανονικής (Acklam + διόρθωση Halley). */
export function normsinv(p) {
  if (p <= 0 || p >= 1) return NaN;
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const dd = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  const pl = 0.02425; let x;
  if (p < pl) { const q = Math.sqrt(-2 * Math.log(p)); x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((dd[0] * q + dd[1]) * q + dd[2]) * q + dd[3]) * q + 1); }
  else if (p <= 1 - pl) { const q = p - 0.5; const r = q * q; x = ((((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q) / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1); }
  else { const q = Math.sqrt(-2 * Math.log(1 - p)); x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((dd[0] * q + dd[1]) * q + dd[2]) * q + dd[3]) * q + 1); }
  for (let i = 0; i < 2; i++) { const e = normsdist(x) - p; const u = e * Math.sqrt(2 * Math.PI) * Math.exp((x * x) / 2); x = x - u / (1 + (x * u) / 2); }
  return x;
}
/** Κανονικοποιημένη κάτω ελλιπής γάμμα P(a,x). */
export function gammp(a, x) {
  if (x <= 0) return 0;
  if (x < a + 1) { let ap = a; let sum = 1 / a; let del = sum; for (let n = 0; n < 1000; n++) { ap += 1; del *= x / ap; sum += del; if (Math.abs(del) < Math.abs(sum) * 1e-16) break; } return sum * Math.exp(-x + a * Math.log(x) - gammaln(a)); }
  return 1 - gammq_cf(a, x);
}
export const gammq = (a, x) => (x <= 0 ? 1 : x < a + 1 ? 1 - gammp(a, x) : gammq_cf(a, x));
function gammq_cf(a, x) {
  const tiny = 1e-300; let b = x + 1 - a; let c = 1 / tiny; let d = 1 / b; let h = d;
  for (let i = 1; i < 1000; i++) { const an = -i * (i - a); b += 2; d = an * d + b; if (Math.abs(d) < tiny) d = tiny; c = b + an / c; if (Math.abs(c) < tiny) c = tiny; d = 1 / d; const del = d * c; h *= del; if (Math.abs(del - 1) < 1e-16) break; }
  return Math.exp(-x + a * Math.log(x) - gammaln(a)) * h;
}
/** Κανονικοποιημένη ελλιπής βήτα I_x(a,b). */
export function betai(x, a, b) {
  if (x <= 0) return 0; if (x >= 1) return 1;
  const bt = Math.exp(gammaln(a + b) - gammaln(a) - gammaln(b) + a * Math.log(x) + b * Math.log(1 - x));
  return x < (a + 1) / (a + b + 2) ? (bt * betacf(x, a, b)) / a : 1 - (bt * betacf(1 - x, b, a)) / b;
}
function betacf(x, a, b) {
  const tiny = 1e-300; const qab = a + b; const qap = a + 1; const qam = a - 1; let c = 1; let d = 1 - (qab * x) / qap; if (Math.abs(d) < tiny) d = tiny; d = 1 / d; let h = d;
  for (let m = 1; m < 1000; m++) {
    const m2 = 2 * m; let aa = (m * (b - m) * x) / ((qam + m2) * (a + m2));
    d = 1 + aa * d; if (Math.abs(d) < tiny) d = tiny; c = 1 + aa / c; if (Math.abs(c) < tiny) c = tiny; d = 1 / d; h *= d * c;
    aa = (-(a + m) * (qab + m) * x) / ((a + m2) * (qap + m2));
    d = 1 + aa * d; if (Math.abs(d) < tiny) d = tiny; c = 1 + aa / c; if (Math.abs(c) < tiny) c = tiny; d = 1 / d; const del = d * c; h *= del;
    if (Math.abs(del - 1) < 1e-16) break;
  }
  return h;
}
/** Αντιστροφή μονότονης συνάρτησης κατανομής με διχοτόμηση (ακρίβεια ~1e-14). */
export function invert(cdf, p, lo, hi) {
  // επέκταση άνω ορίου αν χρειάζεται
  let it = 0; while (cdf(hi) < p && it++ < 200) { lo = hi; hi *= 2; }
  for (let i = 0; i < 300; i++) { const mid = (lo + hi) / 2; if (cdf(mid) < p) lo = mid; else hi = mid; if (hi - lo < 1e-15 * Math.max(1, Math.abs(mid))) break; }
  return (lo + hi) / 2;
}
export const tcdf = (t, df) => { const x = df / (df + t * t); const p = 0.5 * betai(x, df / 2, 0.5); return t > 0 ? 1 - p : p; };
export const tpdf = (t, df) => Math.exp(gammaln((df + 1) / 2) - gammaln(df / 2) - 0.5 * Math.log(df * Math.PI) - ((df + 1) / 2) * Math.log(1 + (t * t) / df));
export const chicdf = (x, k) => gammp(k / 2, x / 2);
export const chipdf = (x, k) => (x < 0 ? 0 : Math.exp((k / 2 - 1) * Math.log(x) - x / 2 - (k / 2) * Math.log(2) - gammaln(k / 2)));
export const fcdf = (x, d1, d2) => (x <= 0 ? 0 : betai((d1 * x) / (d1 * x + d2), d1 / 2, d2 / 2));
export const fpdf = (x, d1, d2) => (x < 0 ? 0 : Math.exp(0.5 * (d1 * Math.log(d1 * x) + d2 * Math.log(d2) - (d1 + d2) * Math.log(d1 * x + d2)) - Math.log(x) - (gammaln(d1 / 2) + gammaln(d2 / 2) - gammaln((d1 + d2) / 2))));
export const lnchoose = (n, k) => gammaln(n + 1) - gammaln(k + 1) - gammaln(n - k + 1);
