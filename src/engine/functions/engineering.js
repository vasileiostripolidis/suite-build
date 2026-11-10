// Μηχανικές συναρτήσεις: βάσεις αριθμών, bits, μιγαδικοί, Bessel, erf, CONVERT.
import { ERR, MISSING, num, int, str, scalar, nums } from './util.js';
import { erf, erfc } from './dist.js';
import { fact } from './math.js';

export default function (ev) {
  const d = ev.def.bind(ev);
  const cat = 'engineering';
  const L = { lift: true, cat };
  const given = (v) => v !== undefined && v !== MISSING;
  /* ---------- βάσεις (10 ψηφία, συμπλήρωμα ως προς 2 για αρνητικούς) ---------- */
  const B = { BIN: 2, OCT: 8, DEC: 10, HEX: 16 };
  const BITS = { 2: 10, 8: 30, 16: 40 };
  const fromBase = (s, b) => {
    s = String(s).trim().toUpperCase(); if (s.length > 10) throw ERR.NUM; if (!s) return 0;
    const v = parseInt(s, b); if (Number.isNaN(v) || !new RegExp(`^[${'0123456789ABCDEF'.slice(0, b)}]+$`).test(s)) throw ERR.NUM;
    const bits = BITS[b]; if (s.length === 10 && v >= 2 ** (bits - 1)) return v - 2 ** bits; return v;
  };
  const toBase = (v, b, places) => {
    const bits = BITS[b]; const lim = 2 ** (bits - 1);
    v = Math.trunc(v); if (v < -lim || v >= lim) throw ERR.NUM;
    if (v < 0) return (2 ** bits + v).toString(b).toUpperCase();
    let s = v.toString(b).toUpperCase();
    if (places != null) { if (places < s.length || places > 10) throw ERR.NUM; s = s.padStart(places, '0'); }
    return s;
  };
  for (const [fn, fb] of Object.entries(B)) for (const [tn, tb] of Object.entries(B)) {
    if (fn === tn) continue;
    d(`${fn}2${tn}`, (ctx, v, p) => {
      const x = fb === 10 ? num(ctx, v) : fromBase(str(ctx, v), fb);
      if (fb === 10 && (x < -(2 ** 39) || x >= 2 ** 39)) throw ERR.NUM;
      if (tb === 10) return x;
      return toBase(x, tb, given(p) ? Math.trunc(num(ctx, p)) : null);
    }, { min: 1, max: tb === 10 ? 1 : 2, ...L });
  }
  const bitArg = (ctx, v) => { const x = num(ctx, v); if (x < 0 || x >= 2 ** 48 || x !== Math.trunc(x)) throw ERR.NUM; return BigInt(x); };
  d('BITAND', (ctx, a, b) => Number(bitArg(ctx, a) & bitArg(ctx, b)), { min: 2, max: 2, ...L });
  d('BITOR', (ctx, a, b) => Number(bitArg(ctx, a) | bitArg(ctx, b)), { min: 2, max: 2, ...L });
  d('BITXOR', (ctx, a, b) => Number(bitArg(ctx, a) ^ bitArg(ctx, b)), { min: 2, max: 2, ...L });
  const shift = (ctx, a, s, left) => { const x = bitArg(ctx, a); let k = Math.trunc(num(ctx, s)); if (Math.abs(k) > 53) throw ERR.NUM; if (!left) k = -k; const r = k >= 0 ? x << BigInt(k) : x >> BigInt(-k); if (r >= 2n ** 48n) throw ERR.NUM; return Number(r); };
  d('BITLSHIFT', (ctx, a, s) => shift(ctx, a, s, true), { min: 2, max: 2, ...L });
  d('BITRSHIFT', (ctx, a, s) => shift(ctx, a, s, false), { min: 2, max: 2, ...L });
  d('DELTA', (ctx, a, b) => (num(ctx, a) === num(ctx, b, 0) ? 1 : 0), { min: 1, max: 2, ...L });
  d('GESTEP', (ctx, a, b) => (num(ctx, a) >= num(ctx, b, 0) ? 1 : 0), { min: 1, max: 2, ...L });
  d('ERF', (ctx, a, b) => (given(b) ? erf(num(ctx, b)) - erf(num(ctx, a)) : erf(num(ctx, a))), { min: 1, max: 2, ...L });
  d('ERF.PRECISE', (ctx, a) => erf(num(ctx, a)), { min: 1, max: 1, ...L });
  d('ERFC', (ctx, a) => erfc(num(ctx, a)), { min: 1, max: 1, ...L, alias: ['ERFC.PRECISE'] });
  /* ---------- Bessel ---------- */
  const besselJ = (x, n) => { // σειρά για μικρό x, ασυμπτωτικά/ολοκλήρωμα για μεγάλο
    let s = 0; for (let k = 0; k < 200; k++) { const t = ((-1) ** k * (x / 2) ** (2 * k + n)) / (fact(k) * fact(k + n)); s += t; if (Math.abs(t) < 1e-17 * Math.abs(s) && k > 5) break; if (!Number.isFinite(t)) break; }
    if (Math.abs(x) > 25) { // ολοκλήρωμα Bessel: (1/π)∫cos(nτ − x sin τ)dτ
      const N = 4000; let acc = 0; for (let i = 0; i <= N; i++) { const t = (Math.PI * i) / N; const w = i === 0 || i === N ? 1 : i % 2 ? 4 : 2; acc += w * Math.cos(n * t - x * Math.sin(t)); } return (acc * Math.PI) / (3 * N) / Math.PI;
    }
    return s;
  };
  const besselI = (x, n) => { let s = 0; for (let k = 0; k < 300; k++) { const t = (x / 2) ** (2 * k + n) / (fact(k) * fact(k + n)); s += t; if (t < 1e-17 * s && k > 5) break; if (!Number.isFinite(t)) break; } return s; };
  const besselY = (x, n) => { // Y_n μέσω αναδρομής από Y0, Y1 (ολοκληρωτικές αναπαραστάσεις)
    const y0 = (() => { const N = 4000; let a = 0; for (let i = 0; i <= N; i++) { const t = (Math.PI * i) / N; const w = i === 0 || i === N ? 1 : i % 2 ? 4 : 2; a += w * Math.sin(x * Math.sin(t)); } let b = 0; const T = 30; const M = 30000; for (let i = 0; i <= M; i++) { const t = (T * i) / M; const w = i === 0 || i === M ? 1 : i % 2 ? 4 : 2; b += w * Math.exp(-x * Math.sinh(t)); } return (a * Math.PI) / (3 * N) / Math.PI - (b * T) / (3 * M) * (2 / Math.PI); })();
    const yn = (k) => { const N = 4000; let a = 0; for (let i = 0; i <= N; i++) { const t = (Math.PI * i) / N; const w = i === 0 || i === N ? 1 : i % 2 ? 4 : 2; a += w * Math.sin(x * Math.sin(t) - k * t); } let b = 0; const T = 30; const M = 30000; for (let i = 0; i <= M; i++) { const t = (T * i) / M; const w = i === 0 || i === M ? 1 : i % 2 ? 4 : 2; b += w * (Math.exp(k * t) + (-1) ** k * Math.exp(-k * t)) * Math.exp(-x * Math.sinh(t)); } return (a * Math.PI) / (3 * N) / Math.PI - (b * T) / (3 * M) / Math.PI; };
    return n === 0 ? y0 : yn(n);
  };
  const besselK = (x, n) => { const T = 30; const M = 30000; let s = 0; for (let i = 0; i <= M; i++) { const t = (T * i) / M; const w = i === 0 || i === M ? 1 : i % 2 ? 4 : 2; s += w * Math.exp(-x * Math.cosh(t)) * Math.cosh(n * t); } return (s * T) / (3 * M); };
  const bes = (fn, pos) => (ctx, x, n) => { const X = num(ctx, x); const N = Math.trunc(num(ctx, n)); if (N < 0 || (pos && X <= 0)) throw ERR.NUM; return fn(X, N); };
  d('BESSELJ', bes(besselJ, false), { min: 2, max: 2, ...L });
  d('BESSELI', bes(besselI, false), { min: 2, max: 2, ...L });
  d('BESSELY', bes(besselY, true), { min: 2, max: 2, ...L });
  d('BESSELK', bes(besselK, true), { min: 2, max: 2, ...L });
  /* ---------- μιγαδικοί ---------- */
  const parseC = (s) => {
    if (typeof s === 'number') return { re: s, im: 0, u: 'i' };
    s = String(s ?? '').trim(); if (s === '') return { re: 0, im: 0, u: 'i' };
    const u = /j$/.test(s) ? 'j' : 'i';
    const m = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)?(?:([+-]?(?:\d+\.?\d*|\.\d+)?(?:[eE][+-]?\d+)?)([ij]))?$/.exec(s);
    if (!m || (m[1] == null && m[3] == null)) throw ERR.NUM;
    let re = 0; let im = 0;
    if (m[3]) { const t = m[2]; im = t === '' || t === '+' || t == null ? 1 : t === '-' ? -1 : +t; re = m[1] != null ? +m[1] : 0; if (m[1] != null && (m[2] == null || m[2] === '') && !/^[+-]/.test(s.slice(m[1].length))) { /* «3i» */ im = +m[1]; re = 0; } }
    else re = +m[1];
    return { re, im, u };
  };
  const fmtN = (x) => { const v = +x.toPrecision(15); return String(v === 0 ? 0 : v).replace(/e\+?/, 'E'); };
  const fmtC = (c, u = 'i') => {
    const re = Math.abs(c.re) < 1e-15 ? 0 : c.re; const im = Math.abs(c.im) < 1e-15 ? 0 : c.im;
    if (!Number.isFinite(re) || !Number.isFinite(im)) throw ERR.NUM;
    if (im === 0) return fmtN(re);
    const ims = im === 1 ? '' : im === -1 ? '-' : fmtN(im);
    if (re === 0) return ims + u;
    return fmtN(re) + (im > 0 ? '+' : '') + ims + u;
  };
  const C = (ctx, v) => parseC(scalar(ctx, v));
  const unit = (...cs) => { const us = cs.filter((c) => c.im !== 0).map((c) => c.u); if (new Set(us).size > 1) throw ERR.VALUE; return us[0] || 'i'; };
  const mul = (a, b) => ({ re: a.re * b.re - a.im * b.im, im: a.re * b.im + a.im * b.re });
  const div = (a, b) => { const den = b.re * b.re + b.im * b.im; if (!den) throw ERR.NUM; return { re: (a.re * b.re + a.im * b.im) / den, im: (a.im * b.re - a.re * b.im) / den }; };
  const cexp = (a) => ({ re: Math.exp(a.re) * Math.cos(a.im), im: Math.exp(a.re) * Math.sin(a.im) });
  const cln = (a) => { const r = Math.hypot(a.re, a.im); if (!r) throw ERR.NUM; return { re: Math.log(r), im: Math.atan2(a.im, a.re) }; };
  const csin = (a) => ({ re: Math.sin(a.re) * Math.cosh(a.im), im: Math.cos(a.re) * Math.sinh(a.im) });
  const ccos = (a) => ({ re: Math.cos(a.re) * Math.cosh(a.im), im: -Math.sin(a.re) * Math.sinh(a.im) });
  const csinh = (a) => ({ re: Math.sinh(a.re) * Math.cos(a.im), im: Math.cosh(a.re) * Math.sin(a.im) });
  const ccosh = (a) => ({ re: Math.cosh(a.re) * Math.cos(a.im), im: Math.sinh(a.re) * Math.sin(a.im) });
  const ONE = { re: 1, im: 0 };
  d('COMPLEX', (ctx, r, i, s) => { const u = given(s) ? str(ctx, s) : 'i'; if (u !== 'i' && u !== 'j' && u !== '') throw ERR.VALUE; return fmtC({ re: num(ctx, r), im: num(ctx, i) }, u || 'i'); }, { min: 2, max: 3, ...L });
  d('IMREAL', (ctx, v) => C(ctx, v).re, { min: 1, max: 1, ...L });
  d('IMAGINARY', (ctx, v) => C(ctx, v).im, { min: 1, max: 1, ...L });
  d('IMABS', (ctx, v) => { const c = C(ctx, v); return Math.hypot(c.re, c.im); }, { min: 1, max: 1, ...L });
  d('IMARGUMENT', (ctx, v) => { const c = C(ctx, v); if (!c.re && !c.im) throw ERR.DIV0; return Math.atan2(c.im, c.re); }, { min: 1, max: 1, ...L });
  d('IMCONJUGATE', (ctx, v) => { const c = C(ctx, v); return fmtC({ re: c.re, im: -c.im }, c.u); }, { min: 1, max: 1, ...L });
  const un = (name, f) => d(name, (ctx, v) => { const c = C(ctx, v); return fmtC(f(c), c.u); }, { min: 1, max: 1, ...L });
  un('IMEXP', cexp); un('IMLN', cln);
  un('IMLOG10', (c) => { const l = cln(c); return { re: l.re / Math.LN10, im: l.im / Math.LN10 }; });
  un('IMLOG2', (c) => { const l = cln(c); return { re: l.re / Math.LN2, im: l.im / Math.LN2 }; });
  un('IMSQRT', (c) => { const r = Math.sqrt(Math.hypot(c.re, c.im)); const t = Math.atan2(c.im, c.re) / 2; return { re: r * Math.cos(t), im: r * Math.sin(t) }; });
  un('IMSIN', csin); un('IMCOS', ccos); un('IMSINH', csinh); un('IMCOSH', ccosh);
  un('IMTAN', (c) => div(csin(c), ccos(c))); un('IMCOT', (c) => div(ccos(c), csin(c)));
  un('IMSEC', (c) => div(ONE, ccos(c))); un('IMCSC', (c) => div(ONE, csin(c)));
  un('IMSECH', (c) => div(ONE, ccosh(c))); un('IMCSCH', (c) => div(ONE, csinh(c)));
  d('IMPOWER', (ctx, v, p) => { const c = C(ctx, v); const n = num(ctx, p);
    if (Number.isInteger(n) && Math.abs(n) <= 1024) { let r = ONE; let b = n < 0 ? div(ONE, c) : c; let k = Math.abs(n); while (k) { if (k & 1) r = mul(r, b); b = mul(b, b); k >>= 1; } return fmtC(r, c.u); } const r = Math.hypot(c.re, c.im); if (!r && n <= 0) throw ERR.NUM; const t = Math.atan2(c.im, c.re); const rn = r ** n; return fmtC({ re: rn * Math.cos(n * t), im: rn * Math.sin(n * t) }, c.u); }, { min: 2, max: 2, ...L });
  d('IMDIV', (ctx, a, b) => { const x = C(ctx, a); const y = C(ctx, b); return fmtC(div(x, y), unit(x, y)); }, { min: 2, max: 2, ...L });
  d('IMSUB', (ctx, a, b) => { const x = C(ctx, a); const y = C(ctx, b); return fmtC({ re: x.re - y.re, im: x.im - y.im }, unit(x, y)); }, { min: 2, max: 2, ...L });
  const many = (ctx, as) => { const out = []; for (const a of as) { const g = ctx.ev.val(a); if (g && g.data) { for (const r of g.data) for (const v of r) if (v != null && v !== '') out.push(parseC(v)); } else out.push(parseC(g)); } return out; };
  d('IMSUM', (ctx, ...as) => { const cs = many(ctx, as); return fmtC(cs.reduce((s, c) => ({ re: s.re + c.re, im: s.im + c.im }), { re: 0, im: 0 }), unit(...cs)); }, { min: 1, max: 255, cat });
  d('IMPRODUCT', (ctx, ...as) => { const cs = many(ctx, as); return fmtC(cs.reduce(mul, ONE), unit(...cs)); }, { min: 1, max: 255, cat });
  /* ---------- CONVERT ---------- */
  d('CONVERT', (ctx, v, f, t) => convert(num(ctx, v), str(ctx, f), str(ctx, t)), { min: 3, max: 3, ...L });
  void int; void nums;
}

// Μονάδες: [ομάδα, συντελεστής προς τη βασική μονάδα, δέχεται προθέματα]
const U = {
  // μάζα (kg)
  g: ['m', 1e-3, 1], sg: ['m', 14.59390294, 0], lbm: ['m', 0.45359237, 0], u: ['m', 1.66053906660e-27, 1], ozm: ['m', 0.028349523125, 0], grain: ['m', 6.479891e-5, 0], cwt: ['m', 45.359237, 0], shweight: ['m', 45.359237, 0], uk_cwt: ['m', 50.80234544, 0], lcwt: ['m', 50.80234544, 0], stone: ['m', 6.35029318, 0], ton: ['m', 907.18474, 0], uk_ton: ['m', 1016.0469088, 0], LTON: ['m', 1016.0469088, 0], brton: ['m', 1016.0469088, 0],
  // μήκος (m)
  m: ['l', 1, 1], mi: ['l', 1609.344, 0], Nmi: ['l', 1852, 0], in: ['l', 0.0254, 0], ft: ['l', 0.3048, 0], yd: ['l', 0.9144, 0], ang: ['l', 1e-10, 1], ell: ['l', 1.143, 0], ly: ['l', 9.4607304725808e15, 1], parsec: ['l', 3.08567758149137e16, 1], pc: ['l', 3.08567758149137e16, 1], Pica: ['l', 0.0254 / 6, 0], Picapt: ['l', 0.0254 / 72, 0], pica: ['l', 0.0254 / 6, 0], survey_mi: ['l', 1609.3472186944, 0],
  // χρόνος (s)
  yr: ['t', 31557600, 0], day: ['t', 86400, 0], d: ['t', 86400, 0], hr: ['t', 3600, 0], mn: ['t', 60, 0], min: ['t', 60, 0], sec: ['t', 1, 1], s: ['t', 1, 1],
  // πίεση (Pa)
  Pa: ['p', 1, 1], p: ['p', 1, 1], atm: ['p', 101325, 1], at: ['p', 101325, 1], mmHg: ['p', 133.322, 1], psi: ['p', 6894.75729316836, 0], Torr: ['p', 133.322368421, 0],
  // δύναμη (N)
  N: ['f', 1, 1], dyn: ['f', 1e-5, 1], dy: ['f', 1e-5, 1], lbf: ['f', 4.4482216152605, 0], pond: ['f', 9.80665e-3, 1],
  // ενέργεια (J)
  J: ['e', 1, 1], e: ['e', 1e-7, 1], c: ['e', 4.184, 1], cal: ['e', 4.1868, 1], eV: ['e', 1.602176634e-19, 1], ev: ['e', 1.602176634e-19, 1], HPh: ['e', 2684519.537696172792, 0], hh: ['e', 2684519.537696172792, 0], Wh: ['e', 3600, 1], wh: ['e', 3600, 1], flb: ['e', 1.3558179483314, 0], BTU: ['e', 1055.05585262, 0], btu: ['e', 1055.05585262, 0],
  // ισχύς (W)
  HP: ['w', 745.69987158227, 0], h: ['w', 745.69987158227, 0], PS: ['w', 735.49875, 0], W: ['w', 1, 1], w: ['w', 1, 1],
  // μαγνητισμός (T)
  T: ['g', 1, 1], ga: ['g', 1e-4, 1],
  // όγκος (m³)
  tsp: ['v', 4.92892159375e-6, 0], tspm: ['v', 5e-6, 0], tbs: ['v', 1.478676478125e-5, 0], oz: ['v', 2.95735295625e-5, 0], cup: ['v', 2.365882365e-4, 0], pt: ['v', 4.73176473e-4, 0], us_pt: ['v', 4.73176473e-4, 0], uk_pt: ['v', 5.6826125e-4, 0], qt: ['v', 9.46352946e-4, 0], uk_qt: ['v', 1.1365225e-3, 0], gal: ['v', 3.785411784e-3, 0], uk_gal: ['v', 4.54609e-3, 0], l: ['v', 1e-3, 1], L: ['v', 1e-3, 1], lt: ['v', 1e-3, 1], ang3: ['v', 1e-30, 1], ang3_: ['v', 1e-30, 1], barrel: ['v', 0.158987294928, 0], bushel: ['v', 0.03523907016688, 0], ft3: ['v', 0.028316846592, 0], ft_3: ['v', 0.028316846592, 0], in3: ['v', 1.6387064e-5, 0], ly3: ['v', 8.46786664623715e47, 0], m3: ['v', 1, 1], mi3: ['v', 4.168181825440579584e9, 0], yd3: ['v', 0.764554857984, 0], Nmi3: ['v', 6.352182208e9, 0], Pica3: ['v', 7.58660370370369e-8, 0], GRT: ['v', 2.8316846592, 0], regton: ['v', 2.8316846592, 0], MTON: ['v', 1.13267386368, 0],
  // εμβαδόν (m²)
  uk_acre: ['a', 4046.8564224, 0], us_acre: ['a', 4046.87260987425, 0], ang2: ['a', 1e-20, 1], ar: ['a', 100, 1], ft2: ['a', 0.09290304, 0], ha: ['a', 10000, 0], in2: ['a', 6.4516e-4, 0], ly2: ['a', 8.95054210748189e31, 0], m2: ['a', 1, 1], Morgen: ['a', 2500, 0], mi2: ['a', 2589988.110336, 0], Nmi2: ['a', 3429904, 0], Pica2: ['a', 1.792111e-5, 0], yd2: ['a', 0.83612736, 0],
  // πληροφορία (bit)
  bit: ['i', 1, 2], byte: ['i', 8, 2],
  // ταχύτητα (m/s)
  admkn: ['s', 0.514773333, 0], kn: ['s', 0.514444444444444, 0], 'm/h': ['s', 1 / 3600, 1], 'm/hr': ['s', 1 / 3600, 1], 'm/s': ['s', 1, 1], 'm/sec': ['s', 1, 1], mph: ['s', 0.44704, 0],
};
const PREFIX = { Y: 1e24, Z: 1e21, E: 1e18, P: 1e15, T: 1e12, G: 1e9, M: 1e6, k: 1e3, h: 1e2, da: 1e1, e: 1e1, d: 1e-1, c: 1e-2, m: 1e-3, u: 1e-6, n: 1e-9, p: 1e-12, f: 1e-15, a: 1e-18, z: 1e-21, y: 1e-24 };
const BINPREFIX = { Yi: 2 ** 80, Zi: 2 ** 70, Ei: 2 ** 60, Pi: 2 ** 50, Ti: 2 ** 40, Gi: 2 ** 30, Mi: 2 ** 20, ki: 2 ** 10 };
function unitOf(s) {
  if (U[s]) return { g: U[s][0], f: U[s][1] };
  for (const [p, k] of Object.entries(BINPREFIX)) if (s.startsWith(p) && U[s.slice(p.length)]?.[2] === 2) { const u = U[s.slice(p.length)]; return { g: u[0], f: u[1] * k }; }
  for (const [p, k] of Object.entries(PREFIX)) if (s.startsWith(p) && s.length > p.length) { const u = U[s.slice(p.length)]; if (u && u[2]) { // m2/m3: το πρόθεμα υψώνεται
    const pw = /2$/.test(s) && u[0] === 'a' ? 2 : /3$/.test(s) && u[0] === 'v' ? 3 : 1; return { g: u[0], f: u[1] * k ** pw }; } }
  return null;
}
export function convert(v, from, to) {
  const tf = (x, u) => { switch (u) { case 'C': case 'cel': return x + 273.15; case 'F': case 'fah': return ((x - 32) * 5) / 9 + 273.15; case 'K': case 'kel': return x; case 'Rank': return (x * 5) / 9; case 'Reau': return x * 1.25 + 273.15; default: return null; } };
  const tt = (k, u) => { switch (u) { case 'C': case 'cel': return k - 273.15; case 'F': case 'fah': return ((k - 273.15) * 9) / 5 + 32; case 'K': case 'kel': return k; case 'Rank': return (k * 9) / 5; case 'Reau': return (k - 273.15) * 0.8; default: return null; } };
  const isT = (u) => ['C', 'cel', 'F', 'fah', 'K', 'kel', 'Rank', 'Reau'].includes(u) || (/^[a-zA-Z]+K$/.test(u) && PREFIX[u.slice(0, -1)]);
  if (isT(from) || isT(to)) {
    if (!isT(from) || !isT(to)) throw ERR.NA;
    const pk = (u) => (tf(0, u) == null ? [PREFIX[u.slice(0, -1)], 'K'] : [1, u]);
    const [pf, uf] = pk(from); const [pt, ut] = pk(to);
    return tt(tf(v * pf, uf), ut) / pt;
  }
  const a = unitOf(from); const b = unitOf(to); if (!a || !b || a.g !== b.g) throw ERR.NA;
  return +((v * a.f) / b.f).toPrecision(15);
}
