// Διάταξη πλούσιου κειμένου (παράγραφοι, τμήματα με διαφορετική μορφή, κουκκίδες, αρίθμηση, εσοχές, στοίχιση,
// αυτόματη προσαρμογή) για σχεδίαση σε canvas ή PDF (ίδιο API). Όλες οι αποστάσεις σε pt.
import { resolveColor, resolveFont, levelDefaults } from './model.js';

const FALLBACK = 'Carlito, Calibri, "Segoe UI", Arial, sans-serif';
export const fontString = (st, k = 1) => `${st.i ? 'italic ' : ''}${st.b ? 'bold ' : ''}${Math.max(0.5, st.sz * k).toFixed(2)}px "${st.font}", ${FALLBACK}`;

/** Τελική μορφή ενός τμήματος κειμένου. */
export function runStyle(run, para, def, theme) {
  const lvl = levelDefaults(def, para.lvl || 0);
  return {
    sz: run.sz ?? para.sz ?? lvl.sz, b: run.b ?? def?.b ?? false, i: !!run.i, u: !!run.u, s: !!run.s,
    color: resolveColor(run.color || def?.color || 'tx1', theme) || '#000000', font: resolveFont(run.font || def?.font || 'minor', theme), hl: run.hl ? resolveColor(run.hl, theme) : null,
    sup: run.sup || 0, link: run.link || null,
  };
}

const ROMAN = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
const roman = (n) => { let s = ''; for (const [v, r] of ROMAN) while (n >= v) { s += r; n -= v; } return s; };
const alpha = (n) => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };
/** Κείμενο αρίθμησης («1.», «α)», «IV.») για σχήμα OOXML. */
export function numText(scheme, n) {
  const m = /^(arabic|alphaLc|alphaUc|romanLc|romanUc|greekLc|greekUc)(Period|ParenR|ParenBoth|Plain)$/.exec(scheme || 'arabicPeriod') || [0, 'arabic', 'Period'];
  let v = m[1] === 'arabic' ? String(n) : m[1] === 'alphaLc' ? alpha(n) : m[1] === 'alphaUc' ? alpha(n).toUpperCase() : m[1] === 'romanLc' ? roman(n) : m[1] === 'romanUc' ? roman(n).toUpperCase() : String.fromCharCode((m[1] === 'greekUc' ? 912 : 944) + ((n - 1) % 24) + 1 + ((n - 1) % 24 >= 17 ? 1 : 0));
  return m[2] === 'Period' ? v + '.' : m[2] === 'ParenR' ? v + ')' : m[2] === 'ParenBoth' ? `(${v})` : v;
}
/** Κουκκίδα παραγράφου: null ή { char } ή { num }. */
export function bulletOf(para, def) {
  if (para.bullet === 'none') return null;
  if (para.bullet) return para.bullet;
  return def?.bullets ? { char: '•' } : null;
}

/**
 * Διάταξη κειμένου μέσα σε πλαίσιο w×h. Επιστρέφει { lines, height, scale, box:{x,y,w,h} }.
 * ctx: CanvasRenderingContext2D ή PdfContext (χρησιμοποιείται μόνο το measureText).
 */
export function layoutText(ctx, text, def, theme, w, h, { fit = true } = {}) {
  const [li, ti, ri, bi] = text.inset || [7.2, 3.6, 7.2, 3.6];
  const innerW = Math.max(4, w - li - ri); const innerH = Math.max(1, h - ti - bi);
  let res = flow(ctx, text, def, theme, text.wrap === false ? 1e6 : innerW, 1);
  if (fit && text.autofit === 'norm' && res.height > innerH + 0.5) {
    for (let k = 0.95; k >= 0.25; k -= 0.05) { res = flow(ctx, text, def, theme, text.wrap === false ? 1e6 : innerW, k); if (res.height <= innerH + 0.5) break; }
  }
  const anchor = text.anchor || 't';
  const y0 = ti + (anchor === 'ctr' ? (innerH - res.height) / 2 : anchor === 'b' ? innerH - res.height : 0);
  for (const ln of res.lines) {
    ln.y += y0; if (ln.bullet) ln.bullet.y = ln.y;
    const avail = (text.wrap === false ? ln.width : innerW) - ln.left;
    const off = ln.algn === 'ctr' ? (avail - ln.width) / 2 : ln.algn === 'r' ? avail - ln.width : 0;
    const base = li + ln.left + Math.max(text.wrap === false && ln.algn !== 'l' ? -1e6 : 0, off);
    if (ln.algn === 'just' && !ln.last && ln.frags.length > 1) {
      const gaps = ln.frags.filter((f) => /^\s+$/.test(f.t)).length; const extra = gaps ? (avail - ln.width) / gaps : 0; let acc = 0;
      for (const f of ln.frags) { f.x += li + ln.left + acc; if (/^\s+$/.test(f.t)) acc += extra; }
    } else for (const f of ln.frags) f.x += base;
    if (ln.bullet) ln.bullet.x += li;
  }
  return { lines: res.lines, height: res.height, scale: res.scale, inner: { x: li, y: ti, w: innerW, h: innerH }, needH: res.height + ti + bi };
}

function flow(ctx, text, def, theme, maxW, k) {
  const lines = []; let y = 0; const counters = [];
  const paras = text.paras?.length ? text.paras : [{ runs: [{ t: '' }] }];
  paras.forEach((para, pi) => {
    const lvl = para.lvl || 0; const ld = levelDefaults(def, lvl);
    const bul = bulletOf(para, def);
    counters.length = lvl + 1; if (bul?.num) counters[lvl] = counters[lvl] ? counters[lvl] + 1 : bul.start || 1; else counters[lvl] = 0;
    const marL = para.marL ?? ld.marL; const indent = para.indent ?? ld.indent;
    const lnSpc = (para.lnSpc ?? def?.lnSpc ?? 100) / 100; const lnPts = para.lnPts;
    const spcBef = (para.spcBef ?? (def?.bullets ? 10 : 0)) * k; const spcAft = (para.spcAft ?? 0) * k;
    const algn = para.algn || def?.algn || 'l';
    if (pi > 0 || spcBef) y += spcBef * (pi > 0 ? 1 : 0);
    // λέξεις με τη μορφή τους
    const toks = [];
    for (const r of para.runs) {
      const st = runStyle(r, para, def, theme);
      if (r.br) { toks.push({ br: true, st }); continue; }
      for (const part of String(r.t ?? '').split(/(\s+)/)) if (part) toks.push({ t: part, st, sp: /^\s+$/.test(part) });
    }
    const firstSt = para.runs.length ? runStyle(para.runs[0], para, def, theme) : runStyle({}, para, def, theme);
    const endSt = para.end ? runStyle(para.end, para, def, theme) : firstSt;
    const measure = (t, st) => { ctx.font = fontString(st, k); return ctx.measureText(t).width; };
    let line = null;
    const startLine = (first) => {
      const left = first ? (bul ? marL : marL + indent) : marL;
      line = { left: Math.max(0, left), frags: [], width: 0, maxSz: 0, algn, first, para: pi };
      if (first && bul) {
        const bst = { ...firstSt, ...(bul.font ? { font: bul.font } : {}), color: bul.color ? resolveColor(bul.color, theme) : firstSt.color, sz: firstSt.sz * ((bul.size || 100) / 100), b: bul.num ? firstSt.b : false, i: false, u: false, s: false };
        const t = bul.num ? numText(bul.num, counters[lvl]) : bul.char || '•';
        line.bullet = { t, st: bst, x: Math.max(0, marL + indent), k };
        line.maxSz = Math.max(line.maxSz, bst.sz);
      }
      lines.push(line);
    };
    const endLine = () => {
      // κενά στο τέλος δεν μετρούν στο πλάτος
      let wEnd = line.width; for (let i = line.frags.length - 1; i >= 0 && /^\s+$/.test(line.frags[i].t); i--) wEnd -= line.frags[i].w;
      line.width = Math.max(0, wEnd);
      if (!line.maxSz) line.maxSz = endSt.sz;
      const sz = line.maxSz * k; const lh = lnPts ? lnPts * k : sz * 1.2 * lnSpc;
      line.y = y + lh - sz * 0.28 * Math.min(1.2, lnSpc); line.h = lh; line.top = y; y += lh;
    };
    startLine(true);
    for (const tk of toks) {
      if (tk.br) { line.maxSz = Math.max(line.maxSz, tk.st.sz); endLine(); startLine(false); continue; }
      let wTok = measure(tk.t, tk.st); const avail = maxW - line.left;
      if (!tk.sp && line.width + wTok > avail && line.frags.some((f) => !/^\s+$/.test(f.t))) { endLine(); startLine(false); }
      if (tk.sp && !line.frags.length && !line.first) continue; // κενά στην αρχή γραμμής από αναδίπλωση
      // λέξη μεγαλύτερη από τη γραμμή: σπάσιμο σε χαρακτήρες
      let t = tk.t;
      while (!tk.sp && wTok > maxW - line.left && t.length > 1) {
        let n = t.length - 1; while (n > 1 && measure(t.slice(0, n), tk.st) > maxW - line.left - line.width) n--;
        const piece = t.slice(0, n); const pw = measure(piece, tk.st);
        line.frags.push({ t: piece, st: tk.st, x: line.width, w: pw, k }); line.width += pw; line.maxSz = Math.max(line.maxSz, tk.st.sz);
        endLine(); startLine(false); t = t.slice(n); wTok = measure(t, tk.st);
      }
      line.frags.push({ t, st: tk.st, x: line.width, w: wTok, k }); line.width += wTok; line.maxSz = Math.max(line.maxSz, tk.st.sz);
    }
    endLine(); line.last = true;
    y += spcAft;
  });
  return { lines, height: y, scale: k };
}

/** Σχεδίαση κειμένου που έχει ήδη διαταχθεί (συντεταγμένες σχετικές με το πάνω-αριστερό του πλαισίου). */
export function drawText(ctx, lay) {
  ctx.textBaseline = 'alphabetic';
  for (const ln of lay.lines) {
    if (ln.bullet) { const b = ln.bullet; ctx.font = fontString(b.st, b.k); ctx.fillStyle = b.st.color; ctx.fillText(b.t, b.x, ln.y); }
    for (const f of ln.frags) {
      if (!f.t || /^\s+$/.test(f.t) && !f.st.u && !f.st.s && !f.st.hl) continue;
      const st = f.st; const sz = st.sz * f.k; const yy = ln.y + (st.sup ? -st.sup / 100 * sz : 0);
      if (st.hl) { ctx.fillStyle = st.hl; ctx.fillRect(f.x, ln.y - sz * 0.92, f.w, sz * 1.18); }
      ctx.font = fontString(st.sup ? { ...st, sz: st.sz * 0.66 } : st, f.k); ctx.fillStyle = st.color;
      if (!/^\s+$/.test(f.t)) ctx.fillText(f.t, f.x, yy);
      const th = Math.max(0.6, sz / 18);
      if (st.u || st.link) ctx.fillRect(f.x, yy + sz * 0.12, f.w, th);
      if (st.s) ctx.fillRect(f.x, yy - sz * 0.3, f.w, th);
    }
  }
}
