// Διάταξη σελίδας και σελιδοποίηση (χωρίς DOM).
// Ρυθμίσεις (sheet.props.page): { orientation, paper, margins:{l,r,t,b,h,f} σε ίντσες, scale, fitW, fitH,
//   centerH, centerV, gridlines, headings, header:{l,c,r}, footer:{l,c,r}, firstPage, order:'down'|'over', bw }
// Περιοχή εκτύπωσης / τίτλοι: καθορισμένα ονόματα _xlnm.Print_Area / _xlnm.Print_Titles (όπως στο Excel).
// Χειροκίνητες αλλαγές σελίδας: sheet.props.rowBreaks / colBreaks (δείκτης της πρώτης γραμμής/στήλης της νέας σελίδας).

/** Μεγέθη χαρτιού σε στιγμές (pt) και κωδικοί Excel. */
export const PAPERS = {
  A4: { w: 595.28, h: 841.89, code: 9, name: 'A4 (21 × 29,7 εκ.)' },
  A3: { w: 841.89, h: 1190.55, code: 8, name: 'A3 (29,7 × 42 εκ.)' },
  A5: { w: 419.53, h: 595.28, code: 11, name: 'A5 (14,8 × 21 εκ.)' },
  Letter: { w: 612, h: 792, code: 1, name: 'Letter (21,59 × 27,94 εκ.)' },
  Legal: { w: 612, h: 1008, code: 5, name: 'Legal (21,59 × 35,56 εκ.)' },
  B5: { w: 498.9, h: 708.66, code: 13, name: 'B5 (17,6 × 25 εκ.)' },
};
export const paperByCode = (n) => Object.keys(PAPERS).find((k) => PAPERS[k].code === +n) || 'A4';
export const MARGINS = {
  normal: { name: 'Κανονικά', l: 0.7, r: 0.7, t: 0.75, b: 0.75, h: 0.3, f: 0.3 },
  wide: { name: 'Φαρδιά', l: 1, r: 1, t: 1, b: 1, h: 0.5, f: 0.5 },
  narrow: { name: 'Στενά', l: 0.25, r: 0.25, t: 0.75, b: 0.75, h: 0.3, f: 0.3 },
};
export const DEFAULT_PAGE = { orientation: 'portrait', paper: 'A4', margins: { l: 0.7, r: 0.7, t: 0.75, b: 0.75, h: 0.3, f: 0.3 }, scale: 100, fitW: null, fitH: null, centerH: false, centerV: false, gridlines: false, headings: false, header: { l: '', c: '', r: '' }, footer: { l: '', c: '', r: '' }, firstPage: null, order: 'down', bw: false };
export function pageSetup(sh) {
  const p = sh.props.page || {};
  return { ...DEFAULT_PAGE, ...p, margins: { ...DEFAULT_PAGE.margins, ...(p.margins || {}) }, header: { ...DEFAULT_PAGE.header, ...(p.header || {}) }, footer: { ...DEFAULT_PAGE.footer, ...(p.footer || {}) } };
}
/** Διαστάσεις σελίδας σε px (96 dpi) με τον προσανατολισμό. */
export function pageSize(ps) { const p = PAPERS[ps.paper] || PAPERS.A4; const w = p.w * 4 / 3; const h = p.h * 4 / 3; return ps.orientation === 'landscape' ? { w: h, h: w } : { w, h }; }

/**
 * Σελιδοποίηση μιας περιοχής.
 * sizes: { colW(c)→px, rowH(r)→px } (0 = κρυφή) · area: {r1,c1,r2,c2} · titles: { rows:[r1,r2]|null, cols:[c1,c2]|null }
 * breaks: { rows:Set, cols:Set } · Επιστρέφει { scale, pages:[{r1,r2,c1,c2}], cols:[[c1,c2]], rows:[[r1,r2]] }
 */
export function paginate(ps, sizes, area, titles = {}, breaks = {}) {
  const { w: PW, h: PH } = pageSize(ps); const m = ps.margins;
  const availW = PW - (m.l + m.r) * 96; const availH = PH - (m.t + m.b) * 96;
  const hdr = ps.headings ? { w: 36, h: 20 } : { w: 0, h: 0 };
  const sum = (a, b, f) => { let s = 0; for (let i = a; i <= b; i++) s += f(i); return s; };
  const tW = titles.cols ? sum(titles.cols[0], titles.cols[1], sizes.colW) : 0; const tH = titles.rows ? sum(titles.rows[0], titles.rows[1], sizes.rowH) : 0;
  const fit = ps.fitW != null || ps.fitH != null;
  const split = (a, b, size, avail, brk, titleSize, scale) => {
    const bands = []; let start = a; let used = 0; const room = Math.max(1, avail / scale - titleSize);
    for (let i = a; i <= b; i++) {
      const s = size(i); const forced = !fit && brk?.has(i) && i > start;
      if (forced || (used + s > room && i > start && s > 0)) { bands.push([start, i - 1]); start = i; used = 0; }
      used += s;
    }
    bands.push([start, b]); return bands;
  };
  const run = (scale) => {
    const cols = split(area.c1, area.c2, sizes.colW, availW - hdr.w * scale, breaks.cols, tW, scale);
    const rows = split(area.r1, area.r2, sizes.rowH, availH - hdr.h * scale, breaks.rows, tH, scale);
    return { cols, rows };
  };
  let scale = Math.max(0.1, Math.min(4, (ps.scale || 100) / 100));
  if (fit) {
    const ok = (s) => { const r = run(s); return (!ps.fitW || r.cols.length <= ps.fitW) && (!ps.fitH || r.rows.length <= ps.fitH); };
    if (ok(1)) scale = 1;
    else { let lo = 0.1; let hi = 1; for (let k = 0; k < 30; k++) { const mid = (lo + hi) / 2; if (ok(mid)) lo = mid; else hi = mid; } scale = Math.floor(lo * 100) / 100 || 0.1; }
  }
  const { cols, rows } = run(scale); const pages = [];
  if (ps.order === 'over') { for (const rr of rows) for (const cc of cols) pages.push({ r1: rr[0], r2: rr[1], c1: cc[0], c2: cc[1] }); }
  else for (const cc of cols) for (const rr of rows) pages.push({ r1: rr[0], r2: rr[1], c1: cc[0], c2: cc[1] });
  return { scale, pages, cols, rows };
}

/* ---------- κεφαλίδες/υποσέλιδα ---------- */
/** Κείμενο Excel (&L&C&R, &P, &N, &D, &T, &F, &A, &B, &I, &U, &"γραμματοσειρά,στυλ", &nn) → { l, c, r } με τμήματα. */
export function splitHF(s) {
  const out = { l: '', c: '', r: '' }; let cur = 'c'; let i = 0; s = String(s || '');
  while (i < s.length) {
    if (s[i] === '&' && /[LCR]/.test(s[i + 1] || '')) { cur = s[i + 1].toLowerCase(); i += 2; continue; }
    if (s[i] === '&' && s[i + 1] === '&') { out[cur] += '&&'; i += 2; continue; }
    out[cur] += s[i++];
  }
  return out;
}
export const joinHF = (o) => ['l', 'c', 'r'].filter((k) => o?.[k]).map((k) => `&${k.toUpperCase()}${o[k]}`).join('');
/** Τμήματα με μορφή: [{ text, b, i, u, size, font }] αφού αντικατασταθούν τα πεδία. ctx: { page, pages, date, time, file, sheet, path } */
export function hfRuns(s, ctx, base = { size: 11 }) {
  const runs = []; let st = { ...base }; let buf = '';
  const flush = () => { if (buf) { runs.push({ text: buf, ...st }); buf = ''; } };
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]; if (ch !== '&') { buf += ch; continue; }
    const n = s[i + 1]; if (n == null) break;
    if (n === '&') { buf += '&'; i++; continue; }
    if (n === '"') { const j = s.indexOf('"', i + 2); if (j < 0) break; flush(); const [font, style = ''] = s.slice(i + 2, j).split(','); st = { ...st, font: font && font !== '-' ? font : st.font, b: /bold|έντονα/i.test(style), i: /italic|πλάγια/i.test(style) }; i = j; continue; }
    if (/\d/.test(n)) { let j = i + 1; while (/\d/.test(s[j] || '')) j++; flush(); st = { ...st, size: +s.slice(i + 1, j) }; i = j - 1; continue; }
    const fld = { P: ctx.page, N: ctx.pages, D: ctx.date, T: ctx.time, F: ctx.file, A: ctx.sheet, Z: ctx.path || '' }[n];
    if (fld !== undefined) { buf += String(fld ?? ''); i++; if (n === 'P' && /[+-]\d/.test(s.slice(i + 1, i + 3))) { const m = /^([+-]\d+)/.exec(s.slice(i + 1)); buf = buf.slice(0, -String(fld).length) + String(ctx.page + +m[1]); i += m[1].length; } continue; }
    if (n === 'B' || n === 'I' || n === 'U' || n === 'S') { flush(); const k = { B: 'b', I: 'i', U: 'u', S: 's' }[n]; st = { ...st, [k]: !st[k] }; i++; continue; }
    if (n === 'K') { flush(); const hex = s.slice(i + 2, i + 8); if (/^[0-9a-f]{6}$/i.test(hex)) { st = { ...st, color: '#' + hex }; i += 7; } else i++; continue; }
    if (/[GEXY]/.test(n)) { i++; continue; }
    buf += '&';
  }
  flush(); return runs;
}
/** Έτοιμες κεφαλίδες/υποσέλιδα (όπως η λίστα του Excel). */
export const HF_PRESETS = [
  ['', '(κανένα)'], ['Σελίδα &P', 'Σελίδα 1'], ['Σελίδα &P από &N', 'Σελίδα 1 από ?'], ['&A', 'Όνομα φύλλου'], ['&F', 'Όνομα αρχείου'], ['&A, Σελίδα &P', 'Φύλλο, σελίδα 1'], ['&D', 'Ημερομηνία'], ['&F, Σελίδα &P', 'Αρχείο, σελίδα 1'],
];
