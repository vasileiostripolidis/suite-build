// Άνοιγμα PDF ως επεξεργάσιμο έγγραφο («PDF Reflow» του Word): ανακατασκευή παραγράφων, επικεφαλίδων, λιστών,
// πινάκων, εικόνων, στοίχισης, γραμματοσειρών και επαναλαμβανόμενων κεφαλίδων/υποσέλιδων. Βασίζεται στο pdf.js (Apache-2.0).
import * as pdfjs from 'pdfjs-dist/build/pdf.min.mjs';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';

pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const BULLET = /^[•●▪■◦○◆►✓✔\-–—*·\uf0a7\uf0b7\uf0d8\uf076\uf0fc\ue000-\uf8ff]\s+/;
const BULLET0 = /^\s*[•●▪■◦○◆►✓✔\-–—*·\uf0a7\uf0b7\uf0d8\uf076\uf0fc\ue000-\uf8ff]\s*/;
const NUMBERED0 = /^\s*(?:\(?\d{1,3}[.)]|\(?[a-zα-ω][.)]|[ivxlc]{1,5}[.)])\s*/i;
const NUMBERED = /^(?:\(?\d{1,3}[.)]|\(?[a-zα-ω][.)]|[ivxlc]{1,5}[.)])\s+/i;
const median = (a) => { if (!a.length) return 0; const s = [...a].sort((x, y) => x - y); return s[Math.floor(s.length / 2)]; };

function fontInfo(page, name, cache) {
  if (cache.has(name)) return cache.get(name);
  let real = ''; try { const f = page.commonObjs.get(name); real = f?.name || f?.loadedName || ''; } catch { /* */ }
  const clean = real.replace(/^[A-Z]{6}\+/, '');
  const fam = clean.replace(/[-,](Bold|Italic|Oblique|BoldItalic|BoldOblique|Regular|Roman|Medium|Light|Semibold|SemiBold|Black|Book|MT|PS|PSMT).*$/i, '').replace(/(MT|PS|PSMT)$/, '').replace(/([a-z])([A-Z])/g, '$1 $2').trim();
  const info = { family: fam || '', bold: /bold|black|heavy|semibold|demi/i.test(clean), italic: /italic|oblique/i.test(clean) };
  cache.set(name, info); return info;
}
/** Θέσεις εικόνων της σελίδας (μέσω του πίνακα μετασχηματισμών του operator list). */
async function pageImages(page, viewH) {
  const ops = await page.getOperatorList(); const OPS = pdfjs.OPS; const out = []; const rules = []; out.rules = rules; const texts = []; out.texts = texts; let fill = '#000000'; const fstack = [];
  let ctm = [1, 0, 0, 1, 0, 0]; const stack = [];
  const mul = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i]; const a = ops.argsArray[i];
    if (fn === OPS.save) { stack.push(ctm); fstack.push(fill); } else if (fn === OPS.restore) { ctm = stack.pop() || ctm; fill = fstack.pop() || fill; }
    else if (fn === OPS.setFillRGBColor) fill = typeof a?.[0] === 'string' ? a[0] : fill;
    else if (fn === OPS.setFillGray || fn === OPS.setFillCMYKColor) fill = typeof a?.[0] === 'string' ? a[0] : fill;
    else if (fn === OPS.showText || fn === OPS.showSpacedText) { const g = a?.[0]; if (Array.isArray(g)) texts.push({ color: fill, text: g.map((x) => (x && typeof x === 'object' ? x.unicode || '' : '')).join('') }); }
    else if (fn === OPS.transform) ctm = mul(ctm, a);
    else if (fn === OPS.constructPath) {
      const mm = a[2]; if (!mm || mm.length < 4) continue;
      const pts = [[mm[0], mm[1]], [mm[2], mm[3]]].map(([x, y]) => [ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]]);
      const x0 = Math.min(pts[0][0], pts[1][0]); const x1 = Math.max(pts[0][0], pts[1][0]); const y0 = viewH - Math.max(pts[0][1], pts[1][1]); const y1 = viewH - Math.min(pts[0][1], pts[1][1]);
      if (y1 - y0 < 3 && x1 - x0 > 8) rules.push({ k: 'h', x0, x1, y: (y0 + y1) / 2 }); else if (x1 - x0 < 3 && y1 - y0 > 6) rules.push({ k: 'v', y0, y1, x: (x0 + x1) / 2 });
    }
    else if (fn === OPS.paintImageXObject || fn === OPS.paintInlineImageXObject || fn === OPS.paintImageXObjectRepeat) {
      const w = Math.hypot(ctm[0], ctm[1]); const h = Math.hypot(ctm[2], ctm[3]); if (w < 12 || h < 12) continue;
      const x = Math.min(ctm[4], ctm[4] + ctm[0]); const yTop = viewH - Math.max(ctm[5], ctm[5] + ctm[3]);
      let img = null; const id = a[0];
      try { img = fn === OPS.paintInlineImageXObject ? a[0] : await new Promise((res) => { const o = id.startsWith('g_') ? page.commonObjs : page.objs; o.get(id, res); }); } catch { img = null; }
      if (!img) continue;
      const src = imageToDataUrl(img); if (src) out.push({ kind: 'img', x, top: yTop, w, h, src });
    }
  }
  return out;
}
function imageToDataUrl(img) {
  try {
    const c = document.createElement('canvas'); const W = img.width || img.bitmap?.width; const H = img.height || img.bitmap?.height; if (!W || !H) return null;
    const k = Math.min(1, 1600 / Math.max(W, H)); c.width = Math.max(1, Math.round(W * k)); c.height = Math.max(1, Math.round(H * k)); const g = c.getContext('2d');
    if (img.bitmap) g.drawImage(img.bitmap, 0, 0, c.width, c.height);
    else if (img.data) {
      const id = g.createImageData(W, H); const d = img.data; const n = W * H;
      if (d.length >= n * 4) id.data.set(d.subarray(0, n * 4)); else if (d.length >= n * 3) { for (let i = 0; i < n; i++) { id.data[i * 4] = d[i * 3]; id.data[i * 4 + 1] = d[i * 3 + 1]; id.data[i * 4 + 2] = d[i * 3 + 2]; id.data[i * 4 + 3] = 255; } } else { for (let i = 0; i < n; i++) { const v = d[i] ?? 0; id.data[i * 4] = id.data[i * 4 + 1] = id.data[i * 4 + 2] = v; id.data[i * 4 + 3] = 255; } }
      if (k === 1) g.putImageData(id, 0, 0); else { const t = document.createElement('canvas'); t.width = W; t.height = H; t.getContext('2d').putImageData(id, 0, 0); g.drawImage(t, 0, 0, c.width, c.height); }
    } else return null;
    return c.toDataURL(img.data && img.data.length < W * H * 4 ? 'image/jpeg' : 'image/png', 0.9);
  } catch { return null; }
}
/** Τμήματα (κελιά), κείμενο και διαστάσεις μιας γραμμής από τα runs της. */
function finishLine(L) {
  L.runs.sort((a, b) => a.x - b.x); L.x1 = Math.max(...L.runs.map((r) => r.x + r.w)); L.size = median(L.runs.map((r) => r.size));
  // κελιά: μεγάλα κενά ανάμεσα σε τμήματα
  L.segs = []; let cur = null; let prevEnd = null;
  for (const r of L.runs) {
    if (!r.str.trim()) continue;
    const gap = prevEnd == null ? Infinity : r.x - prevEnd;
    if (!cur || gap > Math.max(r.size * 2.2, 18)) { cur = { x: r.x, runs: [] }; L.segs.push(cur); }
    else { const last = cur.runs[cur.runs.length - 1]; if (gap > r.size * 0.18 && last && !/\s$/.test(last.str) && !/^\s/.test(r.str)) cur.runs.push({ ...last, str: ' ' }); }
    cur.runs.push(r); prevEnd = r.x + r.w;
  }
  for (const s of L.segs) s.x1 = Math.max(...s.runs.map((r) => r.x + r.w));
  L.flat = L.segs.flatMap((s, k) => (k ? [{ ...s.runs[0], str: ' ' }, ...s.runs] : s.runs)); if (L.segs.length) { L.x0 = L.segs[0].x; L.x1 = L.segs[L.segs.length - 1].x1; }
  L.text = L.segs.map((s) => s.runs.map((r) => r.str).join('')).join('\t');
  L.bold = L.runs.every((r) => r.bold || !r.str.trim()); L.top = L.base - L.size;
  return L;
}
/** Γραμμές κειμένου μιας σελίδας. */
function pageLines(items, page, viewH, fonts) {
  const runs = [];
  for (const it of items) {
    if (!it.str || !it.transform) continue;
    const t = it.transform; const size = Math.hypot(t[2], t[3]) || Math.abs(t[3]) || 10; if (Math.abs(t[1]) > 0.01 * size && Math.abs(t[2]) > 0.01 * size) continue; // περιστραμμένο κείμενο
    const fi = fontInfo(page, it.fontName, fonts);
    runs.push({ x: t[4], base: viewH - t[5], w: it.width, size, str: it.str, ...fi, eol: it.hasEOL, color: it.color, link: null });
  }
  runs.sort((a, b) => a.base - b.base || a.x - b.x);
  const lines = [];
  for (const r of runs) {
    let L = lines.find((l) => Math.abs(l.base - r.base) < Math.max(2, r.size * 0.35) && r.x >= l.x0 - r.size * 2);
    if (!L) { L = { base: r.base, runs: [], x0: r.x }; lines.push(L); }
    L.runs.push(r); L.x0 = Math.min(L.x0, r.x);
  }
  for (const L of lines) {
    finishLine(L);
  }
  return lines.filter((l) => l.text.trim()).sort((a, b) => a.base - b.base);
}
/** Πίνακες με περιγράμματα: πλέγμα από οριζόντιες/κατακόρυφες γραμμές της σελίδας. */
function findGrids(rules) {
  const H = rules.filter((r) => r.k === 'h'); const V = rules.filter((r) => r.k === 'v');
  const items = [...H, ...V]; const parent = items.map((_, i) => i); const find = (i) => (parent[i] === i ? i : (parent[i] = find(parent[i])));
  H.forEach((h, i) => V.forEach((v, j) => { if (v.x >= h.x0 - 3 && v.x <= h.x1 + 3 && h.y >= v.y0 - 3 && h.y <= v.y1 + 3) parent[find(i)] = find(H.length + j); }));
  const groups = new Map(); items.forEach((it, i) => { const k = find(i); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(it); });
  const uniq = (a) => { const o = []; for (const v of a.sort((x, y) => x - y)) if (!o.length || v - o[o.length - 1] > 2.5) o.push(v); return o; };
  const out = [];
  for (const g of groups.values()) {
    const gh = g.filter((r) => r.k === 'h'); const gv = g.filter((r) => r.k === 'v');
    const ys = uniq(gh.map((r) => r.y).concat(gv.flatMap((r) => [r.y0, r.y1]))); const xs = uniq(gv.map((r) => r.x).concat(gh.flatMap((r) => [r.x0, r.x1])));
    if (ys.length < 2 || xs.length < 2 || gv.length < 2 || gh.length < 2) continue;
    if (ys.length === 2 && xs.length === 2) { out.push({ box: true, x0: xs[0], x1: xs[xs.length - 1], y0: ys[0], y1: ys[ys.length - 1], ys, xs, gv, gh }); continue; }
    out.push({ x0: xs[0], x1: xs[xs.length - 1], y0: ys[0], y1: ys[ys.length - 1], ys, xs, gv, gh });
  }
  return out;
}
function gridHtml(G, lines, body) {
  const R = G.ys.length - 1; const C = G.xs.length - 1;
  const cells = Array.from({ length: R }, () => Array.from({ length: C }, () => []));
  const idx = (arr, v) => { let k = 0; for (let i = 0; i < arr.length - 1; i++) if (v >= arr[i] - 1) k = i; return k; };
  for (const L of lines) for (const sg of L.segs) for (const r of sg.runs) { const cx = r.x + r.w / 2; const cy = r.base - r.size * 0.35; const ri = idx(G.ys, cy); const ci = idx(G.xs, cx); (cells[ri][ci].L ??= new Map()); const m = cells[ri][ci].L; if (!m.has(L)) m.set(L, []); m.get(L).push(r); }
  // συγχωνευμένα κελιά: λείπει το κατακόρυφο όριο στο ύψος της γραμμής
  const hasV = (x, y) => G.gv.some((v) => Math.abs(v.x - x) < 2.5 && y >= v.y0 - 1 && y <= v.y1 + 1);
  let h = '<table><tbody>';
  for (let ri = 0; ri < R; ri++) {
    const my = (G.ys[ri] + G.ys[ri + 1]) / 2; h += '<tr>';
    for (let ci = 0; ci < C;) {
      let span = 1; while (ci + span < C && !hasV(G.xs[ci + span], my)) span++;
      const parts = []; for (let k = ci; k < ci + span; k++) if (cells[ri][k].L) parts.push(...cells[ri][k].L.values());
      const paras = []; let cur = null; let prevBase = null;
      for (const rs of parts) { rs.sort((a, b) => a.x - b.x); const base = rs[0].base; if (!cur || base - prevBase > rs[0].size * 1.9) { cur = []; paras.push(cur); } else if (cur.length) { const last = cur[cur.length - 1]; if (/[-‐]$/.test(last.str)) last.str = last.str.replace(/[-‐]$/, ''); else cur.push({ ...last, str: ' ' }); } for (let i = 0; i < rs.length; i++) { if (i && rs[i].x - (rs[i - 1].x + rs[i - 1].w) > rs[i].size * 0.18 && !/\s$/.test(rs[i - 1].str)) cur.push({ ...rs[i - 1], str: ' ' }); cur.push(rs[i]); } prevBase = base; }
      const wpt = G.xs[ci + span] - G.xs[ci];
      h += `<td${span > 1 ? ` colspan="${span}"` : ''} colwidth="${Math.round(wpt * 96 / 72)}">${paras.length ? paras.map((p) => `<p>${runsHtml(p, body)}</p>`).join('') : '<p></p>'}</td>`;
      ci += span;
    }
    h += '</tr>';
  }
  return h + '</tbody></table>';
}
function runsHtml(runs, body) {
  let h = ''; let cur = null; let buf = '';
  const flush = () => { if (!buf) return; let x = esc(buf); const st = []; if (cur.family && cur.family !== body.family) st.push(`font-family:'${esc(cur.family)}'`); if (Math.abs(cur.size - body.size) > 0.6) st.push(`font-size:${(Math.round(cur.size * 2) / 2)}pt`); if (cur.color && !/^#0{6}$/i.test(cur.color) && /^#[0-9a-f]{6}$/i.test(cur.color)) st.push(`color:${cur.color}`); if (st.length) x = `<span style="${st.join(';')}">${x}</span>`; if (cur.italic) x = `<em>${x}</em>`; if (cur.bold) x = `<strong>${x}</strong>`; if (cur.link) x = `<a href="${esc(cur.link)}">${x}</a>`; h += x; buf = ''; };
  for (const r of runs) { const k = [r.family, Math.round(r.size * 2), r.bold, r.italic, r.color, r.link].join('|'); if (cur && cur.k !== k) flush(); cur = { ...r, k }; buf += r.str; }
  if (cur) flush();
  return h;
}

/** Χρώμα κάθε τμήματος κειμένου: ευθυγράμμιση των τμημάτων με τη σειρά των εντολών σχεδίασης κειμένου. */
function colorItems(items, texts) {
  const chars = []; for (const t of texts) for (const ch of t.text) if (ch.trim()) chars.push({ ch, color: t.color });
  let k = 0;
  for (const it of items) {
    const s = (it.str || '').replace(/\s+/g, ''); if (!s) continue;
    let pos = -1; for (let j = k; j < Math.min(chars.length, k + 400); j++) { if (chars[j].ch === s[0] && (s.length < 2 || chars[j + 1]?.ch === s[1])) { pos = j; break; } }
    if (pos < 0) continue; it.color = chars[pos].color; k = pos + s.length;
  }
}
let ocrWorker = null;
/** OCR μιας σελίδας με το tesseract.js (ελληνικά + αγγλικά, τοπικά). Επιστρέφει «τμήματα κειμένου» όπως του pdf.js. */
async function ocrPage(page, vp, onPct) {
  const scale = 2.5; const v2 = page.getViewport({ scale }); const c = document.createElement('canvas'); c.width = Math.ceil(v2.width); c.height = Math.ceil(v2.height);
  await page.render({ canvasContext: c.getContext('2d'), viewport: v2 }).promise;
  if (!ocrWorker) {
    const T = await import('tesseract.js'); const base = new URL('tess/', location.href).href;
    ocrWorker = await T.createWorker(['ell', 'eng'], 1, { workerPath: base + 'worker.min.js', corePath: base, langPath: base, workerBlobURL: false, gzip: true, logger: (m) => { if (m.status === 'recognizing text') onPct?.(Math.round(m.progress * 100)); } });
  }
  const { data } = await ocrWorker.recognize(c, {}, { blocks: true });
  const items = []; const lines = [];
  for (const b of data.blocks || []) for (const par of b.paragraphs || []) for (const ln of par.lines || []) lines.push(ln);
  const rowH = (ln) => ln.rowAttributes?.row_height || (ln.bbox.y1 - ln.bbox.y0);
  const med = median(lines.map(rowH)) || 1;
  for (const ln of lines) {
    // μέγεθος σχετικά με τη συνηθέστερη γραμμή (= 11 pt), στρογγυλεμένο σε μισές μονάδες
    const size = Math.max(7, Math.min(48, Math.round((rowH(ln) / med) * 11 * 2) / 2)); const base = (ln.baseline?.y0 ?? ln.bbox.y1) / scale;
    for (const w of ln.words || []) {
      if (!w.text?.trim() || w.confidence < 25) continue; const x = w.bbox.x0 / scale;
      let t = w.text; if (/[\u0370-\u03ff]/.test(t)) t = t.replace(/\u00b5/g, 'μ').replace(/\u1f4d|\u1f49/g, 'Ο');
      items.push({ str: t, transform: [size, 0, 0, size, x, vp.height - base], width: (w.bbox.x1 - w.bbox.x0) / scale, fontName: 'ocr', hasEOL: false });
    }
  }
  return items;
}

/** Σελίδες με στήλες: οι γραμμές της δεξιάς στήλης μεταφέρονται (εικονικά) κάτω από την αριστερή, ώστε η ροή να διαβάζεται σωστά. */
function columnize(pg) {
  const L = pg.lines.filter((l) => l.text.trim()); if (L.length < 10) return;
  const x0 = Math.min(...L.map((l) => l.x0)); const x1 = Math.max(...L.map((l) => l.x1)); const W = x1 - x0; if (W < 200) return;
  let best = null;
  for (let x = x0 + W * 0.3; x <= x0 + W * 0.7; x += 2) {
    const segs = L.flatMap((l) => l.runs.filter((r) => r.str.trim())).map((r) => ({ x: r.x, x1: r.x + r.w })); const cross = segs.filter((sg) => sg.x < x - 2 && sg.x1 > x + 2).length; const left = segs.filter((sg) => sg.x1 <= x + 2).length; const right = segs.filter((sg) => sg.x >= x - 2).length;
    if (left >= 6 && right >= 6 && cross <= Math.max(1, L.length * 0.12)) {
      // πραγματικές στήλες: πολλές γραμμές κειμένου και στις δύο πλευρές, που γεμίζουν το πλάτος της στήλης και τρέχουν παράλληλα
      const lw = x - x0; const rw = x1 - x; const lLines = L.filter((l) => l.x0 < x && l.runs.some((r) => r.x + r.w <= x + 2 && r.str.trim())); const rLines = L.filter((l) => l.x1 > x && l.runs.some((r) => r.x >= x - 2 && r.str.trim()));
      const fullL = lLines.filter((l) => Math.min(l.x1, x) - l.x0 > lw * 0.6).length; const fullR = rLines.filter((l) => l.x1 - Math.max(l.x0, x) > rw * 0.6).length;
      const ov = Math.min(Math.max(...lLines.map((l) => l.base)), Math.max(...rLines.map((l) => l.base))) - Math.max(Math.min(...lLines.map((l) => l.top)), Math.min(...rLines.map((l) => l.top)));
      if (fullL >= 5 && fullR >= 5 && ov > 100) { const score = Math.min(left, right) - cross * 3; if (!best || score > best.score) best = { x, score }; }
    }
  }
  if (!best) return;
  const mid = best.x;
  // γραμμές που ενώθηκαν πάνω από το διάκενο των στηλών: χωρίζονται σε δύο
  const split = [];
  for (const l of pg.lines) {
    const lr = l.runs.filter((r) => r.x + r.w / 2 < mid); const rr = l.runs.filter((r) => r.x + r.w / 2 >= mid);
    if (lr.some((r) => r.str.trim()) && rr.some((r) => r.str.trim())) {
      for (const part of [lr, rr]) split.push(finishLine({ base: l.base, runs: part, x0: part[0].x }));
    } else split.push(l);
  }
  pg.lines = split; const sorted = [...pg.lines].sort((a, b) => a.top - b.top);
  // περιοχές: διαδοχικές γραμμές στηλών ανάμεσα σε γραμμές πλήρους πλάτους
  let shift = 0; let region = []; const out = [];
  const flush = () => {
    if (!region.length) return;
    const left = region.filter((l) => l.x0 < mid); const right = region.filter((l) => l.x0 >= mid);
    const rTop = Math.min(...region.map((l) => l.top)); const leftBottom = left.length ? Math.max(...left.map((l) => l.base)) : rTop;
    for (const l of left) { l.top += shift; l.base += shift; }
    const rShift = right.length ? leftBottom - Math.min(...right.map((l) => l.top)) + 14 : 0;
    const dx = right.length && left.length ? Math.min(...right.map((l) => l.x0)) - Math.min(...left.map((l) => l.x0)) : 0;
    for (const l of right) { l.top += shift + rShift; l.base += shift + rShift; l.colShift = true; l.x0 -= dx; l.x1 -= dx; for (const sg of l.segs) { sg.x -= dx; sg.x1 -= dx; } for (const r of l.runs) r.x -= dx; }
    for (const im of pg.imgs) if (im.top >= rTop - 2 && im.top <= Math.max(...region.map((l) => l.base)) && im.x >= mid) { im.top += shift + rShift; }
    shift += rShift; region = [];
  };
  for (const l of sorted) { if (l.x0 < mid - 3 && l.x1 > mid + 3) { flush(); l.top += shift; l.base += shift; out.push(l); } else region.push(l); }
  flush();
  pg.columns = true;
}

export async function pdfToDoc(data, onProgress, opts = {}) {
  let ocrUsed = false;
  const doc = await pdfjs.getDocument({ data: new Uint8Array(data), isEvalSupported: false, disableFontFace: true, useSystemFonts: true }).promise;
  const pages = []; const fonts = new Map();
  for (let p = 1; p <= doc.numPages; p++) {
    onProgress?.(p, doc.numPages);
    const page = await doc.getPage(p); const vp = page.getViewport({ scale: 1 });
    await page.getOperatorList().catch(() => null); // φορτώνει τις γραμματοσειρές (ονόματα) στο commonObjs
    const tc = await page.getTextContent();
    let imgs = []; try { imgs = await pageImages(page, vp.height); } catch { /* */ }
    colorItems(tc.items, imgs.texts || []);
    let items = tc.items;
    // σαρωμένη σελίδα (εικόνα χωρίς κείμενο): αναγνώριση κειμένου (OCR) τοπικά
    const textChars = items.reduce((a, i) => a + (i.str || '').trim().length, 0);
    const bigImg = imgs.some((im) => im.w * im.h > vp.width * vp.height * 0.35);
    if (textChars < 15 && bigImg && opts.ocr !== false) {
      try { const o = await ocrPage(page, vp, (pct) => onProgress?.(p, doc.numPages, pct)); if (o.length) { items = o; imgs = imgs.filter((im) => im.w * im.h <= vp.width * vp.height * 0.35); ocrUsed = true; } } catch (e) { console.warn('ocr', e); }
    }
    const lines = pageLines(items, page, vp.height, fonts);
    // σύνδεσμοι
    try { for (const an of await page.getAnnotations()) { if (an.subtype !== 'Link' || !an.url) continue; const [x1, y1, x2, y2] = an.rect; for (const L of lines) for (const r of L.runs) { const cx = r.x + r.w / 2; const cy = r.base - r.size * 0.3; if (cx >= x1 - 1 && cx <= x2 + 1 && cy >= vp.height - y2 - 2 && cy <= vp.height - y1 + 2) r.link = an.url; } } } catch { /* */ }
    pages.push({ w: vp.width, h: vp.height, lines, imgs, grids: findGrids(imgs.rules || []).filter((g) => !g.box) });
  }
  // επαναλαμβανόμενες κεφαλίδες/υποσέλιδα
  const norm = (t) => t.replace(/\d+/g, '#').trim();
  const hdr = new Map(); const ftr = new Map();
  for (const pg of pages) { const top = pg.lines.filter((l) => l.base < pg.h * 0.09); const bot = pg.lines.filter((l) => l.top > pg.h * 0.91); for (const l of top) hdr.set(norm(l.text), (hdr.get(norm(l.text)) || 0) + 1); for (const l of bot) ftr.set(norm(l.text), (ftr.get(norm(l.text)) || 0) + 1); }
  const rep = (m) => new Set([...m].filter(([, c]) => pages.length >= 2 && c >= Math.max(2, pages.length * 0.6)).map(([k]) => k));
  const H = rep(hdr); const F = rep(ftr); let headerText = null; let footerText = null;
  for (const pg of pages) pg.lines = pg.lines.filter((l) => { const k = norm(l.text); if (l.base < pg.h * 0.09 && H.has(k)) { headerText = headerText ?? l; return false; } if (l.top > pg.h * 0.91 && F.has(k)) { footerText = footerText ?? l; return false; } return true; });
  // σώμα: συνηθέστερο μέγεθος/γραμματοσειρά
  const all = pages.flatMap((p) => p.lines);
  const sizes = all.flatMap((l) => l.runs.map((r) => Math.round(r.size * 2) / 2)); const fams = new Map(); all.forEach((l) => l.runs.forEach((r) => fams.set(r.family, (fams.get(r.family) || 0) + r.str.length)));
  const bodySize = (() => { const c = new Map(); sizes.forEach((s) => c.set(s, (c.get(s) || 0) + 1)); return [...c].sort((a, b) => b[1] - a[1])[0]?.[0] || 11; })();
  const body = { size: bodySize, family: [...fams].sort((a, b) => b[1] - a[1])[0]?.[0] || '' };
  const headingSizes = [...new Set(sizes.filter((s) => s >= bodySize * 1.18))].sort((a, b) => b - a);
  const out = [];
  for (const pg of pages) {
    columnize(pg);
    const left = median(pg.lines.map((l) => l.x0)); const right = Math.max(...pg.lines.map((l) => l.x1), left + 1, pg.columns ? 0 : pg.w - left); const mid = (left + right) / 2;
    // πίνακες: διαδοχικές γραμμές με ≥2 στοιχισμένα κελιά
    const blocks = []; let i = 0;
    for (const G of pg.grids) {
      const inG = pg.lines.filter((l) => l.base - l.size * 0.35 > G.y0 && l.base - l.size * 0.35 < G.y1 && l.x0 >= G.x0 - 4 && l.x1 <= G.x1 + 4);
      if (!inG.length) continue; G.lines = inG; pg.lines = pg.lines.filter((l) => !inG.includes(l)); blocks.push({ kind: 'grid', top: G.y0, G });
    }
    while (i < pg.lines.length) {
      const L = pg.lines[i];
      const segTxt = (sg) => sg.runs.map((r) => r.str).join('').trim(); const marker = (l) => l.segs.length >= 2 && (BULLET0.test(segTxt(l.segs[0])) && segTxt(l.segs[0]).length <= 2 || /^(?:\(?\d{1,3}[.)]|\(?[a-zα-ω][.)]|[ivxlc]{1,5}[.)])$/i.test(segTxt(l.segs[0])));
      if (L.segs.length >= 2 && !marker(L)) {
        let j = i + 1; const cols = L.segs.map((s) => s.x);
        while (j < pg.lines.length && pg.lines[j].segs.length >= 2 && pg.lines[j].segs.filter((s) => cols.some((c) => Math.abs(c - s.x) < 8)).length >= Math.min(2, pg.lines[j].segs.length) && pg.lines[j].top - pg.lines[j - 1].base < L.size * 2.6) { pg.lines[j].segs.forEach((s) => { if (!cols.some((c) => Math.abs(c - s.x) < 8)) cols.push(s.x); }); j++; }
        if (j - i >= 2) { cols.sort((a, b) => a - b); blocks.push({ kind: 'table', top: L.top, rows: pg.lines.slice(i, j).map((l) => { const cells = cols.map(() => []); for (const s of l.segs) { let k = 0; for (let c = 0; c < cols.length; c++) if (s.x >= cols[c] - 8) k = c; cells[k].push(...s.runs); } return cells; }) }); i = j; continue; }
      }
      blocks.push({ kind: 'line', top: L.top, L }); i++;
    }
    for (const im of pg.imgs) blocks.push({ kind: 'img', top: im.top, im });
    blocks.sort((a, b) => a.top - b.top);
    // παράγραφοι
    let para = null;
    const flushP = () => { if (!para) return; out.push(para.html()); para = null; };
    for (const b of blocks) {
      if (b.kind === 'img') { flushP(); const w = Math.round(b.im.w * (96 / 72)); const h = Math.round(b.im.h * (96 / 72)); const center = Math.abs(b.im.x + b.im.w / 2 - mid) < 20; out.push(`<p${center ? ' style="text-align:center"' : ''}><img src="${b.im.src}" width="${w}" height="${h}"></p>`); continue; }
      if (b.kind === 'grid') { flushP(); out.push(gridHtml(b.G, b.G.lines, body)); continue; }
      if (b.kind === 'table') { flushP(); out.push('<table><tbody>' + b.rows.map((r) => '<tr>' + r.map((c) => `<td><p>${runsHtml(c, body) || ''}</p></td>`).join('') + '</tr>').join('') + '</tbody></table>'); continue; }
      const L = b.L; const text = L.text.replace(/\t/g, ' ');
      const sz = Math.round(L.size * 2) / 2; const hLevel = headingSizes.indexOf(sz) + 1;
      const centered = Math.abs((L.x0 + L.x1) / 2 - mid) < 6 && L.x0 - left > 20;
      const rightAl = !centered && Math.abs(L.x1 - right) < 4 && L.x0 - left > 40;
      const bullet = BULLET.test(text) || (L.segs.length >= 2 && BULLET0.test(L.segs[0].runs.map((r) => r.str).join('').trim()) && L.segs[0].runs.map((r) => r.str).join('').trim().length <= 2); const num = !bullet && NUMBERED.test(text);
      const isHeading = (hLevel > 0 && hLevel <= 4 && text.length < 160) || (L.bold && text.length < 90 && !/[.,;:]$/.test(text.trim()) && sz >= body.size);
      const prev = para && para.last;
      const gap = prev ? L.top - prev.base : 0; const lh = prev ? prev.size * 1.6 : 0;
      const cont = para && !para.heading && !isHeading && !bullet && !num && para.kind === 'p' && gap < lh && Math.abs(sz - para.size) < 1 && (Math.abs(L.x0 - para.x0) < 6 || (para.lines === 1 && L.x0 < para.x0)) && !centered && para.align !== 'center';
      const contList = para && (para.kind === 'ul' || para.kind === 'ol') && !bullet && !num && !isHeading && gap < lh && L.x0 > para.x0 + 4;
      if (cont || contList) { const lastRun = para.runs[para.runs.length - 1]; if (lastRun && /[-‐]$/.test(lastRun.str) && /^[a-zα-ωά-ώ]/.test(L.flat[0]?.str || '')) lastRun.str = lastRun.str.replace(/[-‐]$/, ''); else para.runs.push({ ...L.flat[0], str: ' ' }); para.runs.push(...L.flat); para.last = L; para.lines++; if (para.lines === 2 && L.x0 < para.x0 - 4) { para.indent = para.x0 - L.x0; para.x0 = L.x0; } continue; }
      flushP();
      const kind = bullet ? 'ul' : num ? 'ol' : 'p';
      const runs = L.flat.map((r) => ({ ...r })); if (kind !== 'p') { runs[0].str = runs[0].str.replace(kind === 'ul' ? BULLET0 : NUMBERED0, ''); while (runs.length > 1 && !runs[0].str.trim()) runs.shift(); runs[0].str = runs[0].str.replace(/^\s+/, ''); }
      para = { kind, runs, last: L, lines: 1, x0: L.x0, size: sz, heading: isHeading, align: centered ? 'center' : rightAl ? 'right' : '', indent: 0, gapBefore: prev ? gap : 0,
        html() {
          const content = runsHtml(this.runs.map((r) => (this.heading ? { ...r, bold: false, size: body.size } : r)), body).trim();
          const st = []; if (this.align) st.push(`text-align:${this.align}`); if (this.indent > 4) st.push(`text-indent:${Math.round(this.indent)}pt`); if (this.kind === 'p' && this.x0 - left > 18 && !this.align) st.push(`margin-left:${Math.round(this.x0 - left)}pt`);
          const sa = st.length ? ` style="${st.join(';')}"` : '';
          if (this.heading) { const lvl = Math.max(1, Math.min(4, headingSizes.indexOf(this.size) + 1 || (this.size > body.size ? 2 : 3))); return `<h${lvl}${sa}>${content}</h${lvl}>`; }
          if (this.kind !== 'p') { const lv = Math.max(0, Math.round((this.x0 - left - 18) / 36)); return `<${this.kind}><li><p${lv ? ` style="margin-left:${lv * 36}pt"` : ''}>${content}</p></li></${this.kind}>`; }
          return `<p${sa}>${content}</p>`;
        } };
      // ευθυγραμμισμένο κείμενο: αν το σώμα είναι πλήρως στοιχισμένο
      if (!para.align && Math.abs(L.x1 - right) < 3 && L.x0 - left < 3 && text.length > 60) para.justify = true;
    }
    flushP();
    if (pg !== pages[pages.length - 1]) out.push('\u0000PB');
  }
  // συγχώνευση διαδοχικών λιστών, αφαίρεση αλλαγών σελίδας μέσα σε ροή (όπως το Word: συνεχής ροή)
  let html = out.join('').replace(/<\/(ul|ol)><\1>/g, '').replace(/\u0000PB/g, '');
  if (!html.trim()) html = '<p>Το PDF δεν περιέχει κείμενο που μπορεί να εξαχθεί (ίσως είναι σαρωμένο).</p>';
  const toHF = (l) => (l ? { left: '', center: esc(l.text.replace(/\t/g, ' ')).replace(/\b\d+\b/, '{page}'), right: '' } : null);
  const first = pages[0];
  const marginL = first ? median(first.lines.map((l) => l.x0)) : 72; const marginT = first?.lines[0]?.top ?? 72;
  return { html, page: { w: Math.round((first?.w || 595) * 20), h: Math.round((first?.h || 842) * 20), landscape: (first?.w || 0) > (first?.h || 1), margins: { l: Math.round(marginL * 20), r: Math.round(marginL * 20), t: Math.round(Math.max(36, marginT) * 20), b: Math.round(Math.max(36, marginT) * 20) }, header: toHF(headerText), footer: toHF(footerText), bodySize: body.size, bodyFont: body.family }, pages: doc.numPages, ocr: ocrUsed };
}
