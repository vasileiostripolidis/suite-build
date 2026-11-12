// Σελίδες εκτύπωσης: ποια περιοχή, σελιδοποίηση και σχεδίαση κάθε σελίδας (κεφαλίδες, τίτλοι, πλέγμα, γραφήματα).
// Η ίδια σχεδίαση χρησιμοποιείται για προεπισκόπηση (canvas), εκτύπωση (εικόνες) και PDF (PdfContext).
import { pageSetup, pageSize, paginate, hfRuns } from '../core/print.js';
import { parseRange, MAX_ROWS, MAX_COLS, colName } from '../engine/address.js';
import { geom, drawRegion } from '../ui/grid.js';
import { renderChart } from '../charts/render.js';
import { resolve as resolveChart } from '../charts/model.js';
import { drawShapeCanvas } from '../core/shapes.js';
import { mediaCanvas, shapeText } from '../ui/shapes.js';

/** Περιοχές από τύπο ονόματος («'Φ'!$A$1:$D$9,'Φ'!$F$1:$G$4») */
export function refsOf(formula) {
  const out = []; if (!formula) return out;
  for (const part of String(formula).replace(/^=/, '').split(/,(?=(?:[^']*'[^']*')*[^']*$)/)) {
    const m = /^(?:(?:'(?:[^']|'')+'|[^!]+)!)?(.+)$/.exec(part.trim()); if (!m) continue;
    const g = parseRange(m[1].replace(/\$/g, '').toUpperCase()); if (g) out.push(g);
  }
  return out;
}
export const printAreaOf = (wb, si) => refsOf(wb.names.get(si + '!_xlnm.print_area')?.formula);
export function printTitlesOf(wb, si) {
  const out = {}; for (const g of refsOf(wb.names.get(si + '!_xlnm.print_titles')?.formula)) { if (g.c1 === 0 && g.c2 === MAX_COLS - 1) out.rows = [g.r1, g.r2]; else if (g.r1 === 0 && g.r2 === MAX_ROWS - 1) out.cols = [g.c1, g.c2]; }
  return out;
}
/** Χρησιμοποιούμενη περιοχή μαζί με τα γραφήματα. */
function usedArea(wb, si) {
  const sh = wb.sheets[si]; let u = sh.usedRange(); const G = geom(sh);
  for (const ch of [...(sh.charts || []), ...(sh.shapes || [])]) {
    const x2 = G.cols.pos(ch.anchor.c) + (ch.anchor.dx || 0) + ch.w; const y2 = G.rows.pos(ch.anchor.r) + (ch.anchor.dy || 0) + ch.h;
    const c2 = G.cols.index(x2); const r2 = G.rows.index(y2); const g = { r1: ch.anchor.r, c1: ch.anchor.c, r2, c2 };
    u = u ? { r1: Math.min(u.r1, g.r1), c1: Math.min(u.c1, g.c1), r2: Math.max(u.r2, g.r2), c2: Math.max(u.c2, g.c2) } : g;
  }
  return u;
}
/**
 * Εργασία εκτύπωσης: [{ si, ps, area, titles, pag }] και σύνολο σελίδων.
 * what: 'sheet' | 'book' | 'selection' · ignoreArea: αγνόηση της περιοχής εκτύπωσης · override: αλλαγές ρυθμίσεων μόνο γι' αυτή την εκτύπωση
 */
export function makeJob(wb, { what = 'sheet', si = 0, selection = null, ignoreArea = false, override = null } = {}) {
  const sheets = what === 'book' ? wb.sheets.map((_, i) => i).filter((i) => !wb.sheets[i].hidden) : [si];
  const parts = [];
  for (const s of sheets) {
    const sh = wb.sheets[s]; const ps = { ...pageSetup(sh), ...(override || {}) }; const G = geom(sh);
    const sizes = { colW: (c) => G.cols.size(c), rowH: (r) => G.rows.size(r) };
    let areas = what === 'selection' && s === si && selection ? selection : ignoreArea ? [] : printAreaOf(wb, s);
    if (!areas.length) { const u = usedArea(wb, s); if (!u) continue; areas = [u]; }
    const titles = printTitlesOf(wb, s); const breaks = { rows: new Set(sh.props.rowBreaks || []), cols: new Set(sh.props.colBreaks || []) };
    for (const area0 of areas) {
      const area = { r1: area0.r1, c1: area0.c1, r2: Math.min(area0.r2, MAX_ROWS - 1), c2: Math.min(area0.c2, MAX_COLS - 1) };
      if (area.r2 - area.r1 > 200000) continue;
      const pag = paginate(ps, sizes, area, titles, breaks);
      parts.push({ si: s, ps, area, titles, pag });
    }
  }
  const pages = []; for (const part of parts) for (const pg of part.pag.pages) pages.push({ part, pg });
  return { parts, pages };
}

/**
 * Σχεδιάζει τη σελίδα n (0..) της εργασίας στην επιφάνεια ctx (μονάδες px σε 96 dpi, μέγεθος σελίδας).
 * info: { file, path, date, time, firstPage }
 */
export function drawPage(ctx, wb, job, n, info = {}) {
  const { part, pg } = job.pages[n]; const { ps, si, titles } = part; const sh = wb.sheets[si]; const s = part.pag.scale;
  const { w: PW, h: PH } = pageSize(ps); const m = ps.margins; const G = geom(sh);
  ctx.save(); ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, PW, PH);
  // κεφαλίδα και υποσέλιδο
  const pageNo = (ps.firstPage || 1) + job.pages.slice(0, n).filter((x) => x.part.si === si).length;
  const pagesOfSheet = job.pages.filter((x) => x.part.si === si).length;
  const hctx = { page: pageNo, pages: pagesOfSheet + (ps.firstPage ? ps.firstPage - 1 : 0), date: info.date || new Date().toLocaleDateString('el-GR'), time: info.time || new Date().toLocaleTimeString('el-GR', { hour: '2-digit', minute: '2-digit' }), file: info.file || '', sheet: sh.name, path: info.path || '' };
  drawHF(ctx, ps.header, hctx, m.l * 96, PW - m.r * 96, m.h * 96, 'top');
  drawHF(ctx, ps.footer, hctx, m.l * 96, PW - m.r * 96, PH - m.f * 96, 'bottom');
  // διάταξη: [κεφαλίδες] [στήλες τίτλων] [κύρια περιοχή]
  const hw = ps.headings ? 36 : 0; const hh = ps.headings ? 20 : 0;
  const span = (a, b, ax) => (b < a ? 0 : (ax.pos(b + 1) - ax.pos(a)));
  const tc = titles.cols && titles.cols[1] < pg.c1 ? titles.cols : null; // οι τίτλοι επαναλαμβάνονται μόνο όταν η σελίδα αρχίζει μετά από αυτούς
  const tr = titles.rows && titles.rows[1] < pg.r1 ? titles.rows : null;
  const tcw = tc ? span(tc[0], tc[1], G.cols) : 0; const trh = tr ? span(tr[0], tr[1], G.rows) : 0;
  const bw = span(pg.c1, pg.c2, G.cols); const bh = span(pg.r1, pg.r2, G.rows);
  const totalW = (hw + tcw + bw) * s; const totalH = (hh + trh + bh) * s;
  let x0 = m.l * 96; let y0 = m.t * 96;
  if (ps.centerH) x0 += Math.max(0, (PW - (m.l + m.r) * 96 - totalW) / 2);
  if (ps.centerV) y0 += Math.max(0, (PH - (m.t + m.b) * 96 - totalH) / 2);
  const X = x0 + (hw + tcw) * s; const Y = y0 + (hh + trh) * s;
  const opts = { grid: ps.gridlines };
  const region = (g, x, y) => { ctx.save(); ctx.beginPath(); ctx.rect(x, y, span(g.c1, g.c2, G.cols) * s, span(g.r1, g.r2, G.rows) * s); ctx.clip(); drawRegion(ctx, si, g, x, y, s, opts); ctx.restore(); };
  if (tr && tc) region({ r1: tr[0], r2: tr[1], c1: tc[0], c2: tc[1] }, x0 + hw * s, y0 + hh * s);
  if (tr) region({ r1: tr[0], r2: tr[1], c1: pg.c1, c2: pg.c2 }, X, y0 + hh * s);
  if (tc) region({ r1: pg.r1, r2: pg.r2, c1: tc[0], c2: tc[1] }, x0 + hw * s, Y);
  region(pg, X, Y);
  // γραφήματα που πέφτουν στη σελίδα
  ctx.save(); ctx.beginPath(); ctx.rect(X, Y, bw * s, bh * s); ctx.clip();
  for (const ch of sh.charts || []) {
    if (!ch.series?.length) continue;
    const cx = G.cols.pos(Math.min(ch.anchor.c, MAX_COLS - 1)) + (ch.anchor.dx || 0); const cy = G.rows.pos(Math.min(ch.anchor.r, MAX_ROWS - 1)) + (ch.anchor.dy || 0);
    const px = cx - G.cols.pos(pg.c1); const py = cy - G.rows.pos(pg.r1);
    if (px + ch.w < 0 || py + ch.h < 0 || px > bw || py > bh) continue;
    let data; try { data = resolveChart(wb, ch); } catch { continue; }
    ctx.save(); ctx.translate(X + px * s, Y + py * s); ctx.scale(s, s); ctx.beginPath(); ctx.rect(0, 0, ch.w, ch.h); ctx.clip();
    try { renderChart(ctx, ch.w, ch.h, data); } catch (e) { console.warn(e); }
    ctx.strokeStyle = '#d0d0d0'; ctx.lineWidth = 1; ctx.strokeRect(0.5, 0.5, ch.w - 1, ch.h - 1); ctx.restore();
  }
  // σχήματα, εικόνες, SmartArt, στοιχεία ελέγχου (με τη σειρά τους)
  for (const sp of sh.shapes || []) {
    if (sp.noPrint) continue;
    const cx = G.cols.pos(Math.min(sp.anchor.c, MAX_COLS - 1)) + (sp.anchor.dx || 0); const cy = G.rows.pos(Math.min(sp.anchor.r, MAX_ROWS - 1)) + (sp.anchor.dy || 0);
    const px = cx - G.cols.pos(pg.c1); const py = cy - G.rows.pos(pg.r1); const ext = Math.max(sp.w, sp.h);
    if (px + ext < 0 || py + ext < 0 || px - ext > bw || py - ext > bh) continue;
    ctx.save(); ctx.translate(X + px * s, Y + py * s); ctx.scale(s, s);
    try { drawShapeCanvas(ctx, sp, { imgFor: (id) => mediaCanvas(wb, id), textOf: (x) => shapeText(x, wb) }); } catch (e) { console.warn(e); }
    ctx.restore();
  }
  ctx.restore();
  // επικεφαλίδες γραμμών και στηλών
  if (ps.headings) {
    ctx.save(); ctx.font = `${(11 * s).toFixed(2)}px Calibri, Carlito, Arial, sans-serif`; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.lineWidth = Math.max(0.5, 0.75 * s);
    const cell = (x, y, w, h, t) => { ctx.fillStyle = '#f2f2f2'; ctx.fillRect(x, y, w, h); ctx.strokeStyle = '#a6a6a6'; ctx.strokeRect(x, y, w, h); ctx.fillStyle = '#000'; ctx.fillText(t, x + w / 2, y + h / 2); };
    cell(x0, y0, hw * s, hh * s, '');
    const colsList = [...(tc ? range(tc[0], tc[1]) : []), ...range(pg.c1, pg.c2)]; let x = x0 + hw * s;
    for (const c of colsList) { const w = G.cols.size(c) * s; if (w > 0) { cell(x, y0, w, hh * s, colName(c)); x += w; } }
    const rowsList = [...(tr ? range(tr[0], tr[1]) : []), ...range(pg.r1, pg.r2)]; let y = y0 + hh * s;
    for (const r of rowsList) { const h = G.rows.size(r) * s; if (h > 0) { cell(x0, y, hw * s, h, String(r + 1)); y += h; } }
    ctx.restore();
  }
  ctx.restore();
}
const range = (a, b) => Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => a + i);
function drawHF(ctx, hf, hctx, left, right, y, where) {
  if (!hf) return;
  for (const k of ['l', 'c', 'r']) {
    const s = hf[k]; if (!s) continue;
    const lines = []; let cur = []; for (const run of hfRuns(s, hctx)) { const parts = run.text.split('\n'); parts.forEach((t, i) => { if (i) { lines.push(cur); cur = []; } if (t) cur.push({ ...run, text: t }); }); } lines.push(cur);
    const lh = (sz) => sz * 96 / 72 * 1.2; const heights = lines.map((ln) => lh(Math.max(11, ...ln.map((r) => r.size || 11))));
    let yy = where === 'top' ? y : y - heights.reduce((a, b) => a + b, 0);
    lines.forEach((ln, li) => {
      yy += heights[li];
      const fontOf = (r) => `${r.i ? 'italic ' : ''}${r.b ? 'bold ' : ''}${((r.size || 11) * 96 / 72).toFixed(2)}px "${r.font || 'Calibri'}", Calibri, Carlito, Arial, sans-serif`;
      const ws = ln.map((r) => { ctx.font = fontOf(r); return ctx.measureText(r.text).width; }); const tw = ws.reduce((a, b) => a + b, 0);
      let x = k === 'l' ? left : k === 'r' ? right - tw : (left + right - tw) / 2;
      ln.forEach((r, i) => { ctx.font = fontOf(r); ctx.fillStyle = r.color || '#000000'; ctx.textAlign = 'left'; ctx.textBaseline = 'alphabetic'; ctx.fillText(r.text, x, yy - heights[li] * 0.25); if (r.u) ctx.fillRect(x, yy - heights[li] * 0.25 + 2, ws[i], 1); x += ws[i]; });
    });
  }
}
/** Οικογένειες γραμματοσειρών που θα χρειαστούν (για προφόρτωση στο PDF). */
export function fontFamilies(wb, job) {
  const set = new Set(['Calibri']);
  for (const st of wb.styles) if (st?.font?.name) set.add(st.font.name);
  for (const part of job.parts) for (const t of [part.ps.header, part.ps.footer]) for (const k of ['l', 'c', 'r']) { const m = /&"([^",]+)/g; let x; while ((x = m.exec(t?.[k] || ''))) set.add(x[1]); }
  set.add('Segoe UI');
  return set;
}
