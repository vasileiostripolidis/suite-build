// Σχεδίαση διαφάνειας σε canvas ή PDF (ίδιο API): φόντο, διακοσμητικά της διάταξης, σχήματα, εικόνες, πίνακες, κείμενο.
// Χρησιμοποιείται για την επεξεργασία, τις μικρογραφίες, την προβολή, την εκτύπωση και το PDF.
import { geometry, tracePath, isLine } from '../../../../shared/draw/shapes.js';
import { resolveColor, colorAlpha, layoutOf, textDefaults, phPrompt, isEmptyText } from './model.js';
import { layoutText, drawText, fontString } from './text.js';

/** Γέμισμα (χρώμα, διαβάθμιση, εικόνα) σε ήδη ορισμένη διαδρομή ή ορθογώνιο. */
function paint(ctx, fill, theme, x, y, w, h, images, pathFn) {
  if (!fill) return;
  ctx.save();
  if (typeof fill === 'object' && fill.img) {
    const im = images?.(fill.img); if (pathFn) { pathFn(); ctx.clip(); } if (im) ctx.drawImage(im, x, y, w, h); ctx.restore(); return;
  }
  if (typeof fill === 'object' && fill.grad) {
    const a = ((fill.ang ?? 90) * Math.PI) / 180; const cx = x + w / 2; const cy = y + h / 2; const r = (Math.abs(w * Math.cos(a)) + Math.abs(h * Math.sin(a))) / 2;
    const g = ctx.createLinearGradient(cx - Math.cos(a) * r, cy - Math.sin(a) * r, cx + Math.cos(a) * r, cy + Math.sin(a) * r);
    const stops = fill.stops || fill.grad.map((c, i, arr) => [i / Math.max(1, arr.length - 1), c]);
    for (const [o, c] of stops) g.addColorStop(o, resolveColor(c, theme));
    ctx.fillStyle = g;
  } else { ctx.fillStyle = resolveColor(fill, theme); ctx.globalAlpha *= colorAlpha(fill); }
  if (pathFn) { pathFn(); ctx.fill(); } else ctx.fillRect(x, y, w, h);
  ctx.restore();
}

export const bgOf = (pres, slide) => slide.bg || layoutOf(pres, slide).bg || pres.theme.bg || 'bg1';

/**
 * Σχεδιάζει μια διαφάνεια. opts: { scale (px ανά pt), images(mediaId)→εικόνα, edit (κενά σύμβολα κράτησης θέσης με οδηγίες),
 * skipText (id σχήματος που επεξεργάζεται ο χρήστης), only (σχεδίαση μόνο φόντου), hidden (Set id που δεν σχεδιάζονται) }
 */
export function drawSlide(ctx, pres, slide, opts = {}) {
  const { w: W, h: H } = pres.size; const k = opts.scale || 1;
  ctx.save(); ctx.scale(k, k);
  ctx.save(); ctx.beginPath(); ctx.rect(0, 0, W, H); ctx.clip();
  ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, W, H);
  paint(ctx, bgOf(pres, slide), pres.theme, 0, 0, W, H, opts.images);
  const L = layoutOf(pres, slide);
  if (!slide.hideDecor) for (const d of L.decor) drawShape(ctx, pres, slide, d, opts);
  if (!opts.only) for (const s of slide.shapes) if (!opts.hidden?.has(s.id)) drawShape(ctx, pres, slide, s, opts);
  ctx.restore(); ctx.restore();
}

function lineDash(ctx, dash, lw) {
  const d = { dash: [4, 3], sysDash: [3, 1], dot: [1, 1.5], sysDot: [1, 1], dashDot: [4, 2, 1, 2], lgDash: [8, 3], lgDashDot: [8, 3, 1, 3] }[dash];
  ctx.setLineDash?.(d ? d.map((x) => x * lw) : []);
}

export function drawShape(ctx, pres, slide, s, opts = {}) {
  const theme = pres.theme;
  ctx.save();
  ctx.translate(s.x + s.w / 2, s.y + s.h / 2); if (s.rot) ctx.rotate((s.rot * Math.PI) / 180);
  ctx.translate(-s.w / 2, -s.h / 2);
  const flip = () => { ctx.translate(s.w / 2, s.h / 2); ctx.scale(s.flipH ? -1 : 1, s.flipV ? -1 : 1); ctx.translate(-s.w / 2, -s.h / 2); };
  if (s.kind === 'pic') {
    ctx.save(); flip();
    const im = opts.images?.(s.media, s.crop);
    if (s.geom && s.geom !== 'rect') { const { path } = geometry(s.geom, s.w, s.h); tracePath(ctx, path); ctx.clip(); }
    if (im) ctx.drawImage(im, 0, 0, s.w, s.h); else { ctx.fillStyle = '#e5e7eb'; ctx.fillRect(0, 0, s.w, s.h); }
    ctx.restore();
    if (s.line?.color) { ctx.strokeStyle = resolveColor(s.line.color, theme); ctx.lineWidth = s.line.w || 1; lineDash(ctx, s.line.dash, ctx.lineWidth); ctx.strokeRect(0, 0, s.w, s.h); ctx.setLineDash?.([]); }
    ctx.restore(); return;
  }
  if (s.kind === 'table') { drawTable(ctx, pres, slide, s, opts); ctx.restore(); return; }
  if (s.kind === 'other') {
    ctx.fillStyle = '#f3f4f6'; ctx.fillRect(0, 0, s.w, s.h); ctx.strokeStyle = '#9ca3af'; ctx.lineWidth = 1; ctx.strokeRect(0, 0, s.w, s.h);
    ctx.fillStyle = '#4b5563'; ctx.font = fontString({ sz: 14, font: 'Segoe UI' }); ctx.textBaseline = 'middle'; const t = s.label || 'Αντικείμενο'; const tw = ctx.measureText(t).width; ctx.fillText(t, (s.w - tw) / 2, s.h / 2);
    ctx.restore(); return;
  }
  // απλό σχήμα / πλαίσιο κειμένου / σύμβολο κράτησης θέσης
  const geom = s.geom || 'rect'; const line = isLine(geom);
  ctx.save(); flip();
  const { path, extra } = geometry(geom, s.w, s.h, s.pts);
  if (s.shadow && (s.fill || s.line)) { ctx.save(); ctx.translate(3, 3); ctx.globalAlpha = 0.3; tracePath(ctx, path); ctx.fillStyle = '#000'; if (!line) ctx.fill(); else { ctx.lineWidth = s.line?.w || 1; ctx.strokeStyle = '#000'; ctx.stroke(); } ctx.restore(); }
  if (s.fill && !line) paint(ctx, s.fill, theme, 0, 0, s.w, s.h, opts.images, () => tracePath(ctx, path));
  if (s.line?.color) {
    const lw = s.line.w ?? 1; ctx.strokeStyle = resolveColor(s.line.color, theme); ctx.globalAlpha = colorAlpha(s.line.color); ctx.lineWidth = Math.max(0.25, lw);
    lineDash(ctx, s.line.dash, Math.max(1, lw)); tracePath(ctx, path); ctx.stroke(); if (extra) { tracePath(ctx, extra); ctx.stroke(); } ctx.setLineDash?.([]);
    if (line && (s.line.head || s.line.tail)) {
      const L = Math.max(5, lw * 3.5); ctx.fillStyle = ctx.strokeStyle;
      const arrow = (x, y, fx, fy) => { const a = Math.atan2(y - fy, x - fx); ctx.beginPath(); ctx.moveTo(x, y); ctx.lineTo(x - L * Math.cos(a - 0.45), y - L * Math.sin(a - 0.45)); ctx.lineTo(x - L * Math.cos(a + 0.45), y - L * Math.sin(a + 0.45)); ctx.closePath(); ctx.fill(); };
      if (s.line.tail) arrow(s.w, s.h, 0, 0); if (s.line.head) arrow(0, 0, s.w, s.h);
    }
    ctx.globalAlpha = 1;
  }
  ctx.restore();
  // κείμενο (δεν αναστρέφεται)
  const empty = isEmptyText(s.text);
  if (s.ph && empty && opts.edit && opts.skipText !== s.id) {
    ctx.save(); ctx.strokeStyle = '#9ca3af'; ctx.lineWidth = 0.75; ctx.setLineDash?.([3, 3]); ctx.strokeRect(0, 0, s.w, s.h); ctx.setLineDash?.([]);
    const def = textDefaults(pres, slide, s);
    if (s.ph.type === 'pic') { ctx.fillStyle = '#6b7280'; ctx.font = fontString({ sz: 14, font: 'Segoe UI' }); const t = phPrompt('pic'); const tw = ctx.measureText(t).width; ctx.fillText(t, Math.max(4, (s.w - tw) / 2), s.h / 2); }
    else if (s.text) {
      const lay = layoutText(ctx, { ...s.text, paras: [{ runs: [{ t: phPrompt(s.ph.type), color: '#7a7f87' }], bullet: def.bullets ? undefined : 'none' }] }, { ...def, color: '#7a7f87' }, theme, s.w, s.h);
      drawText(ctx, lay);
    }
    ctx.restore();
  } else if (s.text && !empty && opts.skipText !== s.id) {
    const def = textDefaults(pres, slide, s); const lay = layoutText(ctx, s.text, def, theme, s.w, s.h);
    ctx.save(); if (s.text.clip !== false && s.ph) { /* όπως το PowerPoint: το κείμενο μπορεί να ξεχειλίσει */ }
    drawText(ctx, lay); ctx.restore();
  }
  ctx.restore();
}

/* ---------------- πίνακες ---------------- */
export function tableGeom(s) {
  const cols = s.table.cols; const rows = s.table.rows;
  const sw = cols.reduce((a, b) => a + b, 0) || 1; const sh = rows.reduce((a, r) => a + r.h, 0) || 1;
  const kx = s.w / sw; const ky = Math.max(1, s.h / sh);
  const xs = [0]; for (const c of cols) xs.push(xs.at(-1) + c * kx);
  const ys = [0]; for (const r of rows) ys.push(ys.at(-1) + r.h * ky);
  return { xs, ys };
}
function drawTable(ctx, pres, slide, s, opts) {
  const theme = pres.theme; const t = s.table; const { xs, ys } = tableGeom(s);
  const st = t.style || {}; const accent = st.accent || 'accent1';
  t.rows.forEach((row, r) => {
    row.cells.forEach((cell, c) => {
      if (cell.hMerge || cell.vMerge) return;
      const x = xs[c]; const y = ys[r]; const w = xs[Math.min(xs.length - 1, c + (cell.gridSpan || 1))] - x; const h = ys[Math.min(ys.length - 1, r + (cell.rowSpan || 1))] - y;
      const header = st.firstRow !== false && r === 0; const band = st.bandRow !== false && !header && (r - (st.firstRow !== false ? 1 : 0)) % 2 === 0;
      const fill = cell.fill !== undefined ? cell.fill : header ? accent : band ? `${accent}/lm20000/lo80000` : `${accent}/lm10000/lo90000`;
      if (fill) paint(ctx, fill, theme, x, y, w, h, opts.images);
      ctx.strokeStyle = cell.border ? resolveColor(cell.border, theme) : '#ffffff'; ctx.lineWidth = 1; ctx.strokeRect(x, y, w, h);
      if (cell.text && !isEmptyText(cell.text) && !(opts.skipText === s.id && opts.skipCell === `${r},${c}`)) {
        const def = { sz: 18, font: 'minor', color: header ? 'bg1' : 'tx1', algn: 'l', b: header, bullets: false };
        ctx.save(); ctx.translate(x, y); drawText(ctx, layoutText(ctx, { inset: [7.2, 3.6, 7.2, 3.6], anchor: cell.anchor || 't', ...cell.text }, def, theme, w, h, { fit: false })); ctx.restore();
      }
    });
  });
}

/** Το ύψος που χρειάζεται το κείμενο ενός σχήματος (για «Αλλαγή μεγέθους σχήματος ώστε να χωράει το κείμενο»). */
export function neededHeight(ctx, pres, slide, s) {
  if (!s.text) return s.h; const lay = layoutText(ctx, { ...s.text, autofit: 'none' }, textDefaults(pres, slide, s), pres.theme, s.w, 1e6, { fit: false });
  return Math.max(12, lay.needH);
}
