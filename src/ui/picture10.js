// Μορφοποίηση εικόνας / σχήματος / γραφήματος / εξίσωσης / SmartArt.
// Εικόνες: όλες οι αλλαγές (περικοπή, διορθώσεις, χρώμα, καλλιτεχνικά εφέ, διαφάνεια, διαφανές χρώμα, αφαίρεση φόντου,
// περίγραμμα, σκιά, λάμψη, απαλές άκρες, αντανάκλαση, ανάγλυφο) εφαρμόζονται σε αντίγραφο της αρχικής εικόνας (origSrc) με
// canvas, ώστε να φαίνονται ίδιες στην εκτύπωση, στο PDF και στο .docx, και να γίνεται «Επαναφορά εικόνας».
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast, toggleMenu } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { CHART_TYPES, PALETTES, chartSvg2, defaultChart } from '../graphics/chart.js';
import { SHAPES, svgToDataUrl } from '../graphics/svg.js';
import { polysToD, sampleGeometry, projector, affineOf } from '../graphics/shapegeo.js';
import { ICONS } from '../core/icons.js';
import * as P from '../core/platform.js';

const selImg = () => { const n = editor.state.selection.node; return n?.type.name === 'image' ? { n, pos: editor.state.selection.from } : null; };
const need = () => { const s = selImg(); if (!s) toast('Επίλεξε πρώτα μια εικόνα.'); return s; };
function setAttrs(pos, attrs) { const n = editor.state.doc.nodeAt(pos); if (!n) return; editor.chain().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...attrs }); return true; }).setNodeSelection(pos).run(); }

/* =================== Επεξεργασία εικόνας με canvas =================== */
const load = (src) => new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = src; });
const SHAPE_PATHS = {
  ellipse: (x, w, h) => { x.ellipse(w / 2, h / 2, w / 2, h / 2, 0, 0, Math.PI * 2); },
  rounded: (x, w, h) => { const r = Math.min(w, h) * 0.12; x.roundRect(0, 0, w, h, r); },
  triangle: (x, w, h) => { x.moveTo(w / 2, 0); x.lineTo(w, h); x.lineTo(0, h); x.closePath(); },
  diamond: (x, w, h) => { x.moveTo(w / 2, 0); x.lineTo(w, h / 2); x.lineTo(w / 2, h); x.lineTo(0, h / 2); x.closePath(); },
  hexagon: (x, w, h) => { x.moveTo(w * 0.25, 0); x.lineTo(w * 0.75, 0); x.lineTo(w, h / 2); x.lineTo(w * 0.75, h); x.lineTo(w * 0.25, h); x.lineTo(0, h / 2); x.closePath(); },
  star: (x, w, h) => { for (let i = 0; i < 10; i++) { const r = i % 2 ? 0.4 : 1; const a = -Math.PI / 2 + (i * Math.PI) / 5; const px = w / 2 + (r * w / 2) * Math.cos(a); const py = h / 2 + (r * h / 2) * Math.sin(a); if (i) x.lineTo(px, py); else x.moveTo(px, py); } x.closePath(); },
  heart: (x, w, h) => { x.moveTo(w / 2, h * 0.3); x.bezierCurveTo(w / 2, h * 0.05, 0, h * 0.05, 0, h * 0.35); x.bezierCurveTo(0, h * 0.65, w / 2, h * 0.8, w / 2, h); x.bezierCurveTo(w / 2, h * 0.8, w, h * 0.65, w, h * 0.35); x.bezierCurveTo(w, h * 0.05, w / 2, h * 0.05, w / 2, h * 0.3); },
};
function convolve(img, w, h, k) {
  const src = img.data; const out = new Uint8ClampedArray(src.length); const s = Math.sqrt(k.length) | 0; const half = s >> 1;
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) { let r = 0; let g = 0; let b = 0; for (let ky = 0; ky < s; ky++) for (let kx = 0; kx < s; kx++) { const yy = Math.min(h - 1, Math.max(0, y + ky - half)); const xx = Math.min(w - 1, Math.max(0, x + kx - half)); const i = (yy * w + xx) * 4; const wt = k[ky * s + kx]; r += src[i] * wt; g += src[i + 1] * wt; b += src[i + 2] * wt; } const o = (y * w + x) * 4; out[o] = r; out[o + 1] = g; out[o + 2] = b; out[o + 3] = src[o + 3]; }
  img.data.set(out); return img;
}
export async function processImage(origSrc, fx = {}) {
  const im = await load(origSrc);
  const iw = im.naturalWidth || im.width || 400; const ih = im.naturalHeight || im.height || 300;
  const scaleUp = /^data:image\/svg/.test(origSrc) ? 2 : 1;
  // 1. περικοπή
  const c = fx.crop || {}; const cl = (c.l || 0) / 100; const ct = (c.t || 0) / 100; const cr = (c.r || 0) / 100; const cb = (c.b || 0) / 100;
  const sx = iw * cl; const sy = ih * ct; const sw = Math.max(1, iw * (1 - cl - cr)); const sh = Math.max(1, ih * (1 - ct - cb));
  const W = Math.round(sw * scaleUp); const H = Math.round(sh * scaleUp);
  const pad = Math.round(Math.max((fx.shadow ? 24 : 0), (fx.glow ? (fx.glow.size || 10) * 2 : 0), (fx.border?.width || 0)) * scaleUp);
  const refl = fx.reflection ? Math.round(H * 0.45) : 0;
  const cv = document.createElement('canvas'); cv.width = W + pad * 2; cv.height = H + pad * 2 + refl; const x = cv.getContext('2d');
  // 2. το σώμα της εικόνας σε δικό του canvas (για φίλτρα/μάσκες)
  const body = document.createElement('canvas'); body.width = W; body.height = H; const b = body.getContext('2d', { willReadFrequently: true });
  const f = [];
  if (fx.brightness != null) f.push(`brightness(${1 + fx.brightness / 100})`);
  if (fx.contrast != null) f.push(`contrast(${1 + fx.contrast / 100})`);
  if (fx.saturation != null) f.push(`saturate(${fx.saturation / 100})`);
  if (fx.hue) f.push(`hue-rotate(${fx.hue}deg)`);
  if (fx.gray) f.push('grayscale(1)'); if (fx.sepia) f.push(`sepia(${fx.sepia})`); if (fx.invert) f.push('invert(1)');
  if (fx.artistic === 'blur') f.push('blur(4px)'); if (fx.artistic === 'glass') f.push('blur(1.5px) contrast(1.3)');
  if (f.length) b.filter = f.join(' ');
  b.drawImage(im, sx, sy, sw, sh, 0, 0, W, H); b.filter = 'none';
  let data = null; const px = () => { if (!data) data = b.getImageData(0, 0, W, H); return data; };
  // ευκρίνεια (θετική: unsharp, αρνητική: θάμπωμα)
  if (fx.sharpness) { if (fx.sharpness > 0) { const k = fx.sharpness / 100; convolve(px(), W, H, [0, -k, 0, -k, 1 + 4 * k, -k, 0, -k, 0]); } else { const k = Math.min(1, -fx.sharpness / 100); const v = k / 9; const ctr = 1 - k + v; convolve(px(), W, H, [v, v, v, v, ctr, v, v, v, v]); } }
  // θερμοκρασία χρώματος
  if (fx.temperature) { const d = px().data; const t = fx.temperature / 100; for (let i = 0; i < d.length; i += 4) { d[i] = Math.min(255, d[i] * (1 + 0.25 * t)); d[i + 2] = Math.min(255, d[i + 2] * (1 - 0.25 * t)); } }
  // επαναχρωματισμός (duotone)
  if (fx.recolor) { const d = px().data; const hx = fx.recolor.replace('#', ''); const R = parseInt(hx.slice(0, 2), 16); const G = parseInt(hx.slice(2, 4), 16); const B = parseInt(hx.slice(4, 6), 16); for (let i = 0; i < d.length; i += 4) { const l = (0.3 * d[i] + 0.59 * d[i + 1] + 0.11 * d[i + 2]) / 255; d[i] = R * l + 255 * (1 - l) * (fx.recolorLight ? 1 : 0) + (fx.recolorLight ? 0 : R * 0); d[i + 1] = G * l + (fx.recolorLight ? 255 * (1 - l) : 0); d[i + 2] = B * l + (fx.recolorLight ? 255 * (1 - l) : 0); } }
  // καλλιτεχνικά εφέ
  if (fx.artistic && !['blur', 'glass'].includes(fx.artistic)) {
    const img = px(); const d = img.data;
    if (fx.artistic === 'pencil' || fx.artistic === 'line' || fx.artistic === 'glowEdges') {
      const g = new Float32Array(W * H); for (let i = 0; i < W * H; i++) g[i] = 0.3 * d[i * 4] + 0.59 * d[i * 4 + 1] + 0.11 * d[i * 4 + 2];
      for (let y = 1; y < H - 1; y++) for (let xx = 1; xx < W - 1; xx++) { const i = y * W + xx; const gx = g[i + 1] - g[i - 1] + 0.5 * (g[i - W + 1] - g[i - W - 1] + g[i + W + 1] - g[i + W - 1]); const gy = g[i + W] - g[i - W] + 0.5 * (g[i + W - 1] - g[i - W - 1] + g[i + W + 1] - g[i - W + 1]); let e = Math.min(255, Math.hypot(gx, gy) * 1.4); if (fx.artistic === 'line') e = e > 60 ? 255 : 0; const v = fx.artistic === 'glowEdges' ? e : 255 - e; const o = i * 4; if (fx.artistic === 'glowEdges') { d[o] = v * 0.6; d[o + 1] = v; d[o + 2] = v; } else { d[o] = d[o + 1] = d[o + 2] = fx.artistic === 'pencil' ? Math.min(255, v * 0.95 + 10) : v; } }
    } else if (fx.artistic === 'posterize' || fx.artistic === 'paint') { const L = fx.artistic === 'paint' ? 6 : 4; for (let i = 0; i < d.length; i += 4) for (let k = 0; k < 3; k++) d[i + k] = Math.round(Math.round((d[i + k] / 255) * (L - 1)) * (255 / (L - 1))); }
    else if (fx.artistic === 'mosaic') { const s = Math.max(4, Math.round(Math.min(W, H) / 40)); for (let y = 0; y < H; y += s) for (let xx = 0; xx < W; xx += s) { const i = (y * W + xx) * 4; for (let yy = y; yy < Math.min(H, y + s); yy++) for (let x2 = xx; x2 < Math.min(W, xx + s); x2++) { const o = (yy * W + x2) * 4; d[o] = d[i]; d[o + 1] = d[i + 1]; d[o + 2] = d[i + 2]; } } }
    else if (fx.artistic === 'grain') { for (let i = 0; i < d.length; i += 4) { const n = (Math.random() - 0.5) * 50; d[i] += n; d[i + 1] += n; d[i + 2] += n; } }
    else if (fx.artistic === 'photocopy') { for (let i = 0; i < d.length; i += 4) { const l = 0.3 * d[i] + 0.59 * d[i + 1] + 0.11 * d[i + 2]; const v = l > 128 ? 255 : l > 64 ? 120 : 20; d[i] = d[i + 1] = d[i + 2] = v; } }
  }
  // διαφανές χρώμα
  if (fx.transparentColor) { const d = px().data; const hx = fx.transparentColor.replace('#', ''); const R = parseInt(hx.slice(0, 2), 16); const G = parseInt(hx.slice(2, 4), 16); const B = parseInt(hx.slice(4, 6), 16); const tol = 38; for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i] - R) < tol && Math.abs(d[i + 1] - G) < tol && Math.abs(d[i + 2] - B) < tol) d[i + 3] = 0; }
  // αφαίρεση φόντου: γέμισμα από τις άκρες με το χρώμα του φόντου
  if (fx.removeBg) {
    const img = px(); const d = img.data; const tol = fx.removeBg.tol || 42; const seen = new Uint8Array(W * H); const stack = [];
    const ref = [0, W - 1, (H - 1) * W, H * W - 1].map((i) => [d[i * 4], d[i * 4 + 1], d[i * 4 + 2]]);
    const near = (i) => ref.some((r) => Math.abs(d[i * 4] - r[0]) + Math.abs(d[i * 4 + 1] - r[1]) + Math.abs(d[i * 4 + 2] - r[2]) < tol * 1.6);
    for (let xx = 0; xx < W; xx++) { stack.push(xx, (H - 1) * W + xx); } for (let y = 0; y < H; y++) { stack.push(y * W, y * W + W - 1); }
    while (stack.length) { const i = stack.pop(); if (seen[i] || !near(i)) continue; seen[i] = 1; d[i * 4 + 3] = 0; const xx = i % W; const y = (i / W) | 0; if (xx > 0) stack.push(i - 1); if (xx < W - 1) stack.push(i + 1); if (y > 0) stack.push(i - W); if (y < H - 1) stack.push(i + W); }
  }
  if (data) b.putImageData(data, 0, 0);
  // σχήμα περικοπής / απαλές άκρες
  if (fx.cropShape && SHAPE_PATHS[fx.cropShape]) { b.globalCompositeOperation = 'destination-in'; b.beginPath(); SHAPE_PATHS[fx.cropShape](b, W, H); b.fill(); b.globalCompositeOperation = 'source-over'; }
  if (fx.softEdges) { const r = Math.max(2, (fx.softEdges / 100) * Math.min(W, H)); const m = document.createElement('canvas'); m.width = W; m.height = H; const mx = m.getContext('2d'); mx.filter = `blur(${r / 2}px)`; mx.fillRect(r, r, W - 2 * r, H - 2 * r); b.globalCompositeOperation = 'destination-in'; b.drawImage(m, 0, 0); b.globalCompositeOperation = 'source-over'; }
  // 3. σύνθεση με εφέ
  x.save();
  if (fx.transparency) x.globalAlpha = 1 - fx.transparency / 100;
  if (fx.shadow) { x.shadowColor = fx.shadow.color || 'rgba(0,0,0,.45)'; x.shadowBlur = (fx.shadow.blur ?? 8) * scaleUp; x.shadowOffsetX = (fx.shadow.dx ?? 5) * scaleUp; x.shadowOffsetY = (fx.shadow.dy ?? 5) * scaleUp; }
  if (fx.glow) { x.shadowColor = fx.glow.color || '#ffd54f'; x.shadowBlur = (fx.glow.size || 10) * scaleUp; x.shadowOffsetX = 0; x.shadowOffsetY = 0; }
  x.drawImage(body, pad, pad);
  if (fx.glow) x.drawImage(body, pad, pad);
  x.restore();
  if (fx.bevel) { const g = x.createLinearGradient(pad, pad, pad + W, pad + H); g.addColorStop(0, 'rgba(255,255,255,.45)'); g.addColorStop(0.5, 'rgba(255,255,255,0)'); g.addColorStop(1, 'rgba(0,0,0,.35)'); x.save(); x.globalCompositeOperation = 'source-atop'; x.lineWidth = Math.max(4, Math.min(W, H) * 0.04); x.strokeStyle = g; x.strokeRect(pad, pad, W, H); x.restore(); }
  if (fx.border?.width) {
    x.save(); x.lineWidth = fx.border.width * scaleUp; x.strokeStyle = fx.border.color || '#000'; if (fx.border.dash === 'dash') x.setLineDash([x.lineWidth * 4, x.lineWidth * 2]); if (fx.border.dash === 'dot') x.setLineDash([x.lineWidth, x.lineWidth * 1.5]);
    x.beginPath(); if (fx.cropShape && SHAPE_PATHS[fx.cropShape]) { x.translate(pad, pad); SHAPE_PATHS[fx.cropShape](x, W, H); } else x.rect(pad + x.lineWidth / 2, pad + x.lineWidth / 2, W - x.lineWidth, H - x.lineWidth); x.stroke(); x.restore();
  }
  if (refl) { x.save(); x.translate(0, pad * 2 + H * 2 + 2); x.scale(1, -1); x.globalAlpha = 0.45; x.drawImage(body, pad, pad); x.restore(); const g = x.createLinearGradient(0, pad + H, 0, pad + H + refl); g.addColorStop(0, 'rgba(255,255,255,0)'); g.addColorStop(1, 'rgba(255,255,255,1)'); x.save(); x.globalCompositeOperation = 'destination-out'; const g2 = x.createLinearGradient(0, pad + H, 0, pad + H + refl); g2.addColorStop(0, 'rgba(0,0,0,0)'); g2.addColorStop(1, 'rgba(0,0,0,1)'); x.fillStyle = g2; x.fillRect(0, pad + H, cv.width, refl + pad); x.restore(); void g; }
  const jpeg = /^data:image\/jpe?g/.test(origSrc) && !fx.transparency && !fx.transparentColor && !fx.removeBg && !fx.cropShape && !fx.softEdges && !fx.shadow && !fx.glow && !refl;
  return { iw: iw, src: jpeg ? cv.toDataURL('image/jpeg', 0.92) : cv.toDataURL('image/png'), w: cv.width / scaleUp, h: cv.height / scaleUp, bodyW: W / scaleUp };
}
const resetAttrs = (n) => { const fx = n.attrs.fx; const w = +n.attrs.width; return { src: n.attrs.origSrc || n.attrs.src, origSrc: null, fx: null, ...(fx?.__w && w ? { width: Math.round((w * fx.__iw) / fx.__w), height: null } : {}) }; };
export async function applyFx(patch, pos = selImg()?.pos) {
  if (pos == null) return toast('Επίλεξε πρώτα μια εικόνα.');
  const n = editor.state.doc.nodeAt(pos); if (!n) return;
  if (n.attrs.shape || n.attrs.chart || n.attrs.smartart) { /* τα διανυσματικά δέχονται εφέ μέσω των δικών τους ρυθμίσεων, αλλά και τα raster εφέ */ }
  const orig = n.attrs.origSrc || n.attrs.src; const fx = { ...(n.attrs.fx || {}), ...patch }; delete fx.__w; delete fx.__iw; delete fx.__bodyW;
  for (const k of Object.keys(fx)) if (fx[k] == null || fx[k] === 0 || fx[k] === false || fx[k] === '') delete fx[k];
  try {
    const out = await processImage(orig, fx);
    const curW = +n.attrs.width || null; const prevW = n.attrs.fx?.__w || out.iw; const width = curW ? Math.round(out.w * (curW / prevW)) : null;
    const has = Object.keys(fx).length; if (has) { fx.__w = out.w; fx.__iw = out.iw; }
    setAttrs(pos, { src: has ? out.src : orig, origSrc: has ? orig : null, fx: has ? fx : null, width, height: null });
  } catch (e) { toast('Δεν ήταν δυνατή η επεξεργασία της εικόνας: ' + escHtml(e.message || ''), null, true); }
}

/* =================== Διάλογοι εικόνας =================== */
async function cropDialog() {
  closeMenus(); const s = need(); if (!s) return;
  const fx = s.n.attrs.fx || {}; const c = fx.crop || { l: 0, t: 0, r: 0, b: 0 }; const orig = s.n.attrs.origSrc || s.n.attrs.src;
  const r = await dialog('Περικοπή', `<div class="crop-wrap"><img id="crImg" src="${orig}"><div class="crop-box" id="crBox"></div></div>
    <div class="grid2"><div><label>Αριστερά (%)</label><input type="number" id="crL" min="0" max="90" value="${c.l}"></div><div><label>Δεξιά (%)</label><input type="number" id="crR" min="0" max="90" value="${c.r}"></div><div><label>Επάνω (%)</label><input type="number" id="crT" min="0" max="90" value="${c.t}"></div><div><label>Κάτω (%)</label><input type="number" id="crB" min="0" max="90" value="${c.b}"></div>
    <div><label>Αναλογία διαστάσεων</label><select id="crAR"><option value="">Ελεύθερη</option><option value="1">1:1 (τετράγωνο)</option><option value="0.75">3:4 (κατακόρυφο)</option><option value="1.333">4:3</option><option value="1.778">16:9</option><option value="0.5625">9:16</option><option value="1.5">3:2</option></select></div>
    <div><label>Περικοπή σε σχήμα</label><select id="crShape"><option value="">(κανένα)</option><option value="ellipse">Έλλειψη/κύκλος</option><option value="rounded">Στρογγυλεμένο</option><option value="triangle">Τρίγωνο</option><option value="diamond">Ρόμβος</option><option value="hexagon">Εξάγωνο</option><option value="star">Αστέρι</option><option value="heart">Καρδιά</option></select></div></div>
    <p class="muted small">Σύρε το πλαίσιο ή τις λαβές του στην εικόνα. «Γέμισμα»: κόβει ώστε να γεμίζει την αναλογία· «Προσαρμογή»: κρατά όλη την εικόνα.</p>`,
  [{ label: 'Χωρίς περικοπή', value: 'reset' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    d.querySelector('#crShape').value = fx.cropShape || '';
    const img = d.querySelector('#crImg'); const box = d.querySelector('#crBox'); const inp = (k) => d.querySelector('#cr' + k);
    const draw = () => { const W = img.clientWidth; const H = img.clientHeight; Object.assign(box.style, { left: (+inp('L').value / 100) * W + 'px', top: (+inp('T').value / 100) * H + 'px', width: Math.max(4, W * (1 - (+inp('L').value + +inp('R').value) / 100)) + 'px', height: Math.max(4, H * (1 - (+inp('T').value + +inp('B').value) / 100)) + 'px' }); box.classList.toggle('round', ['ellipse'].includes(inp('Shape').value)); };
    img.onload = draw; setTimeout(draw, 50);
    d.querySelectorAll('input').forEach((i) => i.addEventListener('input', draw)); inp('Shape').addEventListener('change', draw);
    inp('AR').addEventListener('change', () => { const ar = +inp('AR').value; if (!ar) return; const iw = img.naturalWidth; const ih = img.naturalHeight; const cur = iw / ih; if (cur > ar) { const keepW = (ih * ar) / iw; const cut = ((1 - keepW) / 2) * 100; inp('L').value = inp('R').value = cut.toFixed(1); inp('T').value = inp('B').value = 0; } else { const keepH = (iw / ar) / ih; const cut = ((1 - keepH) / 2) * 100; inp('T').value = inp('B').value = cut.toFixed(1); inp('L').value = inp('R').value = 0; } draw(); });
    // σύρσιμο πλαισίου
    let drag = null;
    box.addEventListener('mousedown', (e) => { const rb = box.getBoundingClientRect(); const edge = e.clientX > rb.right - 12 && e.clientY > rb.bottom - 12 ? 'se' : e.clientX < rb.left + 12 && e.clientY < rb.top + 12 ? 'nw' : 'move'; drag = { x: e.clientX, y: e.clientY, l: +inp('L').value, t: +inp('T').value, r: +inp('R').value, b: +inp('B').value, edge }; e.preventDefault(); });
    window.addEventListener('mousemove', (e) => { if (!drag) return; const W = img.clientWidth; const H = img.clientHeight; const dx = ((e.clientX - drag.x) / W) * 100; const dy = ((e.clientY - drag.y) / H) * 100; const cl = (v) => Math.max(0, Math.min(90, v)).toFixed(1);
      if (drag.edge === 'move') { const ddx = Math.max(-drag.l, Math.min(drag.r, dx)); const ddy = Math.max(-drag.t, Math.min(drag.b, dy)); inp('L').value = cl(drag.l + ddx); inp('R').value = cl(drag.r - ddx); inp('T').value = cl(drag.t + ddy); inp('B').value = cl(drag.b - ddy); }
      else if (drag.edge === 'se') { inp('R').value = cl(drag.r - dx); inp('B').value = cl(drag.b - dy); } else { inp('L').value = cl(drag.l + dx); inp('T').value = cl(drag.t + dy); } draw(); });
    window.addEventListener('mouseup', () => { drag = null; });
  });
  if (r === 'reset') return applyFx({ crop: null, cropShape: null }, s.pos);
  if (r !== 'ok') return;
  const crop = { l: +$('#crL').value || 0, t: +$('#crT').value || 0, r: +$('#crR').value || 0, b: +$('#crB').value || 0 };
  applyFx({ crop: Object.values(crop).some(Boolean) ? crop : null, cropShape: $('#crShape').value || null }, s.pos);
}
async function compressDialog() {
  closeMenus();
  const r = await dialog('Συμπίεση εικόνων', `<label>Επιλογές συμπίεσης</label><label class="tg"><input type="checkbox" id="cpOnly" checked> Εφαρμογή μόνο σε αυτήν την εικόνα</label><label class="tg"><input type="checkbox" id="cpCrop" checked> Διαγραφή περικομμένων περιοχών εικόνων</label>
    <label>Ανάλυση</label>${[[330, 'HD (330 ppi): καλή ποιότητα για οθόνες υψηλής ευκρίνειας'], [220, 'Εκτύπωση (220 ppi): εξαιρετική ποιότητα στους περισσότερους εκτυπωτές'], [150, 'Web (150 ppi): κατάλληλο για ιστοσελίδες και προβολείς'], [96, 'Email (96 ppi): ελαχιστοποίηση μεγέθους εγγράφου']].map(([v, l], i) => `<label class="tg"><input type="radio" name="cpPpi" value="${v}" ${i === 1 ? 'checked' : ''}> ${l}</label><br>`).join('')}`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const ppi = +document.querySelector('input[name="cpPpi"]:checked').value; const only = $('#cpOnly').checked; const s = selImg();
  const targets = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'image' && /^data:image\/(png|jpe?g|webp)/.test(n.attrs.src) && (!only || pos === s?.pos)) targets.push({ n, pos }); return true; });
  if (!targets.length) return toast('Δεν υπάρχουν εικόνες bitmap για συμπίεση.');
  let saved = 0; const tr = editor.state.tr;
  for (const t of targets) {
    try {
      const im = await load(t.n.attrs.src); const dispW = +t.n.attrs.width || im.naturalWidth; const maxW = Math.round((dispW / 96) * ppi);
      if (im.naturalWidth <= maxW && t.n.attrs.src.length < 200000) continue;
      const k = Math.min(1, maxW / im.naturalWidth); const cv = document.createElement('canvas'); cv.width = Math.round(im.naturalWidth * k); cv.height = Math.round(im.naturalHeight * k); cv.getContext('2d').drawImage(im, 0, 0, cv.width, cv.height);
      const png = /^data:image\/png/.test(t.n.attrs.src); const out = png ? cv.toDataURL('image/png') : cv.toDataURL('image/jpeg', ppi >= 220 ? 0.9 : 0.8);
      const best = out.length < t.n.attrs.src.length ? out : t.n.attrs.src; saved += t.n.attrs.src.length - best.length;
      tr.setNodeMarkup(t.pos, undefined, { ...t.n.attrs, src: best, ...($('#cpCrop').checked ? { origSrc: null } : {}) });
    } catch { /* */ }
  }
  editor.view.dispatch(tr); toast(saved > 0 ? `Εξοικονομήθηκαν περίπου ${Math.round((saved * 0.75) / 1024)} KB.` : 'Οι εικόνες είναι ήδη συμπιεσμένες.');
}
async function saveAsPicture() {
  closeMenus(); const s = need(); if (!s) return;
  const src = s.n.attrs.src; const ext = (src.match(/^data:image\/([a-z+]+)/) || [])[1]?.replace('svg+xml', 'svg').replace('jpeg', 'jpg') || 'png';
  const bin = atob(src.split(',')[1] || ''); const bytes = Uint8Array.from(bin, (c) => c.charCodeAt(0));
  await P.saveFile(bytes, { suggestedName: (s.n.attrs.objName || s.n.attrs.alt || 'Εικόνα').replace(/[\\/:*?"<>|]+/g, '_').slice(0, 40) + '.' + ext });
}
async function linkToFile() {
  closeMenus(); const s = need(); if (!s) return;
  if (!P.isDesktop) return toast('Η σύνδεση με αρχείο χρειάζεται την εφαρμογή υπολογιστή.');
  const f = await P.openFile(); if (!f) return;
  const src = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(new Blob([f.data])); });
  setAttrs(s.pos, { src, linkPath: f.path, origSrc: null, fx: null });
  toast('Η εικόνα συνδέθηκε με το αρχείο· με «Ενημέρωση συνδέσεων» ξαναδιαβάζεται από τον δίσκο.');
}
async function updateLinks() {
  let n = 0; const tr = editor.state.tr;
  const list = []; editor.state.doc.descendants((node, pos) => { if (node.type.name === 'image' && node.attrs.linkPath) list.push({ node, pos }); return true; });
  for (const { node, pos } of list) { try { const f = await P.readPath(node.attrs.linkPath); const src = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(new Blob([f.data])); }); tr.setNodeMarkup(pos, undefined, { ...node.attrs, src }); n++; } catch { /* */ } }
  editor.view.dispatch(tr); toast(`Ενημερώθηκαν ${n} συνδεδεμένες εικόνες.`);
}

/* =================== Παράθυρο «Μορφοποίηση εικόνας» =================== */
function formatPane() {
  let p = $('#fmtPicPane');
  if (!p) {
    p = document.createElement('aside'); p.id = 'fmtPicPane'; p.className = 'side fmtpic-pane'; p.hidden = true;
    $('.workspace').appendChild(p);
    p.addEventListener('input', debounceApply);
    p.addEventListener('click', (e) => { const b = e.target.closest('[data-fp]'); if (!b) return; if (b.dataset.fp === 'close') p.hidden = true; if (b.dataset.fp === 'reset') { const s = selImg(); if (s) setAttrs(s.pos, resetAttrs(s.n)); renderPane(); } });
    editor.on('selectionUpdate', () => { if (!p.hidden) renderPane(); });
  }
  p.hidden = !p.hidden; if (!p.hidden) renderPane();
}
let applyT = null;
function debounceApply() { clearTimeout(applyT); applyT = setTimeout(() => { const g = (id) => $('#' + id); if (!g('fpB')) return; const num = (id) => +g(id).value || 0;
  applyFx({ brightness: num('fpB') || null, contrast: num('fpC') || null, sharpness: num('fpS') || null, saturation: num('fpSat') === 100 ? null : num('fpSat'), temperature: num('fpTemp') || null, transparency: num('fpT') || null, border: num('fpBW') ? { width: num('fpBW'), color: g('fpBC').value, dash: g('fpBD').value } : null, shadow: g('fpSh').checked ? { blur: 8, dx: 5, dy: 5 } : null, glow: num('fpGl') ? { size: num('fpGl'), color: g('fpGlC').value } : null, softEdges: num('fpSoft') || null, reflection: g('fpRefl').checked || null, bevel: g('fpBev').checked || null });
  const s = selImg(); const alt = g('fpAlt').value.trim(); if (s && alt !== (s.n.attrs.alt || '')) setAttrs(s.pos, { alt: alt || null });
}, 350); }
function renderPane() {
  const p = $('#fmtPicPane'); const s = selImg(); const fx = s?.n.attrs.fx || {};
  if (!s) { p.innerHTML = '<div class="side-h">Μορφοποίηση εικόνας <button class="btn sm" data-fp="close">×</button></div><p class="muted small" style="padding:0 14px">Επίλεξε μια εικόνα.</p>'; return; }
  const sl = (id, label, min, max, v, unit = '%') => `<label>${label} <output>${v}${unit}</output></label><input type="range" id="${id}" min="${min}" max="${max}" value="${v}" oninput="this.previousElementSibling.querySelector('output').textContent=this.value+'${unit}'">`;
  p.innerHTML = `<div class="side-h">Μορφοποίηση εικόνας <button class="btn sm" data-fp="close">×</button></div><div class="fp-body">
    <details open><summary>Διορθώσεις εικόνας</summary>${sl('fpB', 'Φωτεινότητα', -80, 80, fx.brightness || 0)}${sl('fpC', 'Αντίθεση', -80, 80, fx.contrast || 0)}${sl('fpS', 'Ευκρίνεια', -100, 100, fx.sharpness || 0)}</details>
    <details open><summary>Χρώμα εικόνας</summary>${sl('fpSat', 'Κορεσμός', 0, 300, fx.saturation ?? 100)}${sl('fpTemp', 'Θερμοκρασία', -100, 100, fx.temperature || 0, '')}</details>
    <details open><summary>Διαφάνεια</summary>${sl('fpT', 'Διαφάνεια', 0, 100, fx.transparency || 0)}</details>
    <details><summary>Γραμμή (περίγραμμα)</summary><label>Πάχος <output>${fx.border?.width || 0}</output> px</label><input type="range" id="fpBW" min="0" max="20" value="${fx.border?.width || 0}"><label>Χρώμα</label><input type="color" id="fpBC" value="${fx.border?.color || '#000000'}"><label>Παύλες</label><select id="fpBD"><option value="">Συνεχής</option><option value="dash">Διακεκομμένη</option><option value="dot">Τελείες</option></select></details>
    <details><summary>Εφέ</summary><label class="tg"><input type="checkbox" id="fpSh" ${fx.shadow ? 'checked' : ''}> Σκιά</label><br>${sl('fpGl', 'Λάμψη', 0, 40, fx.glow?.size || 0, 'px')}<input type="color" id="fpGlC" value="${fx.glow?.color || '#ffd54f'}">${sl('fpSoft', 'Απαλές άκρες', 0, 40, fx.softEdges || 0)}<label class="tg"><input type="checkbox" id="fpRefl" ${fx.reflection ? 'checked' : ''}> Αντανάκλαση</label><br><label class="tg"><input type="checkbox" id="fpBev" ${fx.bevel ? 'checked' : ''}> Λοξότμηση (ανάγλυφο)</label></details>
    <details><summary>Εναλλακτικό κείμενο</summary><textarea id="fpAlt" rows="3">${escHtml(s.n.attrs.alt || '')}</textarea></details>
    <div class="ms-row"><button class="pill sm" data-fp="reset">Επαναφορά εικόνας</button></div></div>`;
  $('#fpBD').value = fx.border?.dash || '';
}

/* =================== Σχήματα =================== */
export const SHAPE_KINDS = { rect: 'Ορθογώνιο', rounded: 'Στρογγυλεμένο ορθογώνιο', ellipse: 'Έλλειψη', triangle: 'Τρίγωνο', arrow: 'Βέλος', star: 'Αστέρι', callout: 'Επεξήγηση', diamond: 'Ρόμβος', hexagon: 'Εξάγωνο', heart: 'Καρδιά', cloud: 'Σύννεφο', banner: 'Κορδέλα', line: 'Γραμμή' };
export const EXTRA = {
  diamond: 'M100 4 L196 60 L100 116 L4 60 Z', hexagon: 'M50 4 H150 L196 60 L150 116 H50 L4 60 Z',
  heart: 'M100 34 C100 6 50 0 26 22 C0 48 30 86 100 116 C170 86 200 48 174 22 C150 0 100 6 100 34 Z',
  cloud: 'M50 100 C20 100 8 76 26 60 C14 36 44 18 64 32 C74 8 120 6 132 30 C156 16 188 36 176 62 C196 74 186 104 158 100 Z',
  banner: 'M4 20 H196 L176 60 L196 100 H4 L24 60 Z',
};
export function shapeSvg2(s) {
  const fill = s.fill || '#c7d2fe'; const stroke = s.stroke || '#1f2937'; const sw = s.strokeW ?? 2; const W = 200; const H = 120;
  let geo = s.kind === 'custom' ? `<path d="${polysToD(s.polys || [], s.smooth, s.open)}" fill="${s.open ? 'none' : fill}" fill-rule="evenodd" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round"${s.stretch ? ' vector-effect="non-scaling-stroke"' : ''}/>` : SHAPES[s.kind] ? SHAPES[s.kind](fill).replace(/stroke="#1f2937"/g, `stroke="${stroke}"`).replace(/stroke-width="\d+"/, `stroke-width="${sw}"`) : `<path d="${EXTRA[s.kind] || EXTRA.diamond}" fill="${fill}" stroke="${stroke}" stroke-width="${sw}"/>`;
  const fx = s.shadow ? '<defs><filter id="s" x="-20%" y="-20%" width="140%" height="140%"><feDropShadow dx="3" dy="3" stdDeviation="3" flood-opacity=".35"/></filter></defs>' : s.glow ? `<defs><filter id="s" x="-30%" y="-30%" width="160%" height="160%"><feDropShadow dx="0" dy="0" stdDeviation="5" flood-color="${s.glow}"/></filter></defs>` : '';
  let text = '';
  if (s.text) {
    const size = s.fontSize || 16; const maxCh = Math.max(4, Math.floor((W - 2 * (s.pad ?? 12)) / (size * 0.55)));
    const lines = []; for (const para of String(s.text).split('\n')) { let cur = ''; for (const w of para.split(/\s+/)) { if ((cur + ' ' + w).trim().length > maxCh && cur) { lines.push(cur); cur = w; } else cur = (cur + ' ' + w).trim(); } lines.push(cur); }
    const lh = size * 1.2; const total = lines.length * lh; const y0 = s.valign === 'top' ? (s.pad ?? 12) + size : s.valign === 'bottom' ? H - (s.pad ?? 12) - total + size : H / 2 - total / 2 + size * 0.85;
    const anchor = s.align === 'left' ? 'start' : s.align === 'right' ? 'end' : 'middle'; const tx = s.align === 'left' ? (s.pad ?? 12) : s.align === 'right' ? W - (s.pad ?? 12) : W / 2;
    const wa = s.wordart || '';
    if (wa === 'archUp' || wa === 'archDown' || wa === 'circle') {
      const path = wa === 'archUp' ? 'M20 100 Q100 0 180 100' : wa === 'archDown' ? 'M20 20 Q100 120 180 20' : 'M100 60 m-50 0 a50 50 0 1 1 100 0 a50 50 0 1 1 -100 0';
      text = `<defs><path id="tp" d="${path}"/></defs><text font-size="${size}" font-family="${s.font || 'Segoe UI, sans-serif'}" font-weight="${s.bold ? 700 : 400}" fill="${s.textFill || '#111'}"${s.textStroke ? ` stroke="${s.textStroke}" stroke-width="1"` : ''}><textPath href="#tp" startOffset="50%" text-anchor="middle">${escHtml(String(s.text).replace(/\n/g, ' '))}</textPath></text>`;
    } else {
      text = `<text font-size="${size}" font-family="${s.font || 'Segoe UI, sans-serif'}" font-weight="${s.bold ? 700 : 400}" text-anchor="${anchor}" fill="${s.textFill || '#111'}"${s.textStroke ? ` stroke="${s.textStroke}" stroke-width="1"` : ''}${wa === 'wave' ? ' transform="skewY(-6) translate(0,10)"' : wa === 'slant' ? ' transform="rotate(-8 100 60)"' : ''}>${lines.map((l, i) => `<tspan x="${tx}" y="${y0 + i * lh}">${escHtml(l)}</tspan>`).join('')}</text>`;
    }
  }
  if (s.rot3d && (s.rot3d.x || s.rot3d.y)) {
    const g = s.kind === 'custom' ? { polys: s.polys || [], smooth: s.smooth, open: s.open } : sampleGeometry(geo); const pr = projector(s.rot3d);
    geo = `<path d="${polysToD(g.polys.map((p) => p.map(pr)), g.smooth, g.open)}" fill="${g.open ? 'none' : fill}" fill-rule="evenodd" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round"/>`;
    if (text) text = `<g transform="${affineOf(pr)}">${text}</g>`;
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"${s.stretch ? ' preserveAspectRatio="none"' : ''}>${fx}<g${fx ? ' filter="url(#s)"' : ''}${s.opacity != null ? ` opacity="${s.opacity}"` : ''}>${geo}</g>${text}</svg>`;
}
async function shapeDialog(pos = selImg()?.pos) {
  closeMenus(); const n = pos != null ? editor.state.doc.nodeAt(pos) : null;
  const s = { kind: 'rounded', fill: '#c7d2fe', stroke: '#1f2937', strokeW: 2, text: '', fontSize: 16, textFill: '#111111', align: 'center', valign: 'middle', pad: 12, ...(n?.attrs.shape || {}) };
  const r = await dialog(n ? 'Μορφοποίηση σχήματος' : 'Νέο σχήμα', `<div class="grid2"><div><label>Σχήμα</label><select id="shK">${s.kind === 'custom' ? '<option value="custom" selected>Ελεύθερο σχήμα</option>' : ''}${Object.entries(SHAPE_KINDS).map(([k, l]) => `<option value="${k}" ${k === s.kind ? 'selected' : ''}>${l}</option>`).join('')}</select></div><div><label>Γέμισμα</label><div class="ms-row"><input type="color" id="shF" value="${s.fill === 'none' ? '#ffffff' : s.fill}"><label class="tg"><input type="checkbox" id="shNoF" ${s.fill === 'none' ? 'checked' : ''}> Χωρίς</label></div></div>
    <div><label>Περίγραμμα</label><div class="ms-row"><input type="color" id="shS" value="${s.stroke === 'none' ? '#000000' : s.stroke}"><input type="number" id="shSW" min="0" max="12" value="${s.strokeW}" style="width:60px"> px</div></div><div><label>Εφέ</label><select id="shFx"><option value="">Κανένα</option><option value="shadow">Σκιά</option><option value="glow">Λάμψη</option></select></div></div>
    <label>Κείμενο μέσα στο σχήμα</label><textarea id="shT" rows="2">${escHtml(s.text)}</textarea>
    <div class="grid3"><div><label>Μέγεθος</label><input type="number" id="shFS" min="6" max="60" value="${s.fontSize}"></div><div><label>Χρώμα κειμένου</label><input type="color" id="shTF" value="${s.textFill}"></div><div><label>Περίγραμμα κειμένου</label><input type="color" id="shTS" value="${s.textStroke || '#000000'}"><label class="tg small"><input type="checkbox" id="shTSon" ${s.textStroke ? 'checked' : ''}> ναι</label></div>
    <div><label>Στοίχιση</label><select id="shA"><option value="left">Αριστερά</option><option value="center">Κέντρο</option><option value="right">Δεξιά</option></select></div><div><label>Κατακόρυφη</label><select id="shV"><option value="top">Επάνω</option><option value="middle">Μέση</option><option value="bottom">Κάτω</option></select></div><div><label>Εσωτερικό περιθώριο</label><input type="number" id="shP" min="0" max="40" value="${s.pad}"></div></div>
    <div class="grid2"><div><label>Μετασχηματισμός (WordArt)</label><select id="shW"><option value="">Κανένας</option><option value="archUp">Τόξο επάνω</option><option value="archDown">Τόξο κάτω</option><option value="circle">Κύκλος</option><option value="wave">Κύμα</option><option value="slant">Κλίση</option></select></div><div><label class="tg"><input type="checkbox" id="shBold" ${s.bold ? 'checked' : ''}> Έντονα</label></div></div>
    <label>Προεπισκόπηση</label><div class="preview" id="shPrev" style="height:140px"></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: n ? 'OK' : 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    d.querySelector('#shA').value = s.align; d.querySelector('#shV').value = s.valign; d.querySelector('#shW').value = s.wordart || ''; d.querySelector('#shFx').value = s.shadow ? 'shadow' : s.glow ? 'glow' : '';
    const read = () => ({ polys: s.polys, smooth: s.smooth, open: s.open, stretch: s.stretch, rot3d: s.rot3d, kind: d.querySelector('#shK').value, fill: d.querySelector('#shNoF').checked ? 'none' : d.querySelector('#shF').value, stroke: d.querySelector('#shS').value, strokeW: +d.querySelector('#shSW').value, text: d.querySelector('#shT').value, fontSize: +d.querySelector('#shFS').value || 16, textFill: d.querySelector('#shTF').value, textStroke: d.querySelector('#shTSon').checked ? d.querySelector('#shTS').value : null, align: d.querySelector('#shA').value, valign: d.querySelector('#shV').value, pad: +d.querySelector('#shP').value, wordart: d.querySelector('#shW').value || null, bold: d.querySelector('#shBold').checked, shadow: d.querySelector('#shFx').value === 'shadow', glow: d.querySelector('#shFx').value === 'glow' ? '#ffd54f' : null });
    const prev = () => { d.querySelector('#shPrev').innerHTML = shapeSvg2(read()).replace(/width="200" height="120"/, 'style="max-height:130px"'); };
    d.querySelectorAll('input,select,textarea').forEach((x) => x.addEventListener('input', prev)); prev(); d._read = read;
  });
  if (r !== 'ok') return;
  const spec = $('#dlg')._read(); const src = svgToDataUrl(shapeSvg2(spec));
  if (n) setAttrs(pos, { src, shape: spec, origSrc: null, fx: null, alt: n.attrs.alt || spec.text || SHAPE_KINDS[spec.kind] });
  else ch().insertContent({ type: 'image', attrs: { src, width: 200, shape: spec, alt: spec.text || SHAPE_KINDS[spec.kind] } }).run();
}

/* =================== Εικονίδια =================== */
async function iconDialog(pos = selImg()?.pos) {
  closeMenus(); const n = editor.state.doc.nodeAt(pos); const ic = n?.attrs.icon; if (!ic) return toast('Επίλεξε ένα εικονίδιο που εισήχθη από το DOC.');
  const r = await dialog('Μορφοποίηση εικονιδίου', `<div class="grid2"><div><label>Χρώμα γραμμής</label><input type="color" id="icC" value="${ic.color || '#1f6feb'}"></div><div><label>Γέμισμα</label><div class="ms-row"><input type="color" id="icF" value="${ic.fill || '#ffffff'}"><label class="tg"><input type="checkbox" id="icFon" ${ic.fill ? 'checked' : ''}> ναι</label></div></div><div><label>Πάχος γραμμής</label><input type="number" id="icW" min="0.5" max="4" step="0.25" value="${ic.stroke || 2}"></div></div><label class="tg"><input type="checkbox" id="icShape"> Μετατροπή σε σχήμα (με γέμισμα και κείμενο)</label>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const spec = { ...ic, color: $('#icC').value, fill: $('#icFon').checked ? $('#icF').value : null, stroke: +$('#icW').value || 2 };
  const node = ICONS[ic.name.split('-').map((p) => p[0].toUpperCase() + p.slice(1)).join('')]; if (!node) return toast('Το εικονίδιο δεν βρέθηκε για επαναχρωματισμό.');
  const inner = (node[0] === 'svg' ? node[2] : node).map(([tag, attrs]) => `<${tag} ${Object.entries(attrs).map(([k, v]) => `${k}="${v}"`).join(' ')}/>`).join('');
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 24 24" fill="${spec.fill || 'none'}" stroke="${spec.color}" stroke-width="${spec.stroke}" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>`;
  setAttrs(pos, { src: svgToDataUrl(svg), icon: spec, origSrc: null, fx: null });
  if ($('#icShape').checked) toast('Το εικονίδιο μπορεί πλέον να αλλάξει χρώμα και γέμισμα· για κείμενο χρησιμοποίησε ένα σχήμα από Εισαγωγή → Σχήματα.');
}

/* =================== Γραφήματα =================== */
async function chartDialog(pos = selImg()?.pos, fresh = false) {
  closeMenus(); const n = !fresh && pos != null ? editor.state.doc.nodeAt(pos) : null;
  const c = n?.attrs.chart ? JSON.parse(JSON.stringify(n.attrs.chart)) : defaultChart();
  const toText = (cc) => [['', ...cc.series.map((s) => s.name)].join('\t'), ...cc.labels.map((l, i) => [l, ...cc.series.map((s) => s.values[i] ?? '')].join('\t'))].join('\n');
  const fromText = (t) => { const rows = t.split(/\r?\n/).filter((x) => x.trim()).map((l) => l.split(/\t|;/)); if (rows.length < 2) return null; const head = rows[0].slice(1); return { labels: rows.slice(1).map((r) => r[0]), series: head.map((h, j) => ({ name: h || `Σειρά ${j + 1}`, values: rows.slice(1).map((r) => parseFloat(String(r[j + 1] ?? '').replace(',', '.')) || 0) })) }; };
  const tpls = store.get('chartTemplates', []);
  const r = await dialog(n ? 'Επεξεργασία γραφήματος' : 'Εισαγωγή γραφήματος', `<div class="chart-dlg"><div><div class="grid2"><div><label>Τύπος</label><select id="cdT">${Object.entries(CHART_TYPES).map(([k, l]) => `<option value="${k}">${l}</option>`).join('')}</select></div><div><label>Τίτλος</label><input type="text" id="cdTitle" value="${escHtml(c.title)}"></div>
      <div><label>Χρώματα</label><select id="cdPal">${Object.keys(PALETTES).map((k) => `<option>${k}</option>`).join('')}</select></div><div><label>Στυλ</label><select id="cdStyle"><option value="flat">Επίπεδο</option><option value="gradient">Διαβάθμιση</option><option value="shadow">Σκιά</option><option value="outline">Περίγραμμα</option><option value="dark">Σκούρο</option></select></div>
      <div><label>Υπόμνημα</label><select id="cdLeg"><option value="bottom">Κάτω</option><option value="top">Επάνω</option><option value="right">Δεξιά</option><option value="none">Κανένα</option></select></div><div><label>Πρότυπο</label><select id="cdTpl"><option value="">(κανένα)</option>${tpls.map((t, i) => `<option value="${i}">${escHtml(t.name)}</option>`).join('')}</select></div>
      <div><label>Τίτλος άξονα X</label><input type="text" id="cdX" value="${escHtml(c.xTitle || '')}"></div><div><label>Τίτλος άξονα Y</label><input type="text" id="cdY" value="${escHtml(c.yTitle || '')}"></div></div>
      <div class="checks2"><label><input type="checkbox" id="cdDL" ${c.dataLabels ? 'checked' : ''}> Ετικέτες δεδομένων</label><label><input type="checkbox" id="cdGrid" ${c.gridlines ? 'checked' : ''}> Γραμμές πλέγματος</label><label><input type="checkbox" id="cdTrend" ${c.trendline ? 'checked' : ''}> Γραμμή τάσης</label><label><input type="checkbox" id="cdTable" ${c.dataTable ? 'checked' : ''}> Πίνακας δεδομένων</label></div>
      <label>Δεδομένα (όπως στο Excel: πρώτη γραμμή ονόματα σειρών, πρώτη στήλη κατηγορίες· χωρισμός με Tab ή ;)</label><textarea id="cdData" style="height:130px;font-family:Consolas,monospace;font-size:12px">${escHtml(toText(c))}</textarea>
      <div class="ms-row"><button type="button" class="pill sm" id="cdSwitch">Εναλλαγή γραμμής/στήλης</button><button type="button" class="pill sm" id="cdSaveTpl">Αποθήκευση ως προτύπου…</button></div></div>
    <div><label>Προεπισκόπηση</label><div class="chart-prev" id="cdPrev"></div></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: n ? 'OK' : 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    const g = (id) => d.querySelector('#' + id);
    g('cdT').value = c.type; g('cdPal').value = c.palette; g('cdStyle').value = c.style; g('cdLeg').value = c.legend;
    const read = () => ({ ...c, ...(fromText(g('cdData').value) || {}), type: g('cdT').value, title: g('cdTitle').value, palette: g('cdPal').value, style: g('cdStyle').value, legend: g('cdLeg').value, xTitle: g('cdX').value, yTitle: g('cdY').value, dataLabels: g('cdDL').checked, gridlines: g('cdGrid').checked, trendline: g('cdTrend').checked, dataTable: g('cdTable').checked });
    const prev = () => { g('cdPrev').innerHTML = chartSvg2(read()).replace(/width="\d+" height="\d+"/, 'style="width:100%;height:auto"'); };
    d.querySelectorAll('input,select,textarea').forEach((x) => x.addEventListener('input', prev));
    g('cdSwitch').onclick = () => { const cc = read(); const sw = { labels: cc.series.map((s) => s.name), series: cc.labels.map((l, i) => ({ name: l, values: cc.series.map((s) => s.values[i] || 0) })) }; g('cdData').value = toText({ ...cc, ...sw }); prev(); };
    g('cdSaveTpl').onclick = () => { const nm = prompt('Όνομα προτύπου γραφήματος:'); if (!nm) return; const cc = read(); store.set('chartTemplates', [...store.get('chartTemplates', []).filter((t) => t.name !== nm), { name: nm, type: cc.type, palette: cc.palette, style: cc.style, legend: cc.legend, dataLabels: cc.dataLabels, gridlines: cc.gridlines, trendline: cc.trendline, dataTable: cc.dataTable }]); toast(`Το πρότυπο «${escHtml(nm)}» αποθηκεύτηκε.`); };
    g('cdTpl').onchange = () => { const t = tpls[+g('cdTpl').value]; if (!t) return; g('cdT').value = t.type; g('cdPal').value = t.palette; g('cdStyle').value = t.style; g('cdLeg').value = t.legend; g('cdDL').checked = t.dataLabels; g('cdGrid').checked = t.gridlines; g('cdTrend').checked = t.trendline; g('cdTable').checked = t.dataTable; prev(); };
    d._read = read; prev();
  });
  if (r !== 'ok') return;
  const spec = $('#dlg')._read(); const src = svgToDataUrl(chartSvg2(spec));
  if (n) setAttrs(pos, { src, chart: spec, origSrc: null, fx: null, alt: spec.title || 'Γράφημα' });
  else ch().insertContent({ type: 'image', attrs: { src, width: 560, chart: spec, alt: spec.title || 'Γράφημα' } }).run();
}

/* =================== Εξισώσεις =================== */
/** Βασική μετατροπή UnicodeMath → LaTeX (κλάσματα a/b, ρίζες √, δείκτες/εκθέτες, ελληνικά, σύμβολα). */
export function unicodeMathToLatex(s) {
  const MAP = { 'α': '\\alpha', 'β': '\\beta', 'γ': '\\gamma', 'δ': '\\delta', 'ε': '\\epsilon', 'θ': '\\theta', 'λ': '\\lambda', 'μ': '\\mu', 'π': '\\pi', 'σ': '\\sigma', 'φ': '\\phi', 'ω': '\\omega', 'Δ': '\\Delta', 'Σ': '\\sum', '∑': '\\sum', '∫': '\\int', '∞': '\\infty', '≤': '\\leq', '≥': '\\geq', '≠': '\\neq', '±': '\\pm', '×': '\\times', '·': '\\cdot', '→': '\\rightarrow', '∂': '\\partial', '∈': '\\in', '≈': '\\approx' };
  let t = s.replace(/[αβγδεθλμπσφωΔΣ∑∫∞≤≥≠±×·→∂∈≈]/g, (c) => MAP[c] + ' ');
  t = t.replace(/√\(([^()]*)\)/g, '\\sqrt{$1}').replace(/√(\w+)/g, '\\sqrt{$1}');
  for (let k = 0; k < 4; k++) t = t.replace(/\(([^()]+)\)\/\(([^()]+)\)/g, '\\frac{$1}{$2}').replace(/(\w+|\})\/(\w+|\\[a-z]+)/g, '\\frac{$1}{$2}');
  t = t.replace(/\^\(([^()]*)\)/g, '^{$1}').replace(/_\(([^()]*)\)/g, '_{$1}');
  return t.trim();
}
async function editEquation2(pos = null, a0 = {}) {
  closeMenus();
  const a = { latex: 'x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}', display: false, align: null, num: null, linear: false, ...a0 };
  const r = await dialog(pos == null ? 'Νέα εξίσωση' : 'Επεξεργασία εξίσωσης', `<div class="ms-row"><label class="tg"><input type="radio" name="eqIn" value="latex" checked> LaTeX</label><label class="tg"><input type="radio" name="eqIn" value="unicode"> UnicodeMath</label><button type="button" class="pill sm" id="eqText">Κανονικό κείμενο</button><button type="button" class="pill sm" id="eqMml">Αντιγραφή ως MathML</button><button type="button" class="pill sm" id="eqLin">Αντιγραφή ως γραμμική</button></div>
    <textarea id="eqTex" style="height:70px;font-family:Consolas,monospace">${escHtml(a.latex)}</textarea>
    <div class="chips">${[['x^{2}', 'x²'], ['x_{i}', 'xᵢ'], ['\\frac{a}{b}', 'α/β'], ['\\sqrt{x}', '√'], ['\\sum_{i=1}^{n}', '∑'], ['\\int_{a}^{b}', '∫'], ['\\lim_{x \\to \\infty}', 'lim'], ['\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}', '( ⋮ )'], ['\\pi', 'π'], ['\\alpha', 'α'], ['\\beta', 'β'], ['\\infty', '∞'], ['\\leq', '≤'], ['\\geq', '≥'], ['\\neq', '≠'], ['\\pm', '±'], ['\\cdot', '·'], ['\\rightarrow', '→']].map(([t, l]) => `<button type="button" class="pill sm" data-tex="${escHtml(t)}">${l}</button>`).join('')}</div>
    <div class="grid3"><div><label class="tg"><input type="checkbox" id="eqDisp" ${a.display ? 'checked' : ''}> Εμφάνιση σε δική της γραμμή</label></div><div><label>Στοίχιση</label><select id="eqAl"><option value="">Κέντρο ως ομάδα</option><option value="left">Αριστερά</option><option value="center">Κέντρο</option><option value="right">Δεξιά</option></select></div><div><label>Αρίθμηση (#)</label><input type="text" id="eqNum" placeholder="π.χ. 1 ή 2.3" value="${escHtml(a.num || '')}"></div></div>
    <label class="tg"><input type="checkbox" id="eqLinear" ${a.linear ? 'checked' : ''}> Γραμμική μορφή (εμφάνιση του κώδικα αντί για επαγγελματική)</label>
    <label>Προεπισκόπηση</label><div class="preview" id="eqPrev"></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: pos == null ? 'Εισαγωγή' : 'Ενημέρωση', value: 'ok', primary: true }], async (d) => {
    const temml = (await import('temml')).default; const ta = d.querySelector('#eqTex'); d.querySelector('#eqAl').value = a.align || '';
    const tex = () => (d.querySelector('input[name="eqIn"]:checked').value === 'unicode' ? unicodeMathToLatex(ta.value) : ta.value);
    const upd = () => { let t = tex(); const m = t.match(/#\s*\(?([\w.]+)\)?\s*$/); if (m) { d.querySelector('#eqNum').value = m[1]; t = t.slice(0, m.index); } try { d.querySelector('#eqPrev').innerHTML = temml.renderToString(t, { displayMode: true, throwOnError: false }); } catch { d.querySelector('#eqPrev').textContent = '…'; } };
    ta.addEventListener('input', upd); d.querySelectorAll('input[name="eqIn"]').forEach((x) => x.addEventListener('change', upd)); upd();
    d.querySelectorAll('[data-tex]').forEach((b) => b.addEventListener('click', () => { const s = ta.selectionStart; ta.value = ta.value.slice(0, s) + b.dataset.tex + ta.value.slice(ta.selectionEnd); ta.focus(); upd(); }));
    d.querySelector('#eqText').onclick = () => { const s = ta.selectionStart; const e = ta.selectionEnd; ta.value = ta.value.slice(0, s) + '\\text{' + (ta.value.slice(s, e) || 'κείμενο') + '}' + ta.value.slice(e); upd(); };
    d.querySelector('#eqMml').onclick = async () => { const mml = temml.renderToString(tex(), { displayMode: !!d.querySelector('#eqDisp').checked, xml: true }); await navigator.clipboard.writeText(mml).catch(() => {}); toast('Η εξίσωση αντιγράφηκε ως MathML.'); };
    d.querySelector('#eqLin').onclick = async () => { await navigator.clipboard.writeText(tex()).catch(() => {}); toast('Η εξίσωση αντιγράφηκε σε γραμμική μορφή.'); };
    d._tex = () => { let t = tex(); const m = t.match(/#\s*\(?([\w.]+)\)?\s*$/); if (m) t = t.slice(0, m.index); return t.trim(); };
  });
  if (r !== 'ok') return;
  const attrs = { latex: $('#dlg')._tex(), display: $('#eqDisp').checked || !!$('#eqNum').value.trim(), align: $('#eqAl').value || null, num: $('#eqNum').value.trim() || null, linear: $('#eqLinear').checked };
  if (!attrs.latex) return;
  if (pos == null) ch().insertContent({ type: 'equation', attrs }).run();
  else editor.chain().focus().command(({ tr }) => { tr.setNodeMarkup(pos, undefined, attrs); return true; }).run();
}

/* =================== Ribbon =================== */
function pictureRibbon() {
  const panel = $('[data-panel="picture"]'); if (!panel || $('#picAdjust')) return;
  const prevCss = (v) => { const f = []; if (v.brightness) f.push(`brightness(${1 + v.brightness / 100})`); if (v.contrast) f.push(`contrast(${1 + v.contrast / 100})`); if (v.saturation != null) f.push(`saturate(${v.saturation / 100})`); if (v.temperature) f.push(v.temperature > 0 ? `sepia(${v.temperature / 200})` : `hue-rotate(${v.temperature / 4}deg) saturate(1.2)`); if (v.gray) f.push('grayscale(1)'); if (v.sepia) f.push('sepia(1)'); if (v.invert) f.push('invert(1)'); if (v.recolor) f.push(`grayscale(1) sepia(1) hue-rotate(${{ '#1f4e79': 170, '#7b2c2c': -40, '#375623': 50, '#7f6000': 0 }[v.recolor] || 0}deg) saturate(2)`); if (v.sharpness < 0 || v.artistic === 'blur') f.push(`blur(${v.artistic ? 2 : -v.sharpness / 25}px)`); if (v.artistic === 'pencil' || v.artistic === 'line' || v.artistic === 'photocopy') f.push('grayscale(1) contrast(2.5)'); if (v.artistic === 'posterize' || v.artistic === 'paint') f.push('contrast(1.6) saturate(1.6)'); if (v.artistic === 'glowEdges') f.push('invert(1) contrast(2)'); return f.length ? `filter:${f.join(' ')}` : ''; };
  const presets = (attr, list) => list.map(([v, l, style]) => `<button class="fx-cell" data-${attr}='${JSON.stringify(v)}' title="${l}"><span style="${style || prevCss(v)}"></span><small>${l}</small></button>`).join('');
  panel.insertAdjacentHTML('afterbegin', `<div class="group" id="picAdjust"><div class="row">
    <button class="btn big" data-cmd="removeBg"><i data-lucide="eraser"></i><span>Κατάργηση φόντου</span></button>
    <div class="col">
      <div class="dropdown"><button class="btn lbl" data-cmd="corrMenu"><i data-lucide="sun"></i><span>Διορθώσεις</span><i data-lucide="chevron-down" class="mini"></i></button><div class="menu fx-menu-grid" id="corrMenu"><div class="menu-h">Ευκρίνεια/Θάμπωμα</div>${presets('pfx', [[{ sharpness: -50 }, 'Θάμπωμα 50%'], [{ sharpness: -25 }, 'Θάμπωμα 25%'], [{ sharpness: 0 }, 'Κανονικό'], [{ sharpness: 25 }, 'Ευκρίνεια 25%'], [{ sharpness: 50 }, 'Ευκρίνεια 50%']])}<div class="menu-h">Φωτεινότητα/Αντίθεση</div>${presets('pfx', [[{ brightness: -40, contrast: 0 }, 'Φωτ. -40%'], [{ brightness: -20, contrast: 0 }, 'Φωτ. -20%'], [{ brightness: 0, contrast: 0 }, 'Κανονικό'], [{ brightness: 20, contrast: 0 }, 'Φωτ. +20%'], [{ brightness: 40, contrast: 0 }, 'Φωτ. +40%'], [{ brightness: 0, contrast: -40 }, 'Αντ. -40%'], [{ brightness: 0, contrast: -20 }, 'Αντ. -20%'], [{ brightness: 0, contrast: 20 }, 'Αντ. +20%'], [{ brightness: 0, contrast: 40 }, 'Αντ. +40%'], [{ brightness: 20, contrast: 20 }, 'Φωτ.+20 Αντ.+20']])}<div class="menu-sep"></div><button data-cmd="picFormatPane">Επιλογές διορθώσεων εικόνας…</button></div></div>
      <div class="dropdown"><button class="btn lbl" data-cmd="colorPicMenu"><i data-lucide="palette"></i><span>Χρώμα</span><i data-lucide="chevron-down" class="mini"></i></button><div class="menu fx-menu-grid" id="colorPicMenu"><div class="menu-h">Κορεσμός χρωμάτων</div>${presets('pfx', [[{ saturation: 0 }, '0%'], [{ saturation: 33 }, '33%'], [{ saturation: 66 }, '66%'], [{ saturation: 100 }, '100%'], [{ saturation: 200 }, '200%'], [{ saturation: 300 }, '300%']])}<div class="menu-h">Τόνος χρώματος</div>${presets('pfx', [[{ temperature: -80 }, 'Ψυχρό'], [{ temperature: -40 }, 'Δροσερό'], [{ temperature: 0 }, 'Ουδέτερο'], [{ temperature: 40 }, 'Ζεστό'], [{ temperature: 80 }, 'Θερμό']])}<div class="menu-h">Επαναχρωματισμός</div>${presets('pfx', [[{ recolor: null, gray: null, sepia: null }, 'Χωρίς'], [{ gray: true }, 'Κλίμακα του γκρι'], [{ sepia: 1 }, 'Σέπια'], [{ recolor: '#1f4e79' }, 'Μπλε'], [{ recolor: '#7b2c2c' }, 'Κόκκινο'], [{ recolor: '#375623' }, 'Πράσινο'], [{ recolor: '#7f6000' }, 'Χρυσό'], [{ invert: true }, 'Αρνητικό']])}<div class="menu-sep"></div><button data-cmd="setTransparentColor">Ορισμός διαφανούς χρώματος…</button><button data-cmd="picFormatPane">Επιλογές χρώματος εικόνας…</button></div></div>
      <div class="dropdown"><button class="btn lbl" data-cmd="artMenu"><i data-lucide="brush"></i><span>Καλλιτεχνικά εφέ</span><i data-lucide="chevron-down" class="mini"></i></button><div class="menu fx-menu-grid" id="artMenu">${presets('pfx', [[{ artistic: null }, 'Κανένα'], [{ artistic: 'pencil' }, 'Σκίτσο με μολύβι'], [{ artistic: 'line' }, 'Σχέδιο γραμμών'], [{ artistic: 'paint' }, 'Πινελιές'], [{ artistic: 'posterize' }, 'Αφίσα'], [{ artistic: 'mosaic' }, 'Ψηφιδωτό'], [{ artistic: 'blur' }, 'Θάμπωμα'], [{ artistic: 'glass' }, 'Γυαλί'], [{ artistic: 'grain' }, 'Κόκκος φιλμ'], [{ artistic: 'glowEdges' }, 'Λαμπερές άκρες'], [{ artistic: 'photocopy' }, 'Φωτοαντίγραφο']])}</div></div>
    </div><div class="col">
      <div class="dropdown"><button class="btn lbl" data-cmd="transpMenu"><i data-lucide="blend"></i><span>Διαφάνεια</span><i data-lucide="chevron-down" class="mini"></i></button><div class="menu fx-menu-grid" id="transpMenu">${presets('pfx', [0, 15, 30, 50, 65, 80, 95].map((v) => [{ transparency: v }, v + '%', `opacity:${1 - v / 100}`]))}</div></div>
      <button class="btn lbl" data-cmd="compressPics"><i data-lucide="minimize"></i><span>Συμπίεση εικόνων</span></button>
      <div class="dropdown"><button class="btn lbl" data-cmd="resetPicMenu"><i data-lucide="rotate-ccw"></i><span>Επαναφορά εικόνας</span><i data-lucide="chevron-down" class="mini"></i></button><div class="menu list-menu" id="resetPicMenu"><button data-cmd="resetPicture">Επαναφορά εικόνας</button><button data-cmd="resetPictureSize">Επαναφορά εικόνας και μεγέθους</button><div class="menu-sep"></div><button data-cmd="linkPicture">Σύνδεση με αρχείο…</button><button data-cmd="updatePicLinks">Ενημέρωση συνδέσεων</button><button data-cmd="savePicture">Αποθήκευση ως εικόνας…</button></div></div>
    </div></div><label>Προσαρμογή</label></div>`);
  const styleGroup = [...panel.querySelectorAll('.group')].find((g) => g.querySelector('[data-frame-set]'));
  styleGroup?.querySelector('.row')?.insertAdjacentHTML('beforeend', `<div class="col">
    <div class="dropdown"><button class="btn lbl" data-cmd="picBorderMenu"><i data-lucide="square"></i><span>Περίγραμμα εικόνας</span><i data-lucide="chevron-down" class="mini"></i></button><div class="menu list-menu" id="picBorderMenu"><div class="pal-row">${['#000000', '#ffffff', '#1f4e79', '#c00000', '#00b050', '#ffc000', '#7030a0', '#808080'].map((c) => `<button class="sw" data-pborder-c="${c}" style="background:${c}"></button>`).join('')}</div><button data-pfx='{"border":null}'>Χωρίς περίγραμμα</button><div class="menu-h">Πάχος</div>${[0.75, 1.5, 3, 4.5, 6].map((w) => `<button data-pborder-w="${w}">${w} pt</button>`).join('')}<div class="menu-h">Παύλες</div><button data-pborder-d="">─────</button><button data-pborder-d="dash">- - - -</button><button data-pborder-d="dot">·······</button></div></div>
    <div class="dropdown"><button class="btn lbl" data-cmd="picFxMenu"><i data-lucide="sparkles"></i><span>Εφέ εικόνας</span><i data-lucide="chevron-down" class="mini"></i></button><div class="menu list-menu" id="picFxMenu"><button data-pfx='{"shadow":{"blur":8,"dx":5,"dy":5}}'>Σκιά</button><button data-pfx='{"shadow":null}'>Χωρίς σκιά</button><button data-pfx='{"reflection":true}'>Αντανάκλαση</button><button data-pfx='{"reflection":null}'>Χωρίς αντανάκλαση</button><button data-pfx='{"glow":{"size":10,"color":"#ffd54f"}}'>Λάμψη (χρυσή)</button><button data-pfx='{"glow":{"size":10,"color":"#5b9bd5"}}'>Λάμψη (μπλε)</button><button data-pfx='{"glow":null}'>Χωρίς λάμψη</button><button data-pfx='{"softEdges":10}'>Απαλές άκρες</button><button data-pfx='{"softEdges":null}'>Χωρίς απαλές άκρες</button><button data-pfx='{"bevel":true}'>Λοξότμηση</button><button data-pfx='{"bevel":null}'>Χωρίς λοξότμηση</button><div class="menu-sep"></div><button data-cmd="picFormatPane">Επιλογές εφέ…</button></div></div>
    <button class="btn lbl" data-cmd="picFormatPane"><i data-lucide="panel-right"></i><span>Μορφοποίηση εικόνας</span></button></div>`);
  const sizeGroup = [...panel.querySelectorAll('.group')].find((g) => g.querySelector('[data-img-size]'));
  sizeGroup?.querySelector('.row')?.insertAdjacentHTML('afterbegin', `<div class="dropdown"><button class="btn big" data-cmd="cropMenu"><i data-lucide="crop"></i><span>Περικοπή</span></button><div class="menu list-menu" id="cropMenu"><button data-cmd="cropPicture">Περικοπή…</button><div class="menu-h">Περικοπή σε σχήμα</div>${Object.entries({ ellipse: 'Κύκλος/έλλειψη', rounded: 'Στρογγυλεμένο', triangle: 'Τρίγωνο', diamond: 'Ρόμβος', hexagon: 'Εξάγωνο', star: 'Αστέρι', heart: 'Καρδιά' }).map(([k, l]) => `<button data-pfx='{"cropShape":"${k}"}'>${l}</button>`).join('')}<button data-pfx='{"cropShape":null}'>Χωρίς σχήμα</button><div class="menu-h">Αναλογία</div>${[['1', '1:1'], ['0.75', '3:4'], ['1.333', '4:3'], ['1.778', '16:9'], ['1.5', '3:2']].map(([v, l]) => `<button data-crop-ar="${v}">${l}</button>`).join('')}<div class="menu-sep"></div><button data-crop-ar="fill">Γέμισμα</button><button data-crop-ar="fit">Προσαρμογή</button></div></div>`);
  // καρτέλα «Μορφή σχήματος/γραφήματος» (χρησιμοποιεί την ίδια καρτέλα εικόνας με επιπλέον ομάδα)
  panel.insertAdjacentHTML('beforeend', `<div class="group" id="picObjGroup"><div class="row"><button class="btn big" data-cmd="editShape" id="pgShape"><i data-lucide="shapes"></i><span>Μορφή σχήματος</span></button><button class="btn big" data-cmd="editChart" id="pgChart"><i data-lucide="chart-column"></i><span>Δεδομένα γραφήματος</span></button><button class="btn big" data-cmd="editIcon" id="pgIcon"><i data-lucide="smile"></i><span>Χρώμα εικονιδίου</span></button><button class="btn big" data-cmd="smartArtEdit" id="pgSa"><i data-lucide="network"></i><span>SmartArt</span></button></div><label>Αντικείμενο</label></div>`);
  icons();
}
function syncObjGroup() {
  const s = selImg(); const a = s?.n.attrs || {};
  const show = (id, on) => { const el = $(id); if (el) el.hidden = !on; };
  show('#pgShape', !!a.shape); show('#pgChart', !!a.chart); show('#pgIcon', !!a.icon); show('#pgSa', !!a.smartart);
  if ($('#picObjGroup')) $('#picObjGroup').hidden = !(a.shape || a.chart || a.icon || a.smartart);
  if ($('#pictureTab')) $('#pictureTab').textContent = a.shape ? 'Μορφή σχήματος' : a.chart ? 'Σχεδίαση γραφήματος' : a.smartart ? 'Σχεδίαση SmartArt' : 'Μορφή εικόνας';
}

export function init() {
  pictureRibbon();
  editor.on('selectionUpdate', syncObjGroup); editor.on('update', syncObjGroup);
  // διπλό κλικ σε σχήμα/γράφημα → επεξεργασία
  editor.view.dom.addEventListener('dblclick', (e) => {
    const img = e.target.closest('img'); if (!img) return; const pos = editor.view.posAtDOM(img.closest('[data-resize-container]') || img, 0); const n = editor.state.doc.nodeAt(pos);
    if (n?.attrs.chart) { e.preventDefault(); chartDialog(pos); } else if (n?.attrs.shape) { e.preventDefault(); shapeDialog(pos); } else if (n?.attrs.icon) { e.preventDefault(); iconDialog(pos); }
  });
  document.addEventListener('click', (e) => {
    const f = e.target.closest('[data-pfx]'); if (f) { closeMenus(); applyFx(JSON.parse(f.dataset.pfx)); return; }
    const bc = e.target.closest('[data-pborder-c]'); const bw = e.target.closest('[data-pborder-w]'); const bd = e.target.closest('[data-pborder-d]');
    if (bc || bw || bd) { closeMenus(); const s = selImg(); const cur = s?.n.attrs.fx?.border || { width: 1.5, color: '#000000' }; applyFx({ border: { ...cur, ...(bc ? { color: bc.dataset.pborderC } : {}), ...(bw ? { width: +bw.dataset.pborderW * 1.33 } : {}), ...(bd ? { dash: bd.dataset.pborderD } : {}) } }); return; }
    const ar = e.target.closest('[data-crop-ar]'); if (ar) {
      closeMenus(); const s = need(); if (!s) return; const v = ar.dataset.cropAr;
      if (v === 'fit') return applyFx({ crop: null });
      load(s.n.attrs.origSrc || s.n.attrs.src).then((im) => { const target = v === 'fill' ? (+s.n.attrs.width || im.naturalWidth) / (+s.n.attrs.height || im.naturalHeight) : +v; const cur = im.naturalWidth / im.naturalHeight; const crop = cur > target ? { l: ((1 - (im.naturalHeight * target) / im.naturalWidth) / 2) * 100, r: ((1 - (im.naturalHeight * target) / im.naturalWidth) / 2) * 100, t: 0, b: 0 } : { t: ((1 - (im.naturalWidth / target) / im.naturalHeight) / 2) * 100, b: ((1 - (im.naturalWidth / target) / im.naturalHeight) / 2) * 100, l: 0, r: 0 }; applyFx({ crop }); });
    }
  });
  // εισαγωγή σχημάτων/γραφημάτων/εικονιδίων με επεξεργάσιμα δεδομένα
  const insertIconOrig = commands.iconsMenu; void insertIconOrig;
  editor.on('editEquation', () => {}); // ο νέος διάλογος αντικαθιστά τον παλιό παρακάτω
  editor.off('editEquation'); editor.on('editEquation', ({ pos, attrs, latex }) => editEquation2(pos, attrs || { latex }));
  Object.assign(commands, {
    corrMenu: () => toggleMenu('#corrMenu'), colorPicMenu: () => toggleMenu('#colorPicMenu'), artMenu: () => toggleMenu('#artMenu'), transpMenu: () => toggleMenu('#transpMenu'), resetPicMenu: () => toggleMenu('#resetPicMenu'), picBorderMenu: () => toggleMenu('#picBorderMenu'), picFxMenu: () => toggleMenu('#picFxMenu'), cropMenu: () => toggleMenu('#cropMenu'),
    removeBg: async () => { const s = need(); if (!s) return; const r = await dialog('Κατάργηση φόντου', '<p class="muted small">Το φόντο εντοπίζεται από το χρώμα στις άκρες της εικόνας (λειτουργεί καλύτερα με ομοιόμορφο φόντο).</p><label>Ανοχή <output>42</output></label><input type="range" id="rbT" min="10" max="120" value="42" oninput="this.previousElementSibling.querySelector(\'output\').textContent=this.value">', [{ label: 'Κατάργηση εφέ', value: 'off', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'Διατήρηση αλλαγών', value: 'ok', primary: true }]); if (r === 'off') applyFx({ removeBg: null }, s.pos); if (r === 'ok') applyFx({ removeBg: { tol: +$('#rbT').value } }, s.pos); },
    setTransparentColor: async () => { closeMenus(); const s = need(); if (!s) return; const r = await dialog('Ορισμός διαφανούς χρώματος', '<p class="muted small">Κάνε κλικ στην εικόνα για να επιλέξεις το χρώμα που θα γίνει διαφανές.</p><canvas id="tcCanvas" style="max-width:100%;cursor:crosshair;border:1px solid var(--border)"></canvas><input type="color" id="tcPick" value="#ffffff">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], async (d) => { const im = await load(s.n.attrs.origSrc || s.n.attrs.src); const cv = d.querySelector('#tcCanvas'); const k = Math.min(1, 520 / im.naturalWidth); cv.width = im.naturalWidth * k; cv.height = im.naturalHeight * k; const x = cv.getContext('2d'); x.drawImage(im, 0, 0, cv.width, cv.height); cv.onclick = (e) => { const r2 = cv.getBoundingClientRect(); const p = x.getImageData((e.clientX - r2.left) * (cv.width / r2.width), (e.clientY - r2.top) * (cv.height / r2.height), 1, 1).data; d.querySelector('#tcPick').value = '#' + [p[0], p[1], p[2]].map((v) => v.toString(16).padStart(2, '0')).join(''); }; }); if (r === 'ok') applyFx({ transparentColor: $('#tcPick').value }, s.pos); },
    compressPics: compressDialog, resetPicture: () => { closeMenus(); const s = need(); if (s) setAttrs(s.pos, resetAttrs(s.n)); },
    resetPictureSize: () => { closeMenus(); const s = need(); if (s) setAttrs(s.pos, { src: s.n.attrs.origSrc || s.n.attrs.src, origSrc: null, fx: null, width: null, height: null, rotate: 0, flipH: false, flipV: false }); },
    linkPicture: linkToFile, updatePicLinks: updateLinks, savePicture: saveAsPicture, cropPicture: cropDialog, picFormatPane: () => { closeMenus(); formatPane(); },
    editShape: () => shapeDialog(), insertShapeDialog: () => shapeDialog(null), editChart: () => chartDialog(), chart: () => chartDialog(null, true), editIcon: () => iconDialog(),
    smartArtEdit: () => { const s = selImg(); if (s?.n.attrs.smartart) commands.smartArt(s.n.attrs.smartart); },
    equation: () => editEquation2(null),
  });
  // τα σχήματα της Εισαγωγής ανοίγουν με επεξεργάσιμη μορφή
  document.addEventListener('click', (e) => {
    const b = e.target.closest('[data-shape]'); if (!b || b.closest('.ProseMirror')) return;
    e.stopImmediatePropagation(); e.preventDefault(); closeMenus();
    const spec = { kind: b.dataset.shape, fill: $('#shapeColor')?.value || '#c7d2fe', stroke: '#1f2937', strokeW: 2, text: '', fontSize: 16, textFill: '#111111', align: 'center', valign: 'middle', pad: 12 };
    ch().insertContent({ type: 'image', attrs: { src: svgToDataUrl(shapeSvg2(spec)), width: 200, shape: spec, alt: SHAPE_KINDS[spec.kind] } }).run();
  }, true);
  $('#shapesMenu')?.insertAdjacentHTML('beforeend', Object.keys(EXTRA).map((k) => `<button data-shape="${k}" title="${SHAPE_KINDS[k]}">${shapeSvg2({ kind: k, fill: '#c7d2fe' })}</button>`).join('') + '<button class="sm-wide" data-cmd="insertShapeDialog" style="grid-column:1/-1">Σχήμα με κείμενο / WordArt…</button>');
  void state;
}
