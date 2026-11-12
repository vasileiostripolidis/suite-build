// SmartArt: διατάξεις που φτιάχνουν σχήματα από μια λίστα κειμένων με επίπεδα (όπως το «Παράθυρο κειμένου» του Office).
// layout(items, w, h, style) → [{ geom, x, y, w, h, fill, line, text, font, rot, pts, alpha, arrowEnd }]

export const LAYOUTS = [
  ['list', 'Βασική λίστα μπλοκ', 'Λίστα'], ['vlist', 'Κατακόρυφη λίστα', 'Λίστα'],
  ['process', 'Βασική διαδικασία', 'Διαδικασία'], ['chevron', 'Διαδικασία με σιρίτια', 'Διαδικασία'],
  ['cycle', 'Βασικός κύκλος', 'Κύκλος'], ['hierarchy', 'Οργανόγραμμα', 'Ιεραρχία'],
  ['pyramid', 'Βασική πυραμίδα', 'Πυραμίδα'], ['venn', 'Βασικό διάγραμμα Venn', 'Σχέση'], ['radial', 'Ακτινωτό', 'Σχέση'],
];
export const STYLES = {
  green: ['#2e7d4f', '#3b8f5f', '#4ea36f', '#62b07f', '#77bd90'],
  colorful: ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'],
  blue: ['#1f4e79', '#2e75b6', '#5b9bd5', '#7fb2e0', '#9dc3e6'],
  orange: ['#c55a11', '#ed7d31', '#f4b183', '#e8a96c', '#d9894f'],
  gray: ['#3a3a3a', '#595959', '#7f7f7f', '#a5a5a5', '#bfbfbf'],
};
export const STYLE_NAMES = { green: 'Πράσινο', colorful: 'Πολύχρωμο', blue: 'Μπλε', orange: 'Πορτοκαλί', gray: 'Γκρι' };

/** «Παράθυρο κειμένου» → στοιχεία: κάθε γραμμή, οι αρχικές εσοχές (Tab ή 2 κενά) ορίζουν το επίπεδο. */
export function parseItems(text) {
  return String(text || '').split('\n').filter((l) => l.trim()).map((l) => { const m = /^([\t ]*)/.exec(l)[1]; const lvl = (m.match(/\t/g) || []).length + Math.floor((m.replace(/\t/g, '').length) / 2); return { text: l.trim().replace(/^[-•*]\s*/, ''), level: Math.min(4, lvl) }; });
}
export const itemsToText = (items) => (items || []).map((it) => '\t'.repeat(it.level || 0) + it.text).join('\n');

export function layout(lay, items, W, H, style = 'green') {
  const pal = STYLES[style] || STYLES.green; const col = (i) => (style === 'colorful' ? pal[i % pal.length] : pal[Math.min(i, pal.length - 1) % pal.length]);
  const top = (items || []).filter((x) => !x.level); const out = [];
  const box = (geom, x, y, w, h, text, fill, extra = {}) => out.push({ geom, x, y, w, h, text, fill, line: '#ffffff', lineW: 1, font: { size: fs(w, h, text), color: '#ffffff' }, align: 'ctr', valign: 'ctr', ...extra });
  const childrenOf = (i) => { const all = items || []; const start = all.indexOf(top[i]); const res = []; for (let k = start + 1; k < all.length && all[k].level > 0; k++) res.push(all[k]); return res; };
  const withKids = (i) => [top[i].text, ...childrenOf(i).map((c) => '• ' + c.text)].join('\n');
  const n = Math.max(1, top.length);
  switch (lay) {
    case 'vlist': { const g = 6; const h = (H - g * (n - 1)) / n; top.forEach((t, i) => box('roundRect', 0, i * (h + g), W, h, withKids(i), col(style === 'colorful' ? i : 0), { align: 'l' })); break; }
    case 'process': {
      const a = Math.min(36, W / (n * 4)); const g = a * 1.4; const w = (W - g * (n - 1)) / n; const h = Math.min(H, w * 0.75); const y = (H - h) / 2;
      top.forEach((t, i) => { box('roundRect', i * (w + g), y, w, h, withKids(i), col(style === 'colorful' ? i : 0)); if (i < n - 1) out.push({ geom: 'rightArrow', x: i * (w + g) + w + g * 0.2, y: H / 2 - a * 0.5, w: g * 0.6, h: a, fill: '#a9cdb6', line: null, text: '' }); });
      break;
    }
    case 'chevron': { const w = W / (n * 0.85 + 0.15); const h = Math.min(H, w * 0.45); const y = (H - h) / 2; top.forEach((t, i) => box(i ? 'chevron' : 'homePlate', i * w * 0.85, y, w, h, top[i].text, col(i))); break; }
    case 'cycle': case 'radial': {
      const radial = lay === 'radial'; const cx = W / 2; const cy = H / 2; const R = Math.min(W, H) / 2;
      const k = radial ? Math.max(1, n - 1) : n; const d = Math.min(R * 0.62, (2 * Math.PI * R * 0.7) / k * 0.62); const ring = R - d / 2;
      if (radial && top.length) { const c = Math.min(R * 0.7, d * 1.35); box('ellipse', cx - c / 2, cy - c / 2, c, c, top[0].text, col(0)); }
      const list = radial ? top.slice(1) : top;
      list.forEach((t, i) => {
        const a = -Math.PI / 2 + (i * 2 * Math.PI) / Math.max(1, list.length); const x = cx + ring * Math.cos(a); const y = cy + ring * Math.sin(a);
        box('ellipse', x - d / 2, y - d / 2, d, d, t.text, col(radial ? i + 1 : i));
        if (radial) { out.unshift({ geom: 'line', x: Math.min(cx, x), y: Math.min(cy, y), w: Math.abs(x - cx) || 1, h: Math.abs(y - cy) || 1, flipH: (x < cx) !== (y < cy), line: '#9fbfaa', lineW: 1.5, fill: null, text: '' }); }
        else if (list.length > 1) { const b = a + Math.PI / list.length; const ax = cx + ring * Math.cos(b); const ay = cy + ring * Math.sin(b); const s = Math.max(10, d * 0.28); out.push({ geom: 'rightArrow', x: ax - s / 2, y: ay - s * 0.35, w: s, h: s * 0.7, rot: ((b * 180) / Math.PI + 90 + 360) % 360, fill: '#a9cdb6', line: null, text: '' }); }
      });
      break;
    }
    case 'hierarchy': {
      // επίπεδα: 0 → κορυφή, 1 → δεύτερη σειρά, 2+ → κάτω από τον γονέα (κατακόρυφα)
      const all = items || []; const roots = all.filter((x) => !x.level); const mids = []; let cur = null;
      for (const it of all) { if (it.level === 1) { cur = { it, kids: [] }; mids.push(cur); } else if (it.level >= 2 && cur) cur.kids.push(it); }
      const rows = 2 + (mids.some((m) => m.kids.length) ? Math.max(...mids.map((m) => m.kids.length)) : 0);
      const gy = 16; const bh = Math.min(70, (H - gy * (rows - 1)) / rows); const nm = Math.max(1, mids.length); const gx = 12; const bw = Math.min(160, (W - gx * (nm - 1)) / nm);
      const rw = Math.min(180, W * 0.4); const rootX = (W - rw) / 2; if (roots[0]) box('roundRect', rootX, 0, rw, bh, roots[0].text, col(0));
      const totalW = nm * bw + gx * (nm - 1); const x0 = (W - totalW) / 2; const yMid = bh + gy;
      if (mids.length) { const busY = bh + gy / 2; out.unshift({ geom: 'line', x: W / 2, y: bh, w: 0.01, h: gy / 2, line: '#7aa58a', lineW: 1.5, fill: null, text: '' }); if (mids.length > 1) out.unshift({ geom: 'line', x: x0 + bw / 2, y: busY, w: totalW - bw, h: 0.01, line: '#7aa58a', lineW: 1.5, fill: null, text: '' }); }
      mids.forEach((m, i) => {
        const x = x0 + i * (bw + gx); out.unshift({ geom: 'line', x: x + bw / 2, y: bh + gy / 2, w: 0.01, h: gy / 2, line: '#7aa58a', lineW: 1.5, fill: null, text: '' });
        box('roundRect', x, yMid, bw, bh, m.it.text, col(style === 'colorful' ? i + 1 : 1));
        m.kids.forEach((k, j) => { const y = yMid + (j + 1) * (bh + gy); out.unshift({ geom: 'line', x: x + bw * 0.06, y: y + bh / 2, w: bw * 0.06, h: 0.01, line: '#7aa58a', lineW: 1.5, fill: null, text: '' }); box('roundRect', x + bw * 0.12, y, bw * 0.88, bh, k.text, col(style === 'colorful' ? i + 1 : 2), { fill: '#eaf4ee', font: { size: fs(bw, bh, k.text), color: '#1f3d2b' }, line: '#7aa58a' }); });
        if (m.kids.length) out.unshift({ geom: 'line', x: x + bw * 0.06, y: yMid + bh, w: 0.01, h: m.kids.length * (bh + gy) - bh / 2, line: '#7aa58a', lineW: 1.5, fill: null, text: '' });
      });
      break;
    }
    case 'pyramid': {
      const h = H / n; top.forEach((t, i) => { const y0 = i * h; const y1 = y0 + h; const xl0 = (W / 2) * (1 - y0 / H); const xl1 = (W / 2) * (1 - y1 / H); out.push({ geom: 'custom', pts: [[(xl0) / W, 0], [(W - xl0) / W, 0], [(W - xl1) / W, 1], [xl1 / W, 1]], x: 0, y: y0, w: W, h, fill: col(style === 'colorful' ? i : Math.min(i, 4)), line: '#ffffff', lineW: 1, text: t.text, font: { size: fs(W * 0.5, h, t.text), color: '#ffffff' }, align: 'ctr', valign: 'ctr' }); });
      break;
    }
    case 'venn': {
      const d = Math.min(H, (W / (n * 0.7 + 0.3))) * 0.95; const step = d * 0.7; const total = d + step * (n - 1); const x0 = (W - total) / 2;
      top.forEach((t, i) => box('ellipse', x0 + i * step, (H - d) / 2 + (n > 2 && i % 2 ? d * 0.18 : 0), d, d, t.text, style === 'green' ? ['#2e7d4f', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000'][i % 5] : col(i), { alpha: 0.55, line: null, font: { size: fs(d * 0.6, d, t.text), color: '#ffffff', b: true } }));
      break;
    }
    default: { // list
      const cols = Math.ceil(Math.sqrt(n * (W / Math.max(1, H)) / 1.5)) || 1; const rows = Math.ceil(n / cols); const g = 8; const w = (W - g * (cols - 1)) / cols; const h = Math.min((H - g * (rows - 1)) / rows, w * 0.65);
      const y0 = (H - (rows * h + (rows - 1) * g)) / 2;
      top.forEach((t, i) => { const r = Math.floor(i / cols); const c = i % cols; const inRow = Math.min(cols, n - r * cols); const xo = (W - (inRow * w + (inRow - 1) * g)) / 2; box('rect', xo + c * (w + g), y0 + r * (h + g), w, h, withKids(i), col(style === 'colorful' ? i : 0)); });
    }
  }
  return out;
}
function fs(w, h, text) {
  const t = String(text || ''); const lines = Math.max(1, t.split('\n').length); const longest = Math.max(1, ...t.split('\n').map((l) => l.length));
  const byW = (w * 0.85) / (longest * 0.55) * 0.75; const byH = (h * 0.8) / (lines * 1.25) * 0.75;
  return Math.max(7, Math.min(20, Math.round(Math.min(byW, byH))));
}
