import { EXTRA_TYPES, extraChart } from './chart2.js';
// Γραφήματα σε SVG με πολλές σειρές και στοιχεία: τύποι στήλες/ράβδοι/γραμμή/περιοχή/πίτα/δακτύλιος/διασπορά,
// στυλ και χρωματικές παλέτες, τίτλοι αξόνων, ετικέτες δεδομένων, υπόμνημα, γραμμές πλέγματος, γραμμή τάσης, πίνακας δεδομένων.
const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
export const PALETTES = {
  office: ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#264478', '#9e480e'],
  doc: ['#1f6feb', '#f59e0b', '#10b981', '#ef4444', '#3b82f6', '#ec4899', '#14b8a6', '#8b5cf6'],
  colorful: ['#e6194b', '#3cb44b', '#ffe119', '#4363d8', '#f58231', '#911eb4', '#46f0f0', '#f032e6'],
  blue: ['#08306b', '#08519c', '#2171b5', '#4292c6', '#6baed6', '#9ecae1', '#c6dbef', '#deebf7'],
  green: ['#00441b', '#006d2c', '#238b45', '#41ab5d', '#74c476', '#a1d99b', '#c7e9c0', '#e5f5e0'],
  orange: ['#7f2704', '#a63603', '#d94801', '#f16913', '#fd8d3c', '#fdae6b', '#fdd0a2', '#fee6ce'],
  gray: ['#252525', '#525252', '#737373', '#969696', '#bdbdbd', '#d9d9d9', '#f0f0f0', '#ffffff'],
};
export const CHART_TYPES = { column: 'Στήλες', stacked: 'Στοιβαγμένες στήλες', bar: 'Ράβδοι', line: 'Γραμμή', area: 'Περιοχή', pie: 'Πίτα', doughnut: 'Δακτύλιος', scatter: 'Διασπορά (XY)', ...EXTRA_TYPES };
export function defaultChart() {
  return { type: 'column', title: 'Τίτλος γραφήματος', labels: ['Κατηγορία 1', 'Κατηγορία 2', 'Κατηγορία 3', 'Κατηγορία 4'], series: [{ name: 'Σειρά 1', values: [4.3, 2.5, 3.5, 4.5] }, { name: 'Σειρά 2', values: [2.4, 4.4, 1.8, 2.8] }, { name: 'Σειρά 3', values: [2, 2, 3, 5] }], palette: 'office', style: 'flat', legend: 'bottom', dataLabels: false, gridlines: true, xTitle: '', yTitle: '', trendline: false, dataTable: false, w: 560, h: 340 };
}
const fmt = (v) => (Math.round(v * 100) / 100).toLocaleString('el-GR');
function niceMax(m) { if (m <= 0) return 1; const p = 10 ** Math.floor(Math.log10(m)); const n = m / p; return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p; }
export function chartSvg2(spec) {
  const c = { ...defaultChart(), ...spec };
  if (EXTRA_TYPES[c.type]) { const out = extraChart(c, PALETTES[c.palette] || PALETTES.office); if (out) return out; } const W = c.w || 560; const H0 = c.h || 340;
  const pal = PALETTES[c.palette] || PALETTES.office; const col = (i) => pal[i % pal.length];
  const series = (c.series || []).filter((s) => s && s.values); const labels = c.labels || [];
  const legendItems = c.type === 'pie' || c.type === 'doughnut' ? labels.map((l, i) => [l, col(i)]) : series.map((s, i) => [s.name, col(i)]);
  const tableH = c.dataTable && !['pie', 'doughnut'].includes(c.type) ? 18 * (series.length + 1) + 6 : 0;
  const H = H0 + tableH;
  const top = c.title ? 44 : 18; const legR = c.legend === 'right' ? 130 : 0; const legB = c.legend === 'bottom' ? 26 : 0; const legT = c.legend === 'top' ? 24 : 0;
  const left = 50 + (c.yTitle ? 18 : 0); const right = 16 + legR; const bottom = 34 + legB + (c.xTitle ? 18 : 0) + tableH;
  const pw = W - left - right; const ph = H - top - legT - bottom; const y0 = top + legT;
  const shade = c.style === 'gradient' ? (i) => `url(#g${i})` : col;
  let defs = c.style === 'gradient' ? `<defs>${pal.map((p, i) => `<linearGradient id="g${i}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="${p}"/><stop offset="1" stop-color="${p}" stop-opacity=".55"/></linearGradient>`).join('')}</defs>` : '';
  if (c.style === 'shadow') defs += '<defs><filter id="sh" x="-10%" y="-10%" width="130%" height="130%"><feDropShadow dx="2" dy="2" stdDeviation="2" flood-opacity=".3"/></filter></defs>';
  const filt = c.style === 'shadow' ? ' filter="url(#sh)"' : '';
  const stroke = c.style === 'outline' ? (i) => ` fill-opacity=".25" stroke="${col(i)}" stroke-width="2"` : () => '';
  let body = '';
  if (c.type === 'pie' || c.type === 'doughnut') {
    const vals = series[0]?.values || []; const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    const cx = left + (pw - 0) / 2 - (c.legend === 'right' ? 0 : 0); const cy = y0 + ph / 2; const r = Math.min(pw, ph) / 2 - 6; const ir = c.type === 'doughnut' ? r * 0.55 : 0; let ang = -Math.PI / 2;
    vals.forEach((v, i) => {
      const a2 = ang + (Math.max(0, v) / total) * Math.PI * 2; const large = a2 - ang > Math.PI ? 1 : 0;
      const p = (rr, a) => `${cx + rr * Math.cos(a)},${cy + rr * Math.sin(a)}`;
      body += ir ? `<path d="M${p(r, ang)} A${r},${r} 0 ${large} 1 ${p(r, a2)} L${p(ir, a2)} A${ir},${ir} 0 ${large} 0 ${p(ir, ang)} Z" fill="${shade(i)}" stroke="#fff" stroke-width="2"${stroke(i)}${filt}/>` : `<path d="M${cx},${cy} L${p(r, ang)} A${r},${r} 0 ${large} 1 ${p(r, a2)} Z" fill="${shade(i)}" stroke="#fff" stroke-width="2"${stroke(i)}${filt}/>`;
      if (c.dataLabels) { const m = (ang + a2) / 2; const rr = ir ? (r + ir) / 2 : r * 0.62; body += `<text x="${cx + rr * Math.cos(m)}" y="${cy + rr * Math.sin(m)}" font-size="12" text-anchor="middle" dominant-baseline="middle" fill="#fff" font-weight="600">${Math.round((v / total) * 100)}%</text>`; }
      ang = a2;
    });
  } else if (c.type === 'scatter') {
    // σειρά 1 = Χ, οι υπόλοιπες = Υ
    const xs = series[0]?.values || []; const ys = series.slice(1); const xmax = niceMax(Math.max(...xs, 1)); const ymax = niceMax(Math.max(1, ...ys.flatMap((s) => s.values)));
    body += axes(left, y0, pw, ph, ymax, c.gridlines, null, xmax);
    ys.forEach((s, si) => { s.values.forEach((v, i) => { const x = left + (xs[i] / xmax) * pw; const y = y0 + ph - (v / ymax) * ph; body += `<circle cx="${x}" cy="${y}" r="5" fill="${col(si)}"${filt}/>`; if (c.dataLabels) body += `<text x="${x + 6}" y="${y - 6}" font-size="11">${fmt(v)}</text>`; }); if (c.trendline) body += trend(xs.map((x) => left + (x / xmax) * pw), s.values.map((v) => y0 + ph - (v / ymax) * ph), col(si)); });
  } else {
    const horiz = c.type === 'bar'; const stacked = c.type === 'stacked';
    const max = niceMax(stacked ? Math.max(1, ...labels.map((_, i) => series.reduce((a, s) => a + Math.max(0, s.values[i] || 0), 0))) : Math.max(1, ...series.flatMap((s) => s.values)));
    body += axes(left, y0, pw, ph, max, c.gridlines, horiz ? labels : null);
    const n = Math.max(labels.length, 1); const band = (horiz ? ph : pw) / n;
    if (c.type === 'line' || c.type === 'area') {
      series.forEach((s, si) => {
        const pts = s.values.map((v, i) => [left + band * i + band / 2, y0 + ph - (v / max) * ph]);
        if (c.type === 'area') body += `<path d="M${pts[0][0]},${y0 + ph} ${pts.map((p) => `L${p[0]},${p[1]}`).join(' ')} L${pts[pts.length - 1][0]},${y0 + ph} Z" fill="${col(si)}" fill-opacity=".35"/>`;
        body += `<polyline points="${pts.map((p) => p.join(',')).join(' ')}" fill="none" stroke="${col(si)}" stroke-width="3" stroke-linejoin="round"${filt}/>` + pts.map((p) => `<circle cx="${p[0]}" cy="${p[1]}" r="4" fill="${col(si)}"/>`).join('');
        if (c.dataLabels) body += pts.map((p, i) => `<text x="${p[0]}" y="${p[1] - 8}" font-size="11" text-anchor="middle">${fmt(s.values[i])}</text>`).join('');
        if (c.trendline) body += trend(pts.map((p) => p[0]), pts.map((p) => p[1]), col(si));
      });
    } else {
      const k = stacked ? 1 : series.length; const bw = (band * 0.72) / k;
      labels.forEach((_, i) => {
        let acc = 0;
        series.forEach((s, si) => {
          const v = Math.max(0, s.values[i] || 0); const len = (v / max) * (horiz ? pw : ph);
          if (horiz) { const y = y0 + band * i + band * 0.14 + (stacked ? 0 : bw * si); const x = left + (stacked ? (acc / max) * pw : 0); body += `<rect x="${x}" y="${y}" width="${len}" height="${stacked ? band * 0.72 : bw}" fill="${shade(si)}"${stroke(si)}${filt}/>`; if (c.dataLabels) body += `<text x="${x + len + 3}" y="${y + bw / 2 + 4}" font-size="11">${fmt(v)}</text>`; }
          else { const x = left + band * i + band * 0.14 + (stacked ? 0 : bw * si); const y = y0 + ph - len - (stacked ? (acc / max) * ph : 0); body += `<rect x="${x}" y="${y}" width="${stacked ? band * 0.72 : bw}" height="${len}" fill="${shade(si)}"${stroke(si)}${filt}/>`; if (c.dataLabels) body += `<text x="${x + (stacked ? band * 0.36 : bw / 2)}" y="${stacked ? y + len / 2 + 4 : y - 4}" font-size="11" text-anchor="middle"${stacked ? ' fill="#fff"' : ''}>${fmt(v)}</text>`; }
          acc += v;
        });
      });
      if (c.trendline && series[0]) { const pts = series[0].values.map((v, i) => [left + band * i + band / 2, y0 + ph - (v / max) * ph]); if (!horiz) body += trend(pts.map((p) => p[0]), pts.map((p) => p[1]), '#333'); }
    }
    if (!horiz) labels.forEach((l, i) => { body += `<text x="${left + band * i + band / 2}" y="${y0 + ph + 16}" font-size="11.5" text-anchor="middle" fill="#374151">${esc(l)}</text>`; });
  }
  // τίτλοι αξόνων
  if (c.xTitle) body += `<text x="${left + pw / 2}" y="${y0 + ph + 34}" font-size="12" text-anchor="middle" fill="#374151" font-weight="600">${esc(c.xTitle)}</text>`;
  if (c.yTitle) body += `<text x="14" y="${y0 + ph / 2}" font-size="12" text-anchor="middle" fill="#374151" font-weight="600" transform="rotate(-90 14 ${y0 + ph / 2})">${esc(c.yTitle)}</text>`;
  // υπόμνημα
  if (c.legend && c.legend !== 'none') {
    if (c.legend === 'right') legendItems.forEach(([l, cc], i) => { body += `<rect x="${W - right + 14}" y="${y0 + 10 + i * 20}" width="12" height="12" rx="2" fill="${cc}"/><text x="${W - right + 32}" y="${y0 + 20 + i * 20}" font-size="12">${esc(l)}</text>`; });
    else { const yL = c.legend === 'top' ? top + 6 : H - legB - tableH + 4 + (c.xTitle ? 0 : 0); let x = left; const items = legendItems.map(([l, cc]) => { const s = `<rect x="${x}" y="${yL}" width="12" height="12" rx="2" fill="${cc}"/><text x="${x + 16}" y="${yL + 10}" font-size="12">${esc(l)}</text>`; x += 26 + String(l).length * 6.5; return s; }); body += `<g transform="translate(${Math.max(0, (W - x) / 2 - left / 2)},0)">${items.join('')}</g>`; }
  }
  // πίνακας δεδομένων
  if (tableH) {
    const ty = H - tableH + 2; const cw = pw / Math.max(1, labels.length);
    body += `<g font-size="11" fill="#111">${labels.map((l, i) => `<text x="${left + cw * i + cw / 2}" y="${ty + 12}" text-anchor="middle" font-weight="600">${esc(l)}</text>`).join('')}${series.map((s, si) => `<rect x="4" y="${ty + 18 * (si + 1)}" width="10" height="10" fill="${col(si)}"/><text x="18" y="${ty + 18 * (si + 1) + 9}">${esc(String(s.name).slice(0, 8))}</text>${s.values.map((v, i) => `<text x="${left + cw * i + cw / 2}" y="${ty + 18 * (si + 1) + 9}" text-anchor="middle">${fmt(v)}</text>`).join('')}`).join('')}<rect x="${left}" y="${ty}" width="${pw}" height="${tableH - 4}" fill="none" stroke="#bbb"/></g>`;
  }
  const bg = c.style === 'dark' ? '#1f2937' : '#fff'; const fg = c.style === 'dark' ? '#f9fafb' : '#111827';
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Segoe UI, Arial, sans-serif"${c.style === 'dark' ? ' fill="#e5e7eb"' : ''}>${defs}<rect width="100%" height="100%" fill="${bg}"/>${c.title ? `<text x="${W / 2}" y="28" font-size="16" font-weight="600" text-anchor="middle" fill="${fg}">${esc(c.title)}</text>` : ''}${body}</svg>`;
}
function axes(left, top, pw, ph, max, grid, catLabels, xmax) {
  let s = '';
  for (let k = 0; k <= 4; k++) {
    if (catLabels) { const x = left + (pw * k) / 4; if (grid) s += `<line x1="${x}" x2="${x}" y1="${top}" y2="${top + ph}" stroke="#e5e7eb"/>`; s += `<text x="${x}" y="${top + ph + 14}" font-size="11" text-anchor="middle" fill="#6b7280">${fmt((max * k) / 4)}</text>`; }
    else { const y = top + ph - (ph * k) / 4; if (grid) s += `<line x1="${left}" x2="${left + pw}" y1="${y}" y2="${y}" stroke="#e5e7eb"/>`; s += `<text x="${left - 6}" y="${y + 4}" font-size="11" text-anchor="end" fill="#6b7280">${fmt((max * k) / 4)}</text>`; }
  }
  if (catLabels) { const band = ph / Math.max(1, catLabels.length); catLabels.forEach((l, i) => { s += `<text x="${left - 6}" y="${top + band * i + band / 2 + 4}" font-size="11" text-anchor="end" fill="#374151">${esc(l)}</text>`; }); }
  if (xmax) for (let k = 0; k <= 4; k++) { const x = left + (pw * k) / 4; s += `<text x="${x}" y="${top + ph + 14}" font-size="11" text-anchor="middle" fill="#6b7280">${fmt((xmax * k) / 4)}</text>`; }
  s += `<line x1="${left}" x2="${left + pw}" y1="${top + ph}" y2="${top + ph}" stroke="#9ca3af"/><line x1="${left}" x2="${left}" y1="${top}" y2="${top + ph}" stroke="#9ca3af"/>`;
  return s;
}
function trend(xs, ys, color) {
  const n = xs.length; if (n < 2) return '';
  const mx = xs.reduce((a, b) => a + b, 0) / n; const my = ys.reduce((a, b) => a + b, 0) / n;
  const b = xs.reduce((a, x, i) => a + (x - mx) * (ys[i] - my), 0) / (xs.reduce((a, x) => a + (x - mx) ** 2, 0) || 1); const a = my - b * mx;
  const x1 = Math.min(...xs); const x2 = Math.max(...xs);
  return `<line x1="${x1}" y1="${a + b * x1}" x2="${x2}" y2="${a + b * x2}" stroke="${color}" stroke-width="1.5" stroke-dasharray="6 4"/>`;
}
