// Γραφήματα, σχήματα και SmartArt ως εικόνες SVG.
const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/* ---------- Γραφήματα & σχήματα ως εικόνες SVG ---------- */
export function chartSvg(type, labels, values, title) {
  const W = 560; const H = 340; const pad = 46;
  const colors = ['#1f6feb', '#f59e0b', '#10b981', '#ef4444', '#3b82f6', '#ec4899', '#14b8a6', '#8b5cf6'];
  const max = Math.max(1, ...values);
  let body = '';
  if (type === 'pie') {
    const total = values.reduce((a, b) => a + b, 0) || 1; let ang = -Math.PI / 2; const cx = 190; const cy = 185; const r = 120;
    values.forEach((v, i) => {
      const a2 = ang + (v / total) * Math.PI * 2;
      const large = a2 - ang > Math.PI ? 1 : 0;
      body += `<path d="M${cx},${cy} L${cx + r * Math.cos(ang)},${cy + r * Math.sin(ang)} A${r},${r} 0 ${large} 1 ${cx + r * Math.cos(a2)},${cy + r * Math.sin(a2)} Z" fill="${colors[i % 8]}" stroke="#fff" stroke-width="2"/>`;
      body += `<rect x="350" y="${80 + i * 24}" width="14" height="14" rx="3" fill="${colors[i % 8]}"/><text x="372" y="${92 + i * 24}" font-size="13">${esc(labels[i])} (${Math.round((v / total) * 100)}%)</text>`;
      ang = a2;
    });
  } else {
    const bw = (W - pad * 2) / values.length;
    for (let k = 0; k <= 4; k++) { const y = H - pad - ((H - pad * 2) * k) / 4; body += `<line x1="${pad}" x2="${W - 10}" y1="${y}" y2="${y}" stroke="#e5e7eb"/><text x="${pad - 6}" y="${y + 4}" font-size="11" text-anchor="end" fill="#6b7280">${Math.round((max * k) / 4)}</text>`; }
    if (type === 'line') {
      const pts = values.map((v, i) => `${pad + bw * i + bw / 2},${H - pad - ((H - pad * 2) * v) / max}`);
      body += `<polyline points="${pts.join(' ')}" fill="none" stroke="${colors[0]}" stroke-width="3" stroke-linejoin="round"/>` + pts.map((p) => `<circle cx="${p.split(',')[0]}" cy="${p.split(',')[1]}" r="4.5" fill="${colors[0]}"/>`).join('');
    } else {
      values.forEach((v, i) => { const h = ((H - pad * 2) * v) / max; body += `<rect x="${pad + bw * i + bw * 0.18}" y="${H - pad - h}" width="${bw * 0.64}" height="${h}" rx="4" fill="${colors[i % 8]}"/>`; });
    }
    labels.forEach((l, i) => { body += `<text x="${pad + bw * i + bw / 2}" y="${H - pad + 18}" font-size="12" text-anchor="middle" fill="#374151">${esc(l)}</text>`; });
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Segoe UI, Arial, sans-serif"><rect width="100%" height="100%" fill="#fff"/><text x="${W / 2}" y="26" font-size="16" font-weight="600" text-anchor="middle" fill="#111827">${esc(title || '')}</text>${body}</svg>`;
}
export const SHAPES = {
  rect: (c) => `<rect x="6" y="6" width="188" height="108" rx="4" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  rounded: (c) => `<rect x="6" y="6" width="188" height="108" rx="22" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  ellipse: (c) => `<ellipse cx="100" cy="60" rx="94" ry="54" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  triangle: (c) => `<polygon points="100,6 194,114 6,114" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  arrow: (c) => `<polygon points="6,40 130,40 130,10 194,60 130,110 130,80 6,80" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  star: (c) => `<polygon points="100,6 124,44 168,48 134,76 146,114 100,94 54,114 66,76 32,48 76,44" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  callout: (c) => `<path d="M10 8 H190 V86 H70 L40 114 L46 86 H10 Z" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  line: () => '<line x1="6" y1="60" x2="194" y2="60" stroke="#1f2937" stroke-width="3"/>',
};
export const shapeSvg = (kind, color) => `<svg xmlns="http://www.w3.org/2000/svg" width="200" height="120" viewBox="0 0 200 120">${SHAPES[kind](color)}</svg>`;
export const svgToDataUrl = (svg) => 'data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(svg)));


/* ---------- SmartArt (διαγράμματα από λίστα) ---------- */
export const SMARTART = { process: 'Διαδικασία', cycle: 'Κύκλος', hierarchy: 'Ιεραρχία', list: 'Λίστα', pyramid: 'Πυραμίδα', venn: 'Σχέση (Venn)', timeline: 'Χρονολόγιο', matrix: 'Πίνακας 2×2' };
function wrapText(t, max) { const w = String(t).split(/\s+/); const lines = []; let cur = ''; for (const x of w) { if ((cur + ' ' + x).trim().length > max && cur) { lines.push(cur); cur = x; } else cur = (cur + ' ' + x).trim(); } if (cur) lines.push(cur); return lines.slice(0, 3); }
function txt(x, y, t, max, size = 14, color = '#fff') { const L = wrapText(t, max); return `<text x="${x}" y="${y - ((L.length - 1) * size * 0.6)}" text-anchor="middle" dominant-baseline="middle" font-size="${size}" font-weight="600" fill="${color}">${L.map((l, i) => `<tspan x="${x}" dy="${i ? size * 1.2 : 0}">${esc(l)}</tspan>`).join('')}</text>`; }
export function smartArtSvg(kind, items, color = '#1f6feb') {
  items = items.filter((x) => x.trim()).slice(0, 10);
  if (!items.length) items = ['Στοιχείο'];
  const n = items.length; let W = 640; let H = 260; let body = '';
  const fill = (i) => hsl(color, i, n);
  if (kind === 'process') {
    const bw = Math.min(150, (W - 30 * (n - 1) - 20) / n); W = Math.max(W, n * bw + (n - 1) * 30 + 20);
    items.forEach((t, i) => { const x = 10 + i * (bw + 30); body += `<rect x="${x}" y="80" width="${bw}" height="100" rx="12" fill="${fill(i)}"/>` + txt(x + bw / 2, 130, t, 14, 13); if (i < n - 1) body += `<polygon points="${x + bw + 6},120 ${x + bw + 22},130 ${x + bw + 6},140" fill="#9ca3af"/>`; });
  } else if (kind === 'cycle') {
    H = 380; const cx = W / 2; const cy = 190; const R = 130;
    items.forEach((t, i) => { const a = -Math.PI / 2 + (i * 2 * Math.PI) / n; const x = cx + R * Math.cos(a); const y = cy + R * Math.sin(a); body += `<circle cx="${x}" cy="${y}" r="52" fill="${fill(i)}"/>` + txt(x, y, t, 11, 12); const a2 = a + Math.PI / n; body += `<text x="${cx + (R - 6) * Math.cos(a2)}" y="${cy + (R - 6) * Math.sin(a2)}" font-size="20" fill="#9ca3af" text-anchor="middle" dominant-baseline="middle" transform="rotate(${(a2 * 180) / Math.PI + 90} ${cx + (R - 6) * Math.cos(a2)} ${cy + (R - 6) * Math.sin(a2)})">➜</text>`; });
  } else if (kind === 'hierarchy') {
    H = 280; const top = items[0]; const kids = items.slice(1); const kw = Math.min(140, (W - 20 - 20 * Math.max(kids.length - 1, 0)) / Math.max(kids.length, 1));
    body += `<rect x="${W / 2 - 90}" y="20" width="180" height="70" rx="10" fill="${fill(0)}"/>` + txt(W / 2, 55, top, 18, 14);
    kids.forEach((t, i) => { const x = (W - (kids.length * kw + (kids.length - 1) * 20)) / 2 + i * (kw + 20); body += `<path d="M${W / 2} 90 V130 H${x + kw / 2} V170" fill="none" stroke="#9ca3af" stroke-width="2"/><rect x="${x}" y="170" width="${kw}" height="70" rx="10" fill="${fill(i + 1)}"/>` + txt(x + kw / 2, 205, t, 14, 12); });
  } else if (kind === 'list') {
    H = 20 + n * 56; items.forEach((t, i) => { body += `<rect x="10" y="${10 + i * 56}" width="${W - 20}" height="46" rx="8" fill="${fill(i)}"/><circle cx="38" cy="${33 + i * 56}" r="14" fill="#fff" opacity=".9"/><text x="38" y="${33 + i * 56}" text-anchor="middle" dominant-baseline="middle" font-weight="700" fill="${fill(i)}">${i + 1}</text><text x="66" y="${33 + i * 56}" dominant-baseline="middle" font-size="15" font-weight="600" fill="#fff">${esc(t)}</text>`; });
  } else if (kind === 'pyramid') {
    H = 60 * n + 20; items.forEach((t, i) => { const y = 10 + i * 60; const w1 = ((i) / n) * (W - 120) + 60; const w2 = ((i + 1) / n) * (W - 120) + 60; body += `<polygon points="${W / 2 - w1 / 2},${y} ${W / 2 + w1 / 2},${y} ${W / 2 + w2 / 2},${y + 56} ${W / 2 - w2 / 2},${y + 56}" fill="${fill(i)}"/>` + txt(W / 2, y + 30, t, 24, 13); });
  } else if (kind === 'venn') {
    H = 320; const k = Math.min(n, 4); const pts = [[W / 2 - 70, 140], [W / 2 + 70, 140], [W / 2, 220], [W / 2, 60]];
    items.slice(0, k).forEach((t, i) => { body += `<circle cx="${pts[i][0]}" cy="${pts[i][1]}" r="110" fill="${fill(i)}" opacity=".55"/>`; });
    items.slice(0, k).forEach((t, i) => { const dx = pts[i][0] - W / 2; const dy = pts[i][1] - 150; body += txt(pts[i][0] + dx * 0.6, pts[i][1] + dy * 0.5, t, 12, 13, '#0b1b3a'); });
  } else if (kind === 'timeline') {
    H = 200; body += `<line x1="20" y1="100" x2="${W - 20}" y2="100" stroke="#9ca3af" stroke-width="4" stroke-linecap="round"/>`;
    items.forEach((t, i) => { const x = 40 + (i * (W - 80)) / Math.max(n - 1, 1); const up = i % 2 === 0; body += `<circle cx="${x}" cy="100" r="10" fill="${fill(i)}"/>` + txt(x, up ? 55 : 145, t, 16, 13, '#1f2937'); });
  } else if (kind === 'matrix') {
    H = 360; W = 420; const q = items.concat(['', '', '', '']).slice(0, 4);
    q.forEach((t, i) => { const x = 10 + (i % 2) * 205; const y = 10 + Math.floor(i / 2) * 175; body += `<rect x="${x}" y="${y}" width="195" height="165" rx="10" fill="${fill(i)}"/>` + txt(x + 97, y + 82, t, 16, 14); });
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Segoe UI, Arial, sans-serif">${body}</svg>`;
}
function hsl(hex, i, n) {
  const h = hex.replace('#', ''); let r = parseInt(h.slice(0, 2), 16) / 255; let g = parseInt(h.slice(2, 4), 16) / 255; let b = parseInt(h.slice(4, 6), 16) / 255;
  const mx = Math.max(r, g, b); const mn = Math.min(r, g, b); let hh = 0; let ss = 0; const l = (mx + mn) / 2;
  if (mx !== mn) { const d = mx - mn; ss = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); hh = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; hh /= 6; }
  const L = Math.round((l * 100) + (i / Math.max(n, 1)) * 22);
  return `hsl(${Math.round(hh * 360)}, ${Math.round(ss * 100)}%, ${Math.min(L, 70)}%)`;
}
