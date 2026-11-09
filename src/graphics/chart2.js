// Επιπλέον τύποι γραφημάτων (SVG): στοιβαγμένα 100%, στοιβαγμένες ράβδοι/περιοχές, αράχνη, φυσαλίδες, μετοχών,
// συνδυασμός, καταρράκτης, χωνί, ιστόγραμμα, δενδρικός χάρτης, ηλιακή έκρηξη, θηκόγραμμα.
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const fmt = (v) => (Math.round(v * 100) / 100).toLocaleString('el-GR');
function niceMax(m) { if (m <= 0) return 1; const p = 10 ** Math.floor(Math.log10(m)); const n = m / p; return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p; }
function niceRange(lo, hi) { if (lo >= 0) return [0, niceMax(hi)]; const m = niceMax(Math.max(Math.abs(lo), Math.abs(hi))); return [lo < 0 ? -niceMax(Math.abs(lo)) : 0, hi > 0 ? m : 0]; }

export const EXTRA_TYPES = {
  stacked100: 'Στήλες 100%', stackedBar: 'Στοιβαγμένες ράβδοι', stacked100Bar: 'Ράβδοι 100%', stackedArea: 'Στοιβαγμένη περιοχή',
  radar: 'Αράχνη', radarFilled: 'Αράχνη με γέμισμα', bubble: 'Φυσαλίδες', stock: 'Μετοχών (Υψηλή-Χαμηλή-Κλείσιμο)', combo: 'Συνδυασμός (στήλες + γραμμή)',
  waterfall: 'Καταρράκτης', funnel: 'Χωνί', histogram: 'Ιστόγραμμα', treemap: 'Δενδρικός χάρτης', sunburst: 'Ηλιακή έκρηξη', boxWhisker: 'Θηκόγραμμα',
};

/** Πλαίσιο: τίτλος, υπόμνημα, περιοχή σχεδίασης. */
function frame(c, col, legendItems, draw) {
  const W = c.w || 560; const H = c.h || 340;
  const top = c.title ? 44 : 18; const legR = c.legend === 'right' ? 130 : 0; const legB = c.legend === 'bottom' && legendItems.length ? 26 : 0; const legT = c.legend === 'top' && legendItems.length ? 24 : 0;
  const left = c.noAxes ? 20 : 54 + (c.yTitle ? 18 : 0); const right = 16 + legR; const bottom = (c.noAxes ? 12 : 34) + legB + (c.xTitle ? 18 : 0);
  const P = { x: left, y: top + legT, w: W - left - right, h: H - top - legT - bottom, W, H };
  let body = draw(P);
  if (c.xTitle) body += `<text x="${P.x + P.w / 2}" y="${P.y + P.h + 34}" font-size="12" text-anchor="middle" fill="#374151" font-weight="600">${esc(c.xTitle)}</text>`;
  if (c.yTitle) body += `<text x="14" y="${P.y + P.h / 2}" font-size="12" text-anchor="middle" fill="#374151" font-weight="600" transform="rotate(-90 14 ${P.y + P.h / 2})">${esc(c.yTitle)}</text>`;
  if (c.legend && c.legend !== 'none' && legendItems.length) {
    if (c.legend === 'right') legendItems.forEach(([l, cc], i) => { body += `<rect x="${W - right + 14}" y="${P.y + 10 + i * 20}" width="12" height="12" rx="2" fill="${cc}"/><text x="${W - right + 32}" y="${P.y + 20 + i * 20}" font-size="12">${esc(l)}</text>`; });
    else { const yL = c.legend === 'top' ? top + 6 : H - legB + 4; let x = P.x; for (const [l, cc] of legendItems) { body += `<rect x="${x}" y="${yL}" width="12" height="12" rx="2" fill="${cc}"/><text x="${x + 16}" y="${yL + 11}" font-size="12">${esc(l)}</text>`; x += 30 + String(l).length * 7; } }
  }
  const bg = c.style === 'dark' ? '#1f2937' : '#fff';
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Segoe UI, Arial, sans-serif"${c.style === 'dark' ? ' fill="#e5e7eb"' : ''}><rect width="100%" height="100%" fill="${bg}"/>${c.title ? `<text x="${W / 2}" y="28" font-size="17" font-weight="600" text-anchor="middle">${esc(c.title)}</text>` : ''}${body}</svg>`;
}
function valueAxis(P, lo, hi, horiz, grid, pct) {
  let s = '';
  for (let k = 0; k <= 4; k++) {
    const v = lo + ((hi - lo) * k) / 4; const lab = pct ? Math.round(v * 100) + '%' : fmt(v);
    if (horiz) { const x = P.x + (P.w * k) / 4; if (grid) s += `<line x1="${x}" x2="${x}" y1="${P.y}" y2="${P.y + P.h}" stroke="#e5e7eb"/>`; s += `<text x="${x}" y="${P.y + P.h + 14}" font-size="11" text-anchor="middle" fill="#6b7280">${lab}</text>`; }
    else { const y = P.y + P.h - (P.h * k) / 4; if (grid) s += `<line x1="${P.x}" x2="${P.x + P.w}" y1="${y}" y2="${y}" stroke="#e5e7eb"/>`; s += `<text x="${P.x - 6}" y="${y + 4}" font-size="11" text-anchor="end" fill="#6b7280">${lab}</text>`; }
  }
  return s;
}
const catLabels = (P, labels, horiz) => labels.map((l, i) => { const band = (horiz ? P.h : P.w) / Math.max(1, labels.length); return horiz ? `<text x="${P.x - 6}" y="${P.y + band * i + band / 2 + 4}" font-size="11" text-anchor="end" fill="#374151">${esc(l)}</text>` : `<text x="${P.x + band * i + band / 2}" y="${P.y + P.h + 16}" font-size="11.5" text-anchor="middle" fill="#374151">${esc(l)}</text>`; }).join('');

export function extraChart(c, pal) {
  const col = (i) => pal[i % pal.length]; const series = (c.series || []).filter((s) => s && s.values); const labels = c.labels || [];
  const serLegend = series.map((s, i) => [s.name, col(i)]);
  switch (c.type) {
    case 'stacked100': case 'stackedBar': case 'stacked100Bar': case 'stackedArea': {
      const horiz = c.type !== 'stacked100' && c.type !== 'stackedArea' && c.type.includes('Bar'); const pct = c.type.startsWith('stacked100');
      const totals = labels.map((_, i) => series.reduce((a, s) => a + Math.max(0, s.values[i] || 0), 0) || 1);
      const max = pct ? 1 : niceMax(Math.max(1, ...totals));
      return frame(c, col, serLegend, (P) => {
        let b = valueAxis(P, 0, max, horiz, c.gridlines !== false, pct) + catLabels(P, labels, horiz); const n = Math.max(1, labels.length); const band = (horiz ? P.h : P.w) / n;
        if (c.type === 'stackedArea') {
          const acc = labels.map(() => 0);
          series.forEach((s, si) => {
            const lowPts = labels.map((_, i) => [P.x + band * i + band / 2, P.y + P.h - (acc[i] / max) * P.h]);
            labels.forEach((_, i) => { acc[i] += Math.max(0, s.values[i] || 0); });
            const hiPts = labels.map((_, i) => [P.x + band * i + band / 2, P.y + P.h - (acc[i] / max) * P.h]);
            b += `<path d="M${hiPts.map((p) => p.join(',')).join(' L')} L${lowPts.reverse().map((p) => p.join(',')).join(' L')} Z" fill="${col(si)}" fill-opacity=".8"/>`;
          });
          return b;
        }
        labels.forEach((_, i) => { let acc = 0; series.forEach((s, si) => { let v = Math.max(0, s.values[i] || 0); if (pct) v /= totals[i]; const len = (v / max) * (horiz ? P.w : P.h); const off = (acc / max) * (horiz ? P.w : P.h);
          if (horiz) b += `<rect x="${P.x + off}" y="${P.y + band * i + band * 0.15}" width="${len}" height="${band * 0.7}" fill="${col(si)}"/>`; else b += `<rect x="${P.x + band * i + band * 0.15}" y="${P.y + P.h - off - len}" width="${band * 0.7}" height="${len}" fill="${col(si)}"/>`;
          if (c.dataLabels && len > 14) b += `<text x="${horiz ? P.x + off + len / 2 : P.x + band * i + band / 2}" y="${horiz ? P.y + band * i + band / 2 + 4 : P.y + P.h - off - len / 2 + 4}" font-size="10.5" text-anchor="middle" fill="#fff">${pct ? Math.round(v * 100) + '%' : fmt(v)}</text>`;
          acc += v; }); });
        return b;
      });
    }
    case 'radar': case 'radarFilled': {
      const max = niceMax(Math.max(1, ...series.flatMap((s) => s.values)));
      return frame({ ...c, noAxes: true }, col, serLegend, (P) => {
        const cx = P.x + P.w / 2; const cy = P.y + P.h / 2; const R = Math.min(P.w, P.h) / 2 - 18; const n = Math.max(3, labels.length); const ang = (i) => -Math.PI / 2 + (i * 2 * Math.PI) / n;
        let b = '';
        for (let k = 1; k <= 4; k++) b += `<polygon points="${Array.from({ length: n }, (_, i) => `${cx + (R * k / 4) * Math.cos(ang(i))},${cy + (R * k / 4) * Math.sin(ang(i))}`).join(' ')}" fill="none" stroke="#e5e7eb"/>`;
        for (let i = 0; i < n; i++) b += `<line x1="${cx}" y1="${cy}" x2="${cx + R * Math.cos(ang(i))}" y2="${cy + R * Math.sin(ang(i))}" stroke="#e5e7eb"/><text x="${cx + (R + 12) * Math.cos(ang(i))}" y="${cy + (R + 12) * Math.sin(ang(i)) + 4}" font-size="11" text-anchor="middle" fill="#374151">${esc(labels[i] || '')}</text>`;
        series.forEach((s, si) => { const pts = Array.from({ length: n }, (_, i) => `${cx + (R * Math.max(0, s.values[i] || 0) / max) * Math.cos(ang(i))},${cy + (R * Math.max(0, s.values[i] || 0) / max) * Math.sin(ang(i))}`).join(' '); b += `<polygon points="${pts}" fill="${c.type === 'radarFilled' ? col(si) : 'none'}" fill-opacity=".35" stroke="${col(si)}" stroke-width="2.5"/>`; });
        return b;
      });
    }
    case 'bubble': {
      // σειρά 1 = Χ, σειρά 2 = Υ, σειρά 3 = μέγεθος (ή ζεύγη Υ/μέγεθος για περισσότερες σειρές)
      const xs = series[0]?.values || []; const groups = []; for (let k = 1; k + 1 < series.length + 1; k += 2) if (series[k]) groups.push([series[k], series[k + 1] || { values: series[k].values.map(() => 1) }]);
      const xmax = niceMax(Math.max(1, ...xs)); const ymax = niceMax(Math.max(1, ...groups.flatMap(([y]) => y.values))); const smax = Math.max(1, ...groups.flatMap(([, z]) => z.values));
      return frame(c, col, groups.map(([y], i) => [y.name, col(i)]), (P) => {
        let b = valueAxis(P, 0, ymax, false, c.gridlines !== false); for (let k = 0; k <= 4; k++) b += `<text x="${P.x + (P.w * k) / 4}" y="${P.y + P.h + 14}" font-size="11" text-anchor="middle" fill="#6b7280">${fmt((xmax * k) / 4)}</text>`;
        groups.forEach(([y, z], gi) => y.values.forEach((v, i) => { const r = 4 + 22 * Math.sqrt(Math.max(0, z.values[i] || 0) / smax); b += `<circle cx="${P.x + ((xs[i] || 0) / xmax) * P.w}" cy="${P.y + P.h - (v / ymax) * P.h}" r="${r}" fill="${col(gi)}" fill-opacity=".6" stroke="${col(gi)}"/>`; }));
        return b;
      });
    }
    case 'stock': {
      // σειρές: Υψηλή, Χαμηλή, Κλείσιμο (ή Άνοιγμα, Υψηλή, Χαμηλή, Κλείσιμο)
      const four = series.length >= 4; const [o, h, l, cl] = four ? series : [null, series[0], series[1], series[2]];
      const lo = Math.min(...(l?.values || [0])); const hiV = Math.max(...(h?.values || [1])); const pad = (hiV - lo) * 0.1 || 1; const ymin = Math.max(0, lo - pad); const ymax = hiV + pad;
      return frame(c, col, [], (P) => {
        let b = valueAxis(P, ymin, ymax, false, c.gridlines !== false) + catLabels(P, labels, false); const n = Math.max(1, labels.length); const band = P.w / n; const Y = (v) => P.y + P.h - ((v - ymin) / (ymax - ymin)) * P.h;
        labels.forEach((_, i) => { const x = P.x + band * i + band / 2; if (!h || !l) return; b += `<line x1="${x}" x2="${x}" y1="${Y(h.values[i])}" y2="${Y(l.values[i])}" stroke="#374151" stroke-width="1.5"/>`;
          if (four && o) { const up = cl.values[i] >= o.values[i]; const y1 = Y(Math.max(o.values[i], cl.values[i])); const y2 = Y(Math.min(o.values[i], cl.values[i])); b += `<rect x="${x - band * 0.25}" y="${y1}" width="${band * 0.5}" height="${Math.max(1, y2 - y1)}" fill="${up ? '#fff' : '#374151'}" stroke="#374151"/>`; }
          else if (cl) b += `<line x1="${x}" x2="${x + band * 0.25}" y1="${Y(cl.values[i])}" y2="${Y(cl.values[i])}" stroke="#374151" stroke-width="2"/>`; });
        return b;
      });
    }
    case 'combo': {
      // σειρές με kind:'line' (ή η τελευταία σειρά) ως γραμμή, οι υπόλοιπες ως στήλες· axis:'secondary' → δεξιός άξονας
      const isLine = (s, i) => s.kind === 'line' || (!series.some((x) => x.kind) && i === series.length - 1 && series.length > 1);
      const prim = series.filter((s, i) => !(isLine(s, i) && s.axis === 'secondary')); const sec = series.filter((s, i) => isLine(s, i) && s.axis === 'secondary');
      const max = niceMax(Math.max(1, ...prim.flatMap((s) => s.values))); const max2 = sec.length ? niceMax(Math.max(1, ...sec.flatMap((s) => s.values))) : max;
      return frame(c, col, serLegend, (P) => {
        let b = valueAxis(P, 0, max, false, c.gridlines !== false) + catLabels(P, labels, false); const n = Math.max(1, labels.length); const band = P.w / n;
        if (sec.length) for (let k = 0; k <= 4; k++) b += `<text x="${P.x + P.w + 6}" y="${P.y + P.h - (P.h * k) / 4 + 4}" font-size="11" fill="#6b7280">${fmt((max2 * k) / 4)}</text>`;
        const bars = series.map((s, i) => [s, i]).filter(([s, i]) => !isLine(s, i)); const bw = (band * 0.72) / Math.max(1, bars.length);
        bars.forEach(([s, si], k) => s.values.forEach((v, i) => { const hgt = (Math.max(0, v) / max) * P.h; b += `<rect x="${P.x + band * i + band * 0.14 + bw * k}" y="${P.y + P.h - hgt}" width="${bw}" height="${hgt}" fill="${col(si)}"/>`; }));
        series.forEach((s, si) => { if (!isLine(s, si)) return; const m = s.axis === 'secondary' ? max2 : max; const pts = s.values.map((v, i) => [P.x + band * i + band / 2, P.y + P.h - (v / m) * P.h]); b += `<polyline points="${pts.map((p) => p.join(',')).join(' ')}" fill="none" stroke="${col(si)}" stroke-width="3"/>` + pts.map((p) => `<circle cx="${p[0]}" cy="${p[1]}" r="4" fill="${col(si)}"/>`).join(''); });
        return b;
      });
    }
    case 'waterfall': {
      const vals = series[0]?.values || []; let run = 0; const steps = vals.map((v, i) => { const isTotal = (series[0].totals || []).includes(i); const s0 = isTotal ? 0 : run; run = isTotal ? v : run + v; return { a: s0, b: run, v, isTotal }; });
      const [lo, hi] = niceRange(Math.min(0, ...steps.flatMap((s) => [s.a, s.b])), Math.max(1, ...steps.flatMap((s) => [s.a, s.b])));
      return frame(c, col, [['Αύξηση', '#4472c4'], ['Μείωση', '#ed7d31'], ['Σύνολο', '#a5a5a5']], (P) => {
        let b = valueAxis(P, lo, hi, false, c.gridlines !== false) + catLabels(P, labels, false); const n = Math.max(1, labels.length); const band = P.w / n; const Y = (v) => P.y + P.h - ((v - lo) / (hi - lo)) * P.h;
        steps.forEach((s, i) => { const y1 = Y(Math.max(s.a, s.b)); const y2 = Y(Math.min(s.a, s.b)); b += `<rect x="${P.x + band * i + band * 0.15}" y="${y1}" width="${band * 0.7}" height="${Math.max(1, y2 - y1)}" fill="${s.isTotal ? '#a5a5a5' : s.v >= 0 ? '#4472c4' : '#ed7d31'}"/>`; if (i < steps.length - 1) b += `<line x1="${P.x + band * i + band * 0.85}" x2="${P.x + band * (i + 1) + band * 0.15}" y1="${Y(s.b)}" y2="${Y(s.b)}" stroke="#9ca3af" stroke-dasharray="3 2"/>`; if (c.dataLabels) b += `<text x="${P.x + band * i + band / 2}" y="${y1 - 4}" font-size="10.5" text-anchor="middle">${fmt(s.v)}</text>`; });
        return b;
      });
    }
    case 'funnel': {
      const vals = series[0]?.values || []; const max = Math.max(1, ...vals);
      return frame({ ...c, noAxes: true }, col, [], (P) => { let b = ''; const n = Math.max(1, vals.length); const bh = P.h / n; vals.forEach((v, i) => { const w = (Math.max(0, v) / max) * (P.w - 100); const x = P.x + 90 + (P.w - 90 - w) / 2; b += `<rect x="${x}" y="${P.y + bh * i + 2}" width="${w}" height="${bh - 4}" fill="${col(0)}"/><text x="${x + w / 2}" y="${P.y + bh * i + bh / 2 + 4}" font-size="11.5" text-anchor="middle" fill="#fff">${fmt(v)}</text><text x="${P.x + 84}" y="${P.y + bh * i + bh / 2 + 4}" font-size="11.5" text-anchor="end" fill="#374151">${esc(labels[i] || '')}</text>`; }); return b; });
    }
    case 'histogram': {
      const vals = series.flatMap((s) => s.values).filter((v) => Number.isFinite(v)); const lo = Math.min(...vals); const hi = Math.max(...vals); const bins = c.bins || Math.max(3, Math.min(20, Math.ceil(Math.sqrt(vals.length)))); const wdt = (hi - lo) / bins || 1;
      const counts = Array.from({ length: bins }, () => 0); vals.forEach((v) => { counts[Math.min(bins - 1, Math.floor((v - lo) / wdt))]++; });
      const labs = counts.map((_, i) => `[${fmt(lo + i * wdt)}, ${fmt(lo + (i + 1) * wdt)}${i === bins - 1 ? ']' : ')'}`); const max = niceMax(Math.max(1, ...counts));
      return frame(c, col, [], (P) => { let b = valueAxis(P, 0, max, false, c.gridlines !== false); const band = P.w / bins; counts.forEach((k, i) => { const hgt = (k / max) * P.h; b += `<rect x="${P.x + band * i}" y="${P.y + P.h - hgt}" width="${band - 1}" height="${hgt}" fill="${col(0)}"/><text x="${P.x + band * i + band / 2}" y="${P.y + P.h + 14}" font-size="9.5" text-anchor="middle" fill="#374151">${esc(labs[i])}</text>`; }); return b; });
    }
    case 'treemap': {
      const items = labels.map((l, i) => ({ l, v: Math.max(0, series[0]?.values[i] || 0), i })).filter((x) => x.v > 0).sort((a, b) => b.v - a.v);
      return frame({ ...c, noAxes: true }, col, [], (P) => {
        let b = ''; const rects = []; const lay = (arr, x, y, w, h) => { if (!arr.length) return; if (arr.length === 1) { rects.push({ ...arr[0], x, y, w, h }); return; } const tot = arr.reduce((a, t) => a + t.v, 0); let acc = 0; let k = 0; while (k < arr.length - 1 && acc + arr[k].v < tot / 2) acc += arr[k++].v; if (!k) { acc = arr[0].v; k = 1; } const f = acc / tot; if (w >= h) { lay(arr.slice(0, k), x, y, w * f, h); lay(arr.slice(k), x + w * f, y, w * (1 - f), h); } else { lay(arr.slice(0, k), x, y, w, h * f); lay(arr.slice(k), x, y + h * f, w, h * (1 - f)); } };
        lay(items, P.x, P.y, P.w, P.h);
        for (const r of rects) b += `<rect x="${r.x}" y="${r.y}" width="${r.w}" height="${r.h}" fill="${col(r.i)}" stroke="#fff" stroke-width="2"/>${r.w > 40 && r.h > 18 ? `<text x="${r.x + 6}" y="${r.y + 16}" font-size="12" fill="#fff">${esc(r.l)}</text><text x="${r.x + 6}" y="${r.y + 31}" font-size="11" fill="#fff">${fmt(r.v)}</text>` : ''}`;
        return b;
      });
    }
    case 'sunburst': {
      // ετικέτες «Ομάδα/Υποομάδα»: εσωτερικός δακτύλιος οι ομάδες, εξωτερικός οι υποομάδες
      const items = labels.map((l, i) => { const [g, sub] = String(l).split('/'); return { g: g.trim(), sub: (sub || '').trim(), v: Math.max(0, series[0]?.values[i] || 0) }; });
      const groups = [...new Set(items.map((x) => x.g))]; const tot = items.reduce((a, x) => a + x.v, 0) || 1;
      return frame({ ...c, noAxes: true }, col, groups.map((g, i) => [g, col(i)]), (P) => {
        const cx = P.x + P.w / 2; const cy = P.y + P.h / 2; const R = Math.min(P.w, P.h) / 2 - 4; const r1 = R * 0.3; const r2 = R * 0.65; let b = ''; let a = -Math.PI / 2;
        const arc = (rIn, rOut, a1, a2, fill) => { const L = a2 - a1 > Math.PI ? 1 : 0; const p = (r, t) => `${cx + r * Math.cos(t)},${cy + r * Math.sin(t)}`; return `<path d="M${p(rOut, a1)} A${rOut},${rOut} 0 ${L} 1 ${p(rOut, a2)} L${p(rIn, a2)} A${rIn},${rIn} 0 ${L} 0 ${p(rIn, a1)} Z" fill="${fill}" stroke="#fff" stroke-width="1.5"/>`; };
        groups.forEach((g, gi) => { const sub = items.filter((x) => x.g === g); const gv = sub.reduce((s, x) => s + x.v, 0); const a2 = a + (gv / tot) * 2 * Math.PI; b += arc(r1, r2, a, a2, col(gi)); let aa = a; sub.forEach((x) => { const e = aa + (x.v / tot) * 2 * Math.PI; if (x.sub) b += arc(r2, R, aa, e, col(gi)) .replace('fill="', 'fill-opacity=".7" fill="'); aa = e; }); a = a2; });
        return b;
      });
    }
    case 'boxWhisker': {
      const stats = series.map((s) => { const v = [...s.values].filter(Number.isFinite).sort((x, y) => x - y); const q = (p) => { const k = (v.length - 1) * p; const f = Math.floor(k); return v[f] + (v[Math.min(v.length - 1, f + 1)] - v[f]) * (k - f); }; return { name: s.name, min: v[0], q1: q(0.25), med: q(0.5), q3: q(0.75), max: v[v.length - 1], mean: v.reduce((a, x) => a + x, 0) / (v.length || 1) }; });
      const lo = Math.min(...stats.map((s) => s.min)); const hi = Math.max(...stats.map((s) => s.max)); const [ymin, ymax] = [Math.min(0, lo), niceMax(hi)];
      return frame(c, col, serLegend, (P) => { let b = valueAxis(P, ymin, ymax, false, c.gridlines !== false); const band = P.w / Math.max(1, stats.length); const Y = (v) => P.y + P.h - ((v - ymin) / (ymax - ymin)) * P.h;
        stats.forEach((s, i) => { const x = P.x + band * i + band / 2; const bw = band * 0.4; b += `<line x1="${x}" x2="${x}" y1="${Y(s.max)}" y2="${Y(s.q3)}" stroke="#374151"/><line x1="${x}" x2="${x}" y1="${Y(s.q1)}" y2="${Y(s.min)}" stroke="#374151"/><line x1="${x - bw / 3}" x2="${x + bw / 3}" y1="${Y(s.max)}" y2="${Y(s.max)}" stroke="#374151"/><line x1="${x - bw / 3}" x2="${x + bw / 3}" y1="${Y(s.min)}" y2="${Y(s.min)}" stroke="#374151"/><rect x="${x - bw / 2}" y="${Y(s.q3)}" width="${bw}" height="${Math.max(1, Y(s.q1) - Y(s.q3))}" fill="${col(i)}" fill-opacity=".75" stroke="#374151"/><line x1="${x - bw / 2}" x2="${x + bw / 2}" y1="${Y(s.med)}" y2="${Y(s.med)}" stroke="#111" stroke-width="2"/><text x="${x}" y="${Y(s.mean) + 4}" font-size="12" text-anchor="middle">×</text><text x="${x}" y="${P.y + P.h + 16}" font-size="11.5" text-anchor="middle" fill="#374151">${esc(s.name)}</text>`; });
        return b; });
    }
  }
  return null;
}
