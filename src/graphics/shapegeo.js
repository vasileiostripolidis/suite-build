// Γεωμετρία σχημάτων: σημεία περιγράμματος (για επεξεργασία σημείων, συγχώνευση, περιστροφή 3D) σε χώρο 200×120.
const W = 200; const H = 120;

/** Μετατρέπει πολύγωνα σε διαδρομή SVG· με smooth γίνονται ομαλές καμπύλες (Catmull-Rom → Bézier). */
export function polysToD(polys, smooth = false, open = false) {
  const f = (v) => +v.toFixed(2);
  return polys.map((p) => {
    if (!p.length) return '';
    if (!smooth || p.length < 3) return `M${f(p[0][0])} ${f(p[0][1])}` + p.slice(1).map((q) => ` L${f(q[0])} ${f(q[1])}`).join('') + (open ? '' : ' Z');
    const n = p.length; const at = (i) => (open ? p[Math.max(0, Math.min(n - 1, i))] : p[(i + n) % n]);
    let d = `M${f(p[0][0])} ${f(p[0][1])}`;
    for (let i = 0; i < (open ? n - 1 : n); i++) {
      const p0 = at(i - 1); const p1 = at(i); const p2 = at(i + 1); const p3 = at(i + 2);
      d += ` C${f(p1[0] + (p2[0] - p0[0]) / 6)} ${f(p1[1] + (p2[1] - p0[1]) / 6)} ${f(p2[0] - (p3[0] - p1[0]) / 6)} ${f(p2[1] - (p3[1] - p1[1]) / 6)} ${f(p2[0])} ${f(p2[1])}`;
    }
    return d + (open ? '' : ' Z');
  }).join(' ');
}

/** Σημεία από τη γεωμετρία ενός SVG (πρώτο γεωμετρικό στοιχείο). */
export function sampleGeometry(svgInner) {
  const host = document.createElement('div'); host.style.cssText = 'position:absolute;left:-9999px;top:0;width:200px;height:120px;visibility:hidden';
  host.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">${svgInner}</svg>`;
  document.body.appendChild(host);
  try {
    const el = host.querySelector('polygon,polyline,line,rect,ellipse,circle,path'); if (!el) return { polys: [[[6, 6], [194, 6], [194, 114], [6, 114]]], smooth: false };
    const tag = el.tagName.toLowerCase(); const num = (a) => +el.getAttribute(a) || 0;
    if (tag === 'polygon' || tag === 'polyline') { const v = el.getAttribute('points').trim().split(/[\s,]+/).map(Number); const p = []; for (let i = 0; i + 1 < v.length; i += 2) p.push([v[i], v[i + 1]]); return { polys: [p], smooth: false, open: tag === 'polyline' }; }
    if (tag === 'line') return { polys: [[[num('x1'), num('y1')], [num('x2'), num('y2')]]], smooth: false, open: true };
    if (tag === 'rect' && num('rx') < 8) { const x = num('x'); const y = num('y'); const w = num('width'); const h = num('height'); return { polys: [[[x, y], [x + w, y], [x + w, y + h], [x, y + h]]], smooth: false }; }
    if (tag === 'path') {
      const d = el.getAttribute('d') || '';
      if (!/[CcQqSsTtAa]/.test(d)) { // μόνο ευθύγραμμα τμήματα → ακριβή σημεία
        const polys = []; let cur = null; let x = 0; let y = 0; const re = /([MLHVZmlhvz])([^MLHVZmlhvz]*)/g; let m;
        while ((m = re.exec(d))) {
          const c = m[1]; const v = m[2].trim() ? m[2].trim().split(/[\s,]+/).map(Number) : [];
          if (c === 'M' || c === 'm') { for (let i = 0; i + 1 < v.length; i += 2) { x = c === 'm' ? x + v[i] : v[i]; y = c === 'm' ? y + v[i + 1] : v[i + 1]; if (i === 0) { cur = [[x, y]]; polys.push(cur); } else cur.push([x, y]); } }
          else if (c === 'L' || c === 'l') for (let i = 0; i + 1 < v.length; i += 2) { x = c === 'l' ? x + v[i] : v[i]; y = c === 'l' ? y + v[i + 1] : v[i + 1]; cur?.push([x, y]); }
          else if (c === 'H' || c === 'h') for (const a of v) { x = c === 'h' ? x + a : a; cur?.push([x, y]); }
          else if (c === 'V' || c === 'v') for (const a of v) { y = c === 'v' ? y + a : a; cur?.push([x, y]); }
        }
        return { polys: polys.map((p) => (p.length > 1 && p[0][0] === p[p.length - 1][0] && p[0][1] === p[p.length - 1][1] ? p.slice(0, -1) : p)), smooth: false };
      }
    }
    const L = el.getTotalLength(); const n = tag === 'rect' ? 32 : 24; const p = [];
    for (let i = 0; i < n; i++) { const q = el.getPointAtLength((L * i) / n); p.push([+q.x.toFixed(2), +q.y.toFixed(2)]); }
    return { polys: [p], smooth: true };
  } finally { host.remove(); }
}

/** Προβολή σημείου (χώρος 200×120) μετά από περιστροφή X/Y (μοίρες) και προοπτική. */
export function projector(r) {
  const ax = ((r.x || 0) * Math.PI) / 180; const ay = ((r.y || 0) * Math.PI) / 180; const per = r.persp || 0;
  const cx = W / 2; const cy = H / 2;
  return ([px, py]) => {
    let x = px - cx; let y = py - cy; let z = 0;
    // rotateX
    let y2 = y * Math.cos(ax) - z * Math.sin(ax); let z2 = y * Math.sin(ax) + z * Math.cos(ax); y = y2; z = z2;
    // rotateY
    const x2 = x * Math.cos(ay) + z * Math.sin(ay); z2 = -x * Math.sin(ay) + z * Math.cos(ay); x = x2; z = z2;
    const k = per > 0 ? per / Math.max(1, per - z) : 1;
    return [+(cx + x * k).toFixed(2), +(cy + y * k).toFixed(2)];
  };
}
/** Συγγενική προσέγγιση της προβολής γύρω από το κέντρο (για κείμενο). */
export function affineOf(proj) {
  const c = proj([W / 2, H / 2]); const ex = proj([W / 2 + 20, H / 2]); const ey = proj([W / 2, H / 2 + 20]);
  const a = (ex[0] - c[0]) / 20; const b = (ex[1] - c[1]) / 20; const cc = (ey[0] - c[0]) / 20; const d = (ey[1] - c[1]) / 20;
  return `matrix(${a.toFixed(4)} ${b.toFixed(4)} ${cc.toFixed(4)} ${d.toFixed(4)} ${(c[0] - a * W / 2 - cc * H / 2).toFixed(2)} ${(c[1] - b * W / 2 - d * H / 2).toFixed(2)})`;
}
