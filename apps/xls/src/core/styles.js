// Στυλ κελιών: αποθηκεύονται μία φορά στο βιβλίο (wb.styles) και τα κελιά/γραμμές/στήλες κρατούν δείκτη.
// Μορφή: { font:{name,size,b,i,u,s,color}, fill:{color}, align:{h,v,wrap,indent,rotate}, numFmt, border:{t,b,l,r}, locked, hidden }

export const DEFAULT_FONT = { name: 'Calibri', size: 11, color: '#000000' };

/** Δείκτης για ένα αντικείμενο στυλ (το ίδιο στυλ → ο ίδιος δείκτης). */
export function intern(wb, style) {
  const clean = prune(style);
  const key = JSON.stringify(clean);
  if (!wb._styleIndex) { wb._styleIndex = new Map(); wb.styles.forEach((s, i) => wb._styleIndex.set(JSON.stringify(prune(s)), i)); }
  let i = wb._styleIndex.get(key);
  if (i == null) { i = wb.styles.length; wb.styles.push(clean); wb._styleIndex.set(key, i); }
  return i;
}
function prune(o) {
  if (o == null || typeof o !== 'object') return o;
  const out = {};
  for (const k of Object.keys(o).sort()) { const v = o[k]; if (v == null || v === false || v === '') continue; if (typeof v === 'object') { const p = prune(v); if (Object.keys(p).length) out[k] = p; } else out[k] = v; }
  return out;
}
/** Συγχώνευση στυλ με «μπάλωμα» (null = αφαίρεση ιδιότητας). */
export function merge(base, patch) {
  const out = { ...(base || {}) };
  for (const [k, v] of Object.entries(patch)) {
    if (v && typeof v === 'object' && !Array.isArray(v)) out[k] = merge(out[k], v);
    else if (v == null) delete out[k]; else out[k] = v;
  }
  return out;
}
/** Δείκτης στυλ για ένα κελί (κελί → γραμμή → στήλη → 0). */
export function styleIndexAt(sh, r, c) {
  const cell = sh.cells.get(r * 16384 + c);
  if (cell && cell.s != null) return cell.s;
  const rw = sh.rows.get(r); if (rw && rw.s != null) return rw.s;
  const cl = sh.cols.get(c); if (cl && cl.s != null) return cl.s;
  return 0;
}
export const styleAt = (wb, sh, r, c) => wb.styles[styleIndexAt(sh, r, c)] || {};
/** Γραμματοσειρά CSS για canvas. */
export function cssFont(st, zoom = 1) {
  const f = st.font || {}; const size = (f.size || DEFAULT_FONT.size) * (96 / 72) * zoom;
  return `${f.i ? 'italic ' : ''}${f.b ? 'bold ' : ''}${size.toFixed(2)}px "${f.name || DEFAULT_FONT.name}", Carlito, "Segoe UI", Arial, sans-serif`;
}
