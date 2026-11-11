// Δομημένες αναφορές πινάκων σε αρχεία: πλήρης μορφή για .xlsx και μετατροπή σε κανονικές αναφορές για .ods.
import { colName } from '../engine/address.js';
import { isRef } from '../engine/values.js';

/**
 * Δομημένες αναφορές για το αρχείο: «[Στήλη]» → «Πίνακας[Στήλη]» και «[@Στήλη]» → «Πίνακας[[#This Row],[Στήλη]]»
 * (μορφή που απαιτεί το Excel/LibreOffice στα αρχεία).
 */
export function qualifyStructRefs(f, tableName) { return scan(f, (name, inner) => (name || tableName ? (name || tableName) + inner : null)); }
/** Αντικατάσταση κάθε δομημένης αναφοράς με τη συνάρτηση fn(όνομα πίνακα ή null, «[…]» σε πλήρη μορφή) → κείμενο ή null (χωρίς αλλαγή). */
function scan(f, fn) {
  if (!f.includes('[')) return f;
  let out = ''; let i = 0; let inStr = false;
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') { inStr = !inStr; out += ch; i++; continue; }
    if (inStr || ch !== '[') { out += ch; i++; continue; }
    // όνομα πίνακα πριν από την αγκύλη;
    const m = /([A-Za-z_\u0370-\u03ff\u1f00-\u1fff\\][\w.\u0370-\u03ff\u1f00-\u1fff]*)$/.exec(out); const prev = out[out.length - 1];
    let name = m && !/[!'$]/.test(prev || '') ? m[1] : null; if (name && /^(TRUE|FALSE)$/i.test(name)) name = null;
    // τέλος της δομημένης αναφοράς (ισορροπημένες αγκύλες, με ' ως διαφυγή)
    let d = 0; let j = i; for (; j < f.length; j++) { if (f[j] === "'") { j++; continue; } if (f[j] === '[') d++; else if (f[j] === ']') { d--; if (d === 0) break; } }
    let inner = f.slice(i + 1, j); // χωρίς τις εξωτερικές αγκύλες
    if (inner.startsWith('@')) { const col = inner.slice(1).trim(); inner = col ? `[#This Row],${col.startsWith('[') ? col : '[' + col + ']'}` : '[#This Row]'; inner = '[' + inner + ']'; } else inner = '[' + inner + ']';
    if (name) out = out.slice(0, out.length - name.length);
    const rep = fn(name, inner); out += rep == null ? (name || '') + f.slice(i, j + 1) : rep; i = j + 1;
  }
  return out;
}

/** Δομημένες αναφορές → απόλυτες αναφορές κελιών (για μορφές που δεν έχουν πίνακες, π.χ. .ods). */
export function expandStructRefs(wb, si, r, c, f) {
  if (!f.includes('[')) return f;
  return scan(f, (name, inner) => {
    let x; try { x = wb.ev.structRef((name || '') + inner, { si, r, c }); } catch { return null; }
    if (!isRef(x)) return '#REF!';
    const sn = wb.sheets[x.sheet]?.name; const pre = x.sheet === si ? '' : (/^[A-Za-z_\u0370-\u03ff][\w.\u0370-\u03ff]*$/.test(sn) ? sn : `'${sn.replace(/'/g, "''")}'`) + '!';
    const a = `$${colName(x.c1)}$${x.r1 + 1}`; const b = `$${colName(x.c2)}$${x.r2 + 1}`;
    return pre + (a === b ? a : `${a}:${b}`);
  });
}
