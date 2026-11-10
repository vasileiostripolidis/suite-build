// Επεξεργασία αναφορών μέσα στο κείμενο τύπων, διατηρώντας τη μορφή που έγραψε ο χρήστης:
// μετονομασία/διαγραφή φύλλου, εισαγωγή/διαγραφή γραμμών και στηλών, μετατόπιση σχετικών αναφορών (αντιγραφή).
import { tokenize } from './parser.js';
import { colIndex, colName, MAX_ROWS, MAX_COLS } from './address.js';

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/;
const COL = /^(\$?)([A-Za-z]{1,3})$/;
const ROW = /^(\$?)(\d+)$/;

/** Χρειάζεται εισαγωγικά το όνομα φύλλου; */
export function needsQuote(name) {
  return !/^[A-Za-z_À-￿][\w.À-￿]*$/.test(name) || /^[A-Za-z]{1,3}\d+$/.test(name) || /^R\d*C\d*$/i.test(name) || /^(true|false)$/i.test(name);
}
export function sheetPrefix(a, b) {
  const both = b && b !== a ? a + ':' + b : a;
  return (needsQuote(a) || (b && needsQuote(b)) ? `'${both.replace(/'/g, "''")}'` : both) + '!';
}
function sheetOfTok(tok) { const v = tok.v; const m = /^([^:]+):([^:]+)$/.exec(v); return m ? [m[1], m[2]] : [v, null]; }

/** Σαρώνει τα tokens και ομαδοποιεί τις αναφορές. Επιστρέφει λίστα κομματιών: {text} ή {ref}. */
function units(f) {
  let toks; try { toks = tokenize(f); } catch { return null; }
  const out = []; let k = 0;
  const part = (tok) => (tok && (tok.k === 'id' || tok.k === 'num') ? tok.raw : null);
  while (k < toks.length) {
    const t = toks[k];
    let sheetTok = null; let j = k;
    if (t.k === 'sheet') { sheetTok = t; j = k + 1; }
    const a = part(toks[j]); const nxt = toks[j + 1];
    const isFunc = nxt && nxt.k === 'op' && nxt.v === '(';
    if (a != null && !isFunc) {
      const colon = nxt && nxt.k === 'op' && nxt.v === ':';
      const b = colon ? part(toks[j + 2]) : null;
      const afterB = colon ? toks[j + 3] : null;
      if (b != null && !(afterB && afterB.k === 'op' && afterB.v === '(')) {
        const ca = CELL.exec(a); const cb = CELL.exec(b);
        if (ca && cb) { out.push({ ref: { sheetTok, kind: 'range', a: cell(ca), b: cell(cb) } }); k = j + 3; continue; }
        const xa = COL.exec(a); const xb = COL.exec(b);
        if (xa && xb) { out.push({ ref: { sheetTok, kind: 'cols', a: { c: colIndex(xa[2]), ac: !!xa[1] }, b: { c: colIndex(xb[2]), ac: !!xb[1] } } }); k = j + 3; continue; }
        const ya = ROW.exec(a); const yb = ROW.exec(b);
        if (ya && yb) { out.push({ ref: { sheetTok, kind: 'rows', a: { r: +ya[2] - 1, ar: !!ya[1] }, b: { r: +yb[2] - 1, ar: !!yb[1] } } }); k = j + 3; continue; }
      }
      const ca = CELL.exec(a);
      if (ca && toks[j].k === 'id') { out.push({ ref: { sheetTok, kind: 'cell', a: cell(ca) } }); k = j + 1; continue; }
    }
    if (sheetTok) { out.push({ ref: { sheetTok, kind: 'other' } }); k++; continue; }
    out.push({ text: t.raw }); k++;
  }
  return out;
}
const cell = (m) => ({ c: colIndex(m[2]), r: +m[4] - 1, ac: !!m[1], ar: !!m[3] });
const cellText = (x) => (x.ac ? '$' : '') + colName(x.c) + (x.ar ? '$' : '') + (x.r + 1);
function refText(u) {
  const pre = u.sheetTok ? u.sheetRaw ?? u.sheetTok.raw : '';
  switch (u.kind) {
    case 'cell': return pre + cellText(u.a);
    case 'range': return pre + cellText(u.a) + ':' + cellText(u.b);
    case 'cols': return pre + (u.a.ac ? '$' : '') + colName(u.a.c) + ':' + (u.b.ac ? '$' : '') + colName(u.b.c);
    case 'rows': return pre + (u.a.ar ? '$' : '') + (u.a.r + 1) + ':' + (u.b.ar ? '$' : '') + (u.b.r + 1);
    default: return pre;
  }
}
function rebuild(list, fn) {
  if (!list) return null;
  return list.map((p) => (p.text != null ? p.text : fn(p.ref) ?? refText(p.ref))).join('');
}

/** Μετονομασία φύλλου. */
export function renameSheetRefs(f, oldName, newName) {
  const list = units(f); const lo = oldName.toLowerCase(); let changed = false;
  const out = rebuild(list, (u) => {
    if (!u.sheetTok) return null; const [a, b] = sheetOfTok(u.sheetTok);
    const na = a.toLowerCase() === lo ? newName : a; const nb = b && b.toLowerCase() === lo ? newName : b;
    if (na === a && nb === b) return null; changed = true; u.sheetRaw = sheetPrefix(na, nb); return null;
  });
  return changed ? out : f;
}
/** Διαγραφή φύλλου: οι αναφορές γίνονται #REF! (οι 3Δ περιοχές συρρικνώνονται όπως στο Excel). */
export function deleteSheetRefs(f, name, order) {
  const list = units(f); const lo = name.toLowerCase(); let changed = false;
  const out = rebuild(list, (u) => {
    if (!u.sheetTok) return null; const [a, b] = sheetOfTok(u.sheetTok);
    if (b) {
      const ia = order.findIndex((s) => s.toLowerCase() === a.toLowerCase()); const ib = order.findIndex((s) => s.toLowerCase() === b.toLowerCase()); const id = order.findIndex((s) => s.toLowerCase() === lo);
      if (id !== ia && id !== ib) return null;
      changed = true; let na = ia; let nb = ib; const step = ia <= ib ? 1 : -1;
      if (id === ia) na = ia + step; if (id === ib) nb = ib - step;
      if ((nb - na) * step < 0) return '#REF!';
      u.sheetRaw = sheetPrefix(order[na], na === nb ? null : order[nb]); return null;
    }
    if (a.toLowerCase() !== lo) return null; changed = true; return '#REF!';
  });
  return changed ? out : f;
}
/**
 * Εισαγωγή (n>0) ή διαγραφή (n<0) γραμμών/στηλών στο φύλλο target, από τη θέση at.
 * ownSheet: το φύλλο όπου βρίσκεται ο τύπος (για αναφορές χωρίς όνομα φύλλου).
 */
export function shiftRefs(f, { ownSheet, target, axis, at, n }) {
  const list = units(f); let changed = false; const lo = target.toLowerCase();
  const MAX = axis === 'row' ? MAX_ROWS : MAX_COLS; const del = n < 0 ? -n : 0; const end = at + del - 1;
  const mv1 = (x) => { if (x < at) return x; if (n > 0) return x + n; if (x > end) return x - del; return null; };
  const mvLo = (x) => { if (x < at) return x; if (n > 0) return x + n; return x > end ? x - del : at; };
  const mvHi = (x) => { if (x < at) return x; if (n > 0) return x + n; return x > end ? x - del : at - 1; };
  const out = rebuild(list, (u) => {
    if (u.kind === 'other') return null;
    const [a, b] = u.sheetTok ? sheetOfTok(u.sheetTok) : [ownSheet, null];
    if (b || a.toLowerCase() !== lo) return null;
    const key = axis === 'row' ? 'r' : 'c';
    if (u.kind === 'cell') { const v = mv1(u.a[key]); if (v === u.a[key]) return null; changed = true; if (v == null || v >= MAX) return (u.sheetTok ? u.sheetTok.raw : '') + '#REF!'; u.a[key] = v; return null; }
    if ((u.kind === 'cols' && axis === 'row') || (u.kind === 'rows' && axis === 'col')) return null;
    const x1 = Math.min(u.a[key], u.b[key]); const x2 = Math.max(u.a[key], u.b[key]);
    const y1 = mvLo(x1); const y2 = mvHi(x2); if (y1 === x1 && y2 === x2) return null; changed = true;
    if (y2 < y1 || y1 >= MAX) return (u.sheetTok ? u.sheetTok.raw : '') + '#REF!';
    const lowFirst = u.a[key] <= u.b[key]; u.a[key] = lowFirst ? y1 : Math.min(y2, MAX - 1); u.b[key] = lowFirst ? Math.min(y2, MAX - 1) : y1; return null;
  });
  return changed ? out : f;
}
/** Αντιγραφή τύπου κατά (dr, dc): οι σχετικές αναφορές μετακινούνται, οι απόλυτες ($) μένουν. */
export function offsetRefs(f, dr, dc) {
  if (!dr && !dc) return f;
  const list = units(f);
  return rebuild(list, (u) => {
    const bad = () => (u.sheetTok ? u.sheetTok.raw : '') + '#REF!';
    const mv = (x) => { if (x.r != null && !x.ar) x.r += dr; if (x.c != null && !x.ac) x.c += dc; return (x.r == null || (x.r >= 0 && x.r < MAX_ROWS)) && (x.c == null || (x.c >= 0 && x.c < MAX_COLS)); };
    if (u.kind === 'cell') return mv(u.a) ? null : bad();
    if (u.kind === 'range' || u.kind === 'cols' || u.kind === 'rows') return mv(u.a) && mv(u.b) ? null : bad();
    return null;
  }) ?? f;
}
/** Μετακίνηση περιοχής (αποκοπή/επικόλληση): οι αναφορές που δείχνουν μέσα στην πηγή ακολουθούν. */
export function moveRefs(f, { ownSheet, sheet, r1, c1, r2, c2, dr, dc, toSheet }) {
  const list = units(f); let changed = false; const lo = sheet.toLowerCase();
  const inside = (x) => x.r >= r1 && x.r <= r2 && x.c >= c1 && x.c <= c2;
  const out = rebuild(list, (u) => {
    if (u.kind !== 'cell' && u.kind !== 'range') return null;
    const [a, b] = u.sheetTok ? sheetOfTok(u.sheetTok) : [ownSheet, null]; if (b || a.toLowerCase() !== lo) return null;
    const pts = u.kind === 'cell' ? [u.a] : [u.a, u.b]; if (!pts.every(inside)) return null;
    changed = true; for (const x of pts) { x.r += dr; x.c += dc; }
    if (toSheet && toSheet.toLowerCase() !== (ownSheet || '').toLowerCase()) u.sheetRaw = sheetPrefix(toSheet); else if (toSheet && u.sheetTok) u.sheetRaw = sheetPrefix(toSheet);
    return null;
  });
  return changed ? out : f;
}

/** Οι αναφορές ενός (ίσως ημιτελούς) τύπου με τη θέση τους στο κείμενο: [{ sheet, r1,c1,r2,c2, start, end }]. */
export function listRefs(f) {
  let toks; try { toks = tokenize(f); } catch { // ημιτελής τύπος: κρατάμε ό,τι αναλύεται
    for (let n = f.length - 1; n > 0; n--) { try { toks = tokenize(f.slice(0, n)); break; } catch { /* */ } }
    if (!toks) return [];
  }
  const out = []; let pos = 0; const at = []; for (const t of toks) { at.push(pos); pos += t.raw.length; }
  const part = (t) => (t && (t.k === 'id' || t.k === 'num') ? t.raw : null);
  for (let k = 0; k < toks.length; k++) {
    let j = k; let sheet = null;
    if (toks[k].k === 'sheet') { sheet = sheetOfTok(toks[k]); j = k + 1; }
    const a = part(toks[j]); if (a == null) continue;
    const nx = toks[j + 1]; if (nx && nx.k === 'op' && nx.v === '(') continue;
    const colon = nx && nx.k === 'op' && nx.v === ':'; const b = colon ? part(toks[j + 2]) : null;
    const start = at[k]; let end; let g = null;
    if (b != null) {
      const ca = CELL.exec(a); const cb = CELL.exec(b); const xa = COL.exec(a); const xb = COL.exec(b); const ya = ROW.exec(a); const yb = ROW.exec(b);
      if (ca && cb) g = { r1: +ca[4] - 1, c1: colIndex(ca[2]), r2: +cb[4] - 1, c2: colIndex(cb[2]) };
      else if (xa && xb) g = { r1: 0, c1: colIndex(xa[2]), r2: MAX_ROWS - 1, c2: colIndex(xb[2]) };
      else if (ya && yb) g = { r1: +ya[2] - 1, c1: 0, r2: +yb[2] - 1, c2: MAX_COLS - 1 };
      if (g) { end = at[j + 2] + toks[j + 2].raw.length; k = j + 2; }
    }
    if (!g) { const ca = CELL.exec(a); if (ca && toks[j].k === 'id') { g = { r1: +ca[4] - 1, c1: colIndex(ca[2]), r2: +ca[4] - 1, c2: colIndex(ca[2]) }; end = at[j] + toks[j].raw.length; k = j; } }
    if (g) out.push({ sheet: sheet ? sheet[0] : null, r1: Math.min(g.r1, g.r2), c1: Math.min(g.c1, g.c2), r2: Math.max(g.r1, g.r2), c2: Math.max(g.c1, g.c2), start, end });
  }
  return out;
}
/** F4: εναλλαγή απόλυτης/σχετικής αναφοράς στο σημείο του δρομέα. Επιστρέφει { text, start, end } ή null. */
export function cycleAbs(f, caret) {
  const refs = listRefs(f); const r = refs.find((x) => caret >= x.start && caret <= x.end); if (!r) return null;
  const seg = f.slice(r.start, r.end); const bang = seg.lastIndexOf('!'); const pre = bang >= 0 ? seg.slice(0, bang + 1) : ''; const body = seg.slice(bang + 1);
  const cyc = (p) => { const m = CELL.exec(p); if (!m) return p; const st = (m[1] ? 2 : 0) + (m[3] ? 1 : 0); const nx = { 0: 3, 3: 1, 1: 2, 2: 0 }[st]; return (nx & 2 ? '$' : '') + m[2] + (nx & 1 ? '$' : '') + m[4]; };
  const nb = body.split(':').map(cyc).join(':'); const text = f.slice(0, r.start) + pre + nb + f.slice(r.end);
  return { text, start: r.start, end: r.start + pre.length + nb.length };
}
