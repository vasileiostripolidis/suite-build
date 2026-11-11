// Συγχώνευση κελιών: «Συγχώνευση και στοίχιση στο κέντρο», «Συγχώνευση κατά μήκος», «Συγχώνευση κελιών», «Κατάργηση συγχώνευσης».
import { denied } from './guard.js';
import { S, sheet, toast, emit } from './state.js';
import { setSelection } from './sel.js';
import { render, invalidateGeom } from './grid.js';
import { dataChanged } from './sel.js';
import { intern, merge, styleIndexAt } from '../core/styles.js';
import { key, MAX_ROWS, MAX_COLS } from '../engine/address.js';
import { dialog } from './dialogs.js';

const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const hasContent = (sh, r, c) => { const x = sh.cells.get(key(r, c)); return !!x && (x.f != null || (x.v != null && x.v !== '')); };
const overlaps = (a, b) => !(a.r2 < b.r1 || a.r1 > b.r2 || a.c2 < b.c1 || a.c1 > b.c2);

/** mode: 'center' | 'across' | 'cells' | 'unmerge' */
export async function mergeCommand(mode) {
  if (denied('formatCells')) return;
  const sh = sheet(); const si = S.si;
  if (mode === 'unmerge') {
    const before = sh.merges.length;
    S.doc.part('Κατάργηση συγχώνευσης', si, 'merges', () => { sh.merges = sh.merges.filter((m) => !S.sel.ranges.some((g) => overlaps(m, g))); }, snapSel());
    if (sh.merges.length === before) return;
    return finish(S.sel.ranges);
  }
  // περιοχές προς συγχώνευση
  let targets = [];
  for (const g of S.sel.ranges) {
    if (g.r2 - g.r1 >= 65535 || g.c2 - g.c1 >= MAX_COLS - 1) { toast('Η συγχώνευση ολόκληρων γραμμών/στηλών δεν υποστηρίζεται.'); return; }
    if (mode === 'across') for (let r = g.r1; r <= g.r2; r++) { if (g.c2 > g.c1) targets.push({ r1: r, c1: g.c1, r2: r, c2: g.c2 }); }
    else if (g.r2 > g.r1 || g.c2 > g.c1) targets.push({ ...g });
  }
  if (!targets.length) {
    // ένα κελί που ήδη είναι συγχωνευμένο: η εντολή λειτουργεί ως διακόπτης (όπως στο Excel)
    if (sh.merges.some((m) => S.sel.ranges.some((g) => overlaps(m, g)))) return mergeCommand('unmerge');
    return;
  }
  // αν η επιλογή είναι ήδη ακριβώς συγχωνευμένη, το κουμπί καταργεί τη συγχώνευση
  if (mode === 'center' && targets.every((t) => sh.merges.some((m) => m.r1 === t.r1 && m.c1 === t.c1 && m.r2 === t.r2 && m.c2 === t.c2))) return mergeCommand('unmerge');
  // πολλές τιμές: προειδοποίηση
  let lost = 0;
  for (const t of targets) { let n = 0; for (let r = t.r1; r <= t.r2 && n < 2; r++) for (let c = t.c1; c <= t.c2; c++) if (hasContent(sh, r, c) && !(r === t.r1 && c === t.c1)) n++; lost += n; }
  if (lost) {
    const ok = await dialog({ title: 'Συγχώνευση κελιών', body: '<div style="max-width:420px">Η συγχώνευση κελιών διατηρεί μόνο την πάνω αριστερή τιμή και απορρίπτει τις άλλες τιμές.</div>', ok: 'OK' });
    if (!ok) return;
  }
  // αν το πάνω αριστερό είναι κενό, κρατάμε την πρώτη τιμή της περιοχής (όπως το Excel)
  S.doc.change('Συγχώνευση', () => {
    S.doc.capturePart(si, 'merges');
    for (const t of targets) {
      let first = null; for (let r = t.r1; r <= t.r2 && !first; r++) for (let c = t.c1; c <= t.c2; c++) if (hasContent(sh, r, c)) { first = { r, c }; break; }
      const topStyle = styleIndexAt(sh, t.r1, t.c1);
      if (first && (first.r !== t.r1 || first.c !== t.c1)) { const x = sh.cells.get(key(first.r, first.c)); S.doc.put(si, t.r1, t.c1, { v: x.v, f: x.f, s: topStyle, q: x.q }); }
      let st = S.wb.styles[topStyle] || {}; if (mode === 'center') st = merge(st, { align: { h: 'center' } });
      const sIdx = intern(S.wb, st);
      for (let r = t.r1; r <= t.r2; r++) for (let c = t.c1; c <= t.c2; c++) {
        if (r === t.r1 && c === t.c1) { S.doc.styleCell(si, r, c, sIdx); continue; }
        if (hasContent(sh, r, c)) S.doc.put(si, r, c, { v: null, f: null, s: sIdx }); else S.doc.styleCell(si, r, c, sIdx);
      }
      sh.merges = sh.merges.filter((m) => !overlaps(m, t)); sh.merges.push({ r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 });
    }
  }, snapSel());
  finish(S.sel.ranges);
}
function finish(ranges) {
  invalidateGeom(); dataChanged();
  setSelection(ranges, S.sel.r, S.sel.c, { keepAnchor: true, scroll: false });
  emit('changed'); render();
}
/** Η τρέχουσα επιλογή περιέχει συγχωνευμένα κελιά; (για την κατάσταση του κουμπιού) */
export function selectionMerged() { const sh = sheet(); return sh.merges.some((m) => S.sel.ranges.some((g) => overlaps(m, g))); }
export { MAX_ROWS };
