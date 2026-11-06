// Ενσωματωμένο «υπολογιστικό φύλλο»: πίνακας με data-sheet όπου τα κελιά που αρχίζουν με = υπολογίζονται
// (A1, A1:B3, SUM, AVERAGE, MIN, MAX, IF …). Όταν ο κέρσορας είναι μέσα στο κελί φαίνεται ο τύπος, αλλιώς το αποτέλεσμα.
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { TableMap } from '@tiptap/pm/tables';
import { evalExpr, formatNumber } from './fieldengine.js';

const key = new PluginKey('sheet');
const colName = (c) => { let s = ''; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };

function computeTable(table) {
  const map = TableMap.get(table); const cells = {}; const offs = {};
  for (let r = 0; r < map.height; r++) for (let c = 0; c < map.width; c++) {
    const off = map.map[r * map.width + c]; const n = table.nodeAt(off); const ref = colName(c) + (r + 1);
    if (offs[off] != null) continue; offs[off] = ref; cells[ref] = { text: (n?.textContent || '').trim(), off };
  }
  const val = {}; const num = (t) => { const v = parseFloat(String(t).replace(/\s/g, '').replace(/\.(?=\d{3}\b)/g, '').replace(',', '.')); return isNaN(v) ? 0 : v; };
  for (const [ref, c] of Object.entries(cells)) if (!c.text.startsWith('=')) val[ref] = num(c.text);
  const vars = new Proxy(val, { get: (o, k) => { if (k in o) return o[k]; const m = String(k).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/); if (!m) return 0; const ci = (s) => s.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1; const out = []; for (let r = +m[2]; r <= +m[4]; r++) for (let c = ci(m[1]); c <= ci(m[3]); c++) out.push(o[colName(c) + r] ?? 0); return out; } });
  const res = {};
  for (let pass = 0; pass < 6; pass++) {
    let changed = false;
    for (const [ref, c] of Object.entries(cells)) {
      if (!c.text.startsWith('=')) continue;
      let v; try { v = evalExpr(c.text.slice(1), vars); } catch { v = NaN; }
      if (val[ref] !== v) { val[ref] = v; changed = true; }
      res[c.off] = Number.isFinite(v) ? formatNumber(v, Number.isInteger(v) ? '0' : '#,##0.00') : '#ΤΙΜΗ!';
    }
    if (!changed) break;
  }
  return res;
}
function build(state) {
  const decos = []; const { from } = state.selection;
  state.doc.descendants((node, pos) => {
    if (node.type.name !== 'table') return true;
    if (!node.attrs.sheet) return false;
    const res = computeTable(node);
    for (const [off, text] of Object.entries(res)) {
      const cellPos = pos + 1 + +off; const cell = state.doc.nodeAt(cellPos); if (!cell) continue;
      const inside = from > cellPos && from < cellPos + cell.nodeSize;
      if (inside) { decos.push(Decoration.node(cellPos, cellPos + cell.nodeSize, { class: 'sheet-editing' })); continue; }
      decos.push(Decoration.node(cellPos, cellPos + cell.nodeSize, { class: 'sheet-formula', 'data-value': text }));
    }
    return false;
  });
  return DecorationSet.create(state.doc, decos);
}
export const Sheet = Extension.create({
  name: 'sheet',
  addGlobalAttributes() {
    return [{ types: ['table'], attributes: { sheet: { default: false, parseHTML: (el) => el.hasAttribute('data-sheet'), renderHTML: (a) => (a.sheet ? { 'data-sheet': '' } : {}) } } }];
  },
  addProseMirrorPlugins() {
    return [new Plugin({
      key,
      state: { init: (_, st) => build(st), apply: (tr, old, _o, st) => (tr.docChanged || tr.selectionSet ? build(st) : old) },
      props: { decorations: (st) => key.getState(st) },
    })];
  },
});
export { colName, computeTable };
/** Για την εξαγωγή: πλέγμα κειμένων → πλέγμα εμφανιζόμενων τιμών (οι τύποι υπολογίζονται). */
export function computeGrid(texts) {
  const val = {}; const formulas = [];
  const num = (t) => { const v = parseFloat(String(t).replace(/\s/g, '').replace(/\.(?=\d{3}\b)/g, '').replace(',', '.')); return isNaN(v) ? 0 : v; };
  texts.forEach((row, r) => row.forEach((t, c) => { const ref = colName(c) + (r + 1); if (String(t).trim().startsWith('=')) formulas.push([r, c, ref, t.trim().slice(1)]); else val[ref] = num(t); }));
  const vars = new Proxy(val, { get: (o, k) => { if (k in o) return o[k]; const m = String(k).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/); if (!m) return 0; const ci = (s) => s.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1; const out = []; for (let r = +m[2]; r <= +m[4]; r++) for (let c = ci(m[1]); c <= ci(m[3]); c++) out.push(o[colName(c) + r] ?? 0); return out; } });
  for (let pass = 0; pass < 6; pass++) { let ch = false; for (const [, , ref, f] of formulas) { let v; try { v = evalExpr(f, vars); } catch { v = NaN; } if (val[ref] !== v) { val[ref] = v; ch = true; } } if (!ch) break; }
  const out = texts.map((row) => row.slice());
  for (const [r, c, ref] of formulas) out[r][c] = Number.isFinite(val[ref]) ? formatNumber(val[ref], Number.isInteger(val[ref]) ? '0' : '#,##0.00') : '#ΤΙΜΗ!';
  return { out, formulas: new Set(formulas.map(([r, c]) => r + ',' + c)) };
}
