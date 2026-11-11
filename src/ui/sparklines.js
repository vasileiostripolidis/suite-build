// Γραφήματα σε κελιά (sparklines): γραμμή, στήλη, κέρδος/ζημία.
import { denied } from './guard.js';
import { S, sheet, lastRange, toast, commands } from './state.js';
import { render, onPaneDraw } from './grid.js';
import { dialog } from './dialogs.js';
import { readRef, refText } from '../charts/model.js';
import { parseRange } from '../engine/address.js';

const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const NAMES = { line: 'Γραμμή', column: 'Στήλη', stacked: 'Κέρδος/Ζημία' };
const parseRef = (t) => { const m = /^=?(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(String(t).trim()); let si = S.si; let ref = String(t).trim().replace(/^=/, ''); if (m) { si = S.wb.sheetIndex((m[1] || m[2]).replace(/''/g, "'")); ref = m[3]; } const g = parseRange(ref.replace(/\$/g, '').toUpperCase()); return si >= 0 && g ? { si, g } : null; };

export async function sparklineDialog(type) {
  if (denied('objects')) return;
  const g0 = lastRange(); const sh = sheet();
  // αν η επιλογή περιέχει αριθμούς, είναι τα δεδομένα· η θέση προτείνεται δίπλα
  const hasData = (() => { for (let r = g0.r1; r <= g0.r2; r++) for (let c = g0.c1; c <= g0.c2; c++) if (typeof S.wb.getValue(S.si, r, c) === 'number') return true; return false; })();
  const dataTxt = hasData ? refText(S.wb, S.si, g0.r1, g0.c1, g0.r2, g0.c2).slice(1) : '';
  const locTxt = hasData ? (g0.r2 - g0.r1 >= g0.c2 - g0.c1 ? refText(S.wb, S.si, g0.r1, g0.c2 + 1, g0.r2, g0.c2 + 1) : refText(S.wb, S.si, g0.r2 + 1, g0.c1, g0.r2 + 1, g0.c2)).replace(/^=[^!]+!/, '') : refText(S.wb, S.si, g0.r1, g0.c1, g0.r2, g0.c2).replace(/^=[^!]+!/, '');
  const r = await dialog({ title: `Δημιουργία γραφημάτων σε κελιά (${NAMES[type]})`, width: '480px', body: `<label>Περιοχή δεδομένων:<input name="data" value="${dataTxt}"></label><label>Περιοχή θέσης:<input name="loc" value="${locTxt}"></label><div class="cf-row"><label>Χρώμα: <input type="color" name="color" value="${type === 'line' ? '#376092' : '#4472c4'}"></label><label>Αρνητικά: <input type="color" name="neg" value="#d00000"></label>${type === 'line' ? '<label style="flex-direction:row;align-items:center;gap:6px;color:var(--text)"><input type="checkbox" name="markers"> Δείκτες</label>' : ''}<label style="flex-direction:row;align-items:center;gap:6px;color:var(--text)"><input type="checkbox" name="hl"> Υψηλό/χαμηλό σημείο</label></div>` });
  if (!r) return;
  const D = parseRef(r.data); const L = parseRef(r.loc); if (!D || !L) { toast('Μη έγκυρη περιοχή.'); return; }
  if (L.si !== S.si) { toast('Η περιοχή θέσης πρέπει να είναι στο τρέχον φύλλο.'); return; }
  const locCells = []; for (let rr = L.g.r1; rr <= L.g.r2; rr++) for (let cc = L.g.c1; cc <= L.g.c2; cc++) locCells.push([rr, cc]);
  const dr = D.g.r2 - D.g.r1 + 1; const dc = D.g.c2 - D.g.c1 + 1; const items = [];
  if (locCells.length === 1) items.push({ r: locCells[0][0], c: locCells[0][1], data: refText(S.wb, D.si, D.g.r1, D.g.c1, D.g.r2, D.g.c2) });
  else if (locCells.length === dr && (L.g.c1 === L.g.c2)) locCells.forEach(([rr, cc], i) => items.push({ r: rr, c: cc, data: refText(S.wb, D.si, D.g.r1 + i, D.g.c1, D.g.r1 + i, D.g.c2) }));
  else if (locCells.length === dc && (L.g.r1 === L.g.r2)) locCells.forEach(([rr, cc], i) => items.push({ r: rr, c: cc, data: refText(S.wb, D.si, D.g.r1, D.g.c1 + i, D.g.r2, D.g.c1 + i) }));
  else { toast('Η περιοχή θέσης δεν ταιριάζει με την περιοχή δεδομένων (μία γραμμή ή στήλη θέσης ανά γραμμή/στήλη δεδομένων).', 5000); return; }
  const grp = { type, color: r.color, negColor: r.neg, markers: !!r.markers || undefined, high: r.hl || undefined, low: r.hl || undefined, items };
  S.doc.part('Γραφήματα σε κελιά', S.si, 'sparklines', () => {
    const at = new Set(items.map((it) => it.r + ':' + it.c));
    sh.sparklines = [...sh.sparklines.map((x) => ({ ...x, items: x.items.filter((it) => !at.has(it.r + ':' + it.c)) })).filter((x) => x.items.length), grp];
  }, snapSel());
  render();
}
export function clearSparklines() {
  const sh = sheet(); const hit = (it) => S.sel.ranges.some((g) => it.r >= g.r1 && it.r <= g.r2 && it.c >= g.c1 && it.c <= g.c2);
  if (!sh.sparklines.some((x) => x.items.some(hit))) { toast('Δεν υπάρχουν γραφήματα σε κελιά στην επιλογή.'); return; }
  S.doc.part('Απαλοιφή γραφημάτων σε κελιά', S.si, 'sparklines', () => { sh.sparklines = sh.sparklines.map((x) => ({ ...x, items: x.items.filter((it) => !hit(it)) })).filter((x) => x.items.length); }, snapSel());
  render();
}
const cache = new Map(); let cver = -1;
onPaneDraw(({ ctx, z, rectIn, sheet: sh }) => {
  if (!sh.sparklines?.length) return;
  for (const grp of sh.sparklines) for (const it of grp.items) {
    const rc = rectIn(it.r, it.c, it.r, it.c); if (!rc || rc.w < 6 || rc.h < 6) continue;
    const vals = readRef(S.wb, it.data).vals.map((v) => (typeof v === 'number' ? v : null)); const nums = vals.filter((v) => v != null); if (!nums.length) continue;
    const pad = 2 * z; const x0 = rc.x + pad; const y0 = rc.y + pad; const w = rc.w - 2 * pad; const h = rc.h - 2 * pad - 1;
    let lo = Math.min(...nums); let hi = Math.max(...nums); if (grp.type !== 'line') { lo = Math.min(0, lo); hi = Math.max(0, hi); } if (lo === hi) { lo -= 1; hi += 1; }
    const Y = (v) => y0 + h - ((v - lo) / (hi - lo)) * h; const n = vals.length; const hiI = vals.indexOf(Math.max(...nums)); const loI = vals.indexOf(Math.min(...nums));
    ctx.save(); ctx.beginPath(); ctx.rect(rc.x, rc.y, rc.w, rc.h); ctx.clip();
    if (grp.type === 'line') {
      ctx.strokeStyle = grp.color || '#376092'; ctx.lineWidth = Math.max(1, 1.25 * z); ctx.beginPath(); let st = false;
      vals.forEach((v, i) => { if (v == null) { st = false; return; } const x = x0 + (n > 1 ? (i / (n - 1)) * w : w / 2); if (st) ctx.lineTo(x, Y(v)); else { ctx.moveTo(x, Y(v)); st = true; } }); ctx.stroke();
      const dot = (i, col) => { const v = vals[i]; if (v == null) return; ctx.fillStyle = col; ctx.beginPath(); ctx.arc(x0 + (n > 1 ? (i / (n - 1)) * w : w / 2), Y(v), Math.max(1.5, 2 * z), 0, Math.PI * 2); ctx.fill(); };
      if (grp.markers) vals.forEach((v, i) => dot(i, grp.color || '#376092'));
      if (grp.high) dot(hiI, '#2e9e44'); if (grp.low) dot(loI, grp.negColor || '#d00000');
    } else {
      const bw = w / n; const zeroY = grp.type === 'stacked' ? y0 + h / 2 : Y(0);
      vals.forEach((v, i) => { if (v == null || (grp.type === 'stacked' && v === 0)) return; const x = x0 + i * bw + bw * 0.12; const bwi = Math.max(1, bw * 0.76); let col = v < 0 ? grp.negColor || '#d00000' : grp.color || '#4472c4'; if (grp.high && i === hiI) col = '#2e9e44'; if (grp.low && i === loI && v >= 0) col = grp.negColor || '#d00000';
        ctx.fillStyle = col; if (grp.type === 'stacked') { const hh = h / 2 - 1; ctx.fillRect(x, v > 0 ? zeroY - hh : zeroY + 1, bwi, hh); } else { const y = Y(v); ctx.fillRect(x, Math.min(y, zeroY), bwi, Math.max(1, Math.abs(zeroY - y))); } });
    }
    ctx.restore();
  }
  void cache; void cver;
}, { print: true });
Object.assign(commands, { sparkLine: () => sparklineDialog('line'), sparkColumn: () => sparklineDialog('column'), sparkWinLoss: () => sparklineDialog('stacked'), sparkClear: clearSparklines });
