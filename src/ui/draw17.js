// Σχεδίαση/μελάνι: καρτέλα «Σχέδιο» με στυλό, μολύβι, μαρκαδόρο, χρώμα και πάχος· καμβάς σχεδίασης (επεξεργάσιμο αντικείμενο με
// πινελιές) με γόμα πινελιάς/σημείου, λάσο, χάρακα, σχήματα και συνδέσεις (ευθείες/γωνιακές/καμπύλες), φόντο, επανάληψη μελανιού,
// μελάνι σε σχήμα· αυτόματη χρήση γραφίδας (πίεση)· απόκρυψη/εκτύπωση μελανιού· εικόνες TIFF/ICO· «Επεξεργασία συνδέσεων».
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, selectTab, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { svgToDataUrl } from '../graphics/svg.js';
import * as P from '../core/platform.js';

const PENS = { pen: { name: 'Στυλό', w: 2, alpha: 1 }, pencil: { name: 'Μολύβι', w: 1.5, alpha: 0.8, texture: true }, highlighter: { name: 'Μαρκαδόρος', w: 14, alpha: 0.35, cap: 'square' } };
const pen = () => ({ tool: store.get('ink.tool', 'pen'), color: store.get('ink.color', '#1f1f1f'), width: store.get('ink.width', 2) });

/* ---------- απόδοση σε SVG ---------- */
function smooth(pts) {
  if (pts.length < 3) return pts.length ? `M${pts[0][0]} ${pts[0][1]}` + pts.slice(1).map((p) => ` L${p[0]} ${p[1]}`).join('') + (pts.length === 1 ? ` L${pts[0][0] + 0.1} ${pts[0][1]}` : '') : '';
  let d = `M${pts[0][0].toFixed(1)} ${pts[0][1].toFixed(1)}`;
  for (let i = 1; i < pts.length - 1; i++) { const mx = (pts[i][0] + pts[i + 1][0]) / 2; const my = (pts[i][1] + pts[i + 1][1]) / 2; d += ` Q${pts[i][0].toFixed(1)} ${pts[i][1].toFixed(1)} ${mx.toFixed(1)} ${my.toFixed(1)}`; }
  const l = pts[pts.length - 1]; return d + ` L${l[0].toFixed(1)} ${l[1].toFixed(1)}`;
}
function shapeEl(s) {
  const st = `fill="${s.fill || 'none'}" stroke="${s.color}" stroke-width="${s.width}"`;
  if (s.kind === 'rect') return `<rect x="${Math.min(s.x1, s.x2)}" y="${Math.min(s.y1, s.y2)}" width="${Math.abs(s.x2 - s.x1)}" height="${Math.abs(s.y2 - s.y1)}" rx="3" ${st}/>`;
  if (s.kind === 'ellipse') return `<ellipse cx="${(s.x1 + s.x2) / 2}" cy="${(s.y1 + s.y2) / 2}" rx="${Math.abs(s.x2 - s.x1) / 2}" ry="${Math.abs(s.y2 - s.y1) / 2}" ${st}/>`;
  if (s.kind === 'triangle') return `<path d="M${(s.x1 + s.x2) / 2} ${s.y1} L${s.x2} ${s.y2} L${s.x1} ${s.y2} Z" ${st}/>`;
  return '';
}
function center(s) { return [(s.x1 + s.x2) / 2, (s.y1 + s.y2) / 2]; }
function edgePoint(s, tx, ty) { const [cx, cy] = center(s); const w = Math.abs(s.x2 - s.x1) / 2 || 1; const h = Math.abs(s.y2 - s.y1) / 2 || 1; const dx = tx - cx; const dy = ty - cy; const k = s.kind === 'ellipse' ? 1 / Math.sqrt((dx * dx) / (w * w) + (dy * dy) / (h * h) || 1) : Math.min(w / Math.abs(dx || 1e-6), h / Math.abs(dy || 1e-6)); return [cx + dx * k, cy + dy * k]; }
function connectorPath(c, items) {
  const a = items.find((x) => x.id === c.from); const b = items.find((x) => x.id === c.to); if (!a || !b) return '';
  const [bx, by] = center(b); const [ax, ay] = center(a); const p1 = edgePoint(a, bx, by); const p2 = edgePoint(b, ax, ay);
  const d = c.style === 'elbow' ? `M${p1[0]} ${p1[1]} L${(p1[0] + p2[0]) / 2} ${p1[1]} L${(p1[0] + p2[0]) / 2} ${p2[1]} L${p2[0]} ${p2[1]}` : c.style === 'curve' ? `M${p1[0]} ${p1[1]} C${(p1[0] + p2[0]) / 2} ${p1[1]} ${(p1[0] + p2[0]) / 2} ${p2[1]} ${p2[0]} ${p2[1]}` : `M${p1[0]} ${p1[1]} L${p2[0]} ${p2[1]}`;
  return `<path d="${d}" fill="none" stroke="${c.color}" stroke-width="${c.width}" marker-end="url(#arr)"/>`;
}
export function inkSvg(ink, upTo = Infinity) {
  const items = ink.items || []; let n = 0; let body = '';
  for (const it of items) {
    if (n++ >= upTo) break;
    if (it.t === 'stroke') { const P0 = PENS[it.tool] || PENS.pen; body += `<path d="${smooth(it.pts)}" fill="none" stroke="${it.color}" stroke-width="${it.width}" stroke-linecap="${P0.cap || 'round'}" stroke-linejoin="round" opacity="${P0.alpha}"${P0.texture ? ' filter="url(#pencil)"' : ''}/>`; }
    else if (it.t === 'shape') body += shapeEl(it);
    else if (it.t === 'conn') body += connectorPath(it, items);
    else if (it.t === 'text') body += `<text x="${it.x}" y="${it.y}" font-size="${it.size || 16}" fill="${it.color}" font-family="Segoe UI, sans-serif">${escHtml(it.text)}</text>`;
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${ink.w}" height="${ink.h}" viewBox="0 0 ${ink.w} ${ink.h}"><defs><filter id="pencil"><feTurbulence baseFrequency="0.9" numOctaves="1" result="n"/><feDisplacementMap in="SourceGraphic" in2="n" scale="1.2"/></filter><marker id="arr" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0 0 L10 5 L0 10 z" fill="context-stroke"/></marker></defs>${ink.bg ? `<rect width="100%" height="100%" fill="${ink.bg}"/>` : ''}${body}</svg>`;
}

/* ---------- μελάνι σε σχήμα ---------- */
function recognize(st) {
  const p = st.pts; if (p.length < 6) return null;
  const xs = p.map((q) => q[0]); const ys = p.map((q) => q[1]); const x1 = Math.min(...xs); const x2 = Math.max(...xs); const y1 = Math.min(...ys); const y2 = Math.max(...ys);
  const w = x2 - x1; const h = y2 - y1; const diag = Math.hypot(w, h); const closed = Math.hypot(p[0][0] - p[p.length - 1][0], p[0][1] - p[p.length - 1][1]) < diag * 0.25;
  let len = 0; for (let i = 1; i < p.length; i++) len += Math.hypot(p[i][0] - p[i - 1][0], p[i][1] - p[i - 1][1]);
  if (!closed) { const straight = Math.hypot(p[0][0] - p[p.length - 1][0], p[0][1] - p[p.length - 1][1]); if (straight / len > 0.9) return { t: 'stroke', tool: 'pen', color: st.color, width: st.width, pts: [p[0], p[p.length - 1]] }; return null; }
  // απόσταση από το περίγραμμα του ορθογωνίου vs έλλειψης
  const cx = (x1 + x2) / 2; const cy = (y1 + y2) / 2; let er = 0; let rr = 0; let corners = 0;
  for (const [x, y] of p) { const e = Math.abs(Math.hypot((x - cx) / (w / 2 || 1), (y - cy) / (h / 2 || 1)) - 1); er += e; rr += Math.min(Math.abs(x - x1), Math.abs(x - x2), Math.abs(y - y1), Math.abs(y - y2)) / (Math.min(w, h) || 1); }
  for (const [x, y] of p) if ((Math.abs(x - x1) < w * 0.12 || Math.abs(x - x2) < w * 0.12) && (Math.abs(y - y1) < h * 0.12 || Math.abs(y - y2) < h * 0.12)) corners++;
  er /= p.length; rr /= p.length;
  const topMid = p.some(([x, y]) => Math.abs(x - cx) < w * 0.15 && Math.abs(y - y1) < h * 0.1);
  const base = { t: 'shape', color: st.color, width: Math.max(1.5, st.width), x1, y1, x2, y2, id: 's' + Math.random().toString(36).slice(2, 7) };
  if (topMid && corners < p.length * 0.15 && er > 0.12) return { ...base, kind: 'triangle' };
  return er < rr * 1.3 || corners < 3 ? { ...base, kind: 'ellipse' } : { ...base, kind: 'rect' };
}

/* ---------- επεξεργαστής καμβά ---------- */
async function inkEditor(pos = null) {
  closeMenus();
  const n = pos != null ? editor.state.doc.nodeAt(pos) : null;
  const ink = JSON.parse(JSON.stringify(n?.attrs.ink || { w: 640, h: 360, bg: '', items: [] }));
  const undoStack = []; const redoStack = [];
  const r = await dialog(n ? 'Επεξεργασία σχεδίου' : 'Νέος καμβάς σχεδίασης', `<div class="ink-tools">
      ${Object.entries(PENS).map(([k, v]) => `<button type="button" class="pill sm" data-ink-tool="${k}">${v.name}</button>`).join('')}
      <button type="button" class="pill sm" data-ink-tool="eraser" title="Σβήνει ολόκληρη πινελιά">Γόμα πινελιάς</button><button type="button" class="pill sm" data-ink-tool="pointEraser" title="Σβήνει μέρος πινελιάς">Γόμα σημείου</button>
      <button type="button" class="pill sm" data-ink-tool="lasso">Λάσο</button><button type="button" class="pill sm" data-ink-tool="ruler" title="Ευθείες γραμμές (Shift: γωνίες ανά 15°)">Χάρακας</button>
      <select id="inkShape" class="select" title="Σχήματα και συνδέσεις"><option value="">Σχήμα…</option><option value="rect">Ορθογώνιο</option><option value="ellipse">Έλλειψη</option><option value="triangle">Τρίγωνο</option><option value="conn:line">Σύνδεση ευθεία</option><option value="conn:elbow">Σύνδεση γωνιακή</option><option value="conn:curve">Σύνδεση καμπύλη</option><option value="text">Κείμενο</option></select>
      <input type="color" id="inkColor" value="${pen().color}"><select id="inkW" class="select">${[0.75, 1, 1.5, 2, 3, 4, 6, 8, 12, 16].map((w) => `<option ${w === pen().width ? 'selected' : ''}>${w}</option>`).join('')}</select>
      <button type="button" class="pill sm" id="inkUndo" title="Αναίρεση">↶</button><button type="button" class="pill sm" id="inkRedo" title="Επανάληψη">↷</button>
      <button type="button" class="pill sm" id="inkToShape" title="Μετατρέπει τις πινελιές σε σχήματα">Μελάνι σε σχήμα</button><button type="button" class="pill sm" id="inkReplay">Επανάληψη μελανιού</button>
      <label class="small">Φόντο <input type="color" id="inkBg" value="${ink.bg || '#ffffff'}"></label><label class="tg small"><input type="checkbox" id="inkBgOn" ${ink.bg ? 'checked' : ''}> </label>
      <label class="small">Μέγεθος <input type="number" id="inkWw" value="${ink.w}" style="width:60px">×<input type="number" id="inkHh" value="${ink.h}" style="width:60px"></label>
    </div><div class="ink-stage"><div id="inkSvg"></div><canvas id="inkCv"></canvas></div><p class="muted small">Με γραφίδα το πάχος ακολουθεί την πίεση. Σύνδεση: σύρε από ένα σχήμα σε άλλο.</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: n ? 'OK' : 'Εισαγωγή', value: 'ok', primary: true }], (d) => {
    let tool = store.get('ink.tool', 'pen'); const cv = d.querySelector('#inkCv'); const x = cv.getContext('2d');
    const g = (id) => d.querySelector('#' + id);
    const size = () => { cv.width = ink.w; cv.height = ink.h; cv.style.width = ink.w + 'px'; cv.style.height = ink.h + 'px'; };
    const render = (upTo) => { g('inkSvg').innerHTML = inkSvg(ink, upTo); x.clearRect(0, 0, cv.width, cv.height); if (sel.length) { x.save(); x.setLineDash([4, 3]); x.strokeStyle = '#1b5cb8'; const b = bbox(sel.map((i) => ink.items[i])); x.strokeRect(b.x1 - 4, b.y1 - 4, b.x2 - b.x1 + 8, b.y2 - b.y1 + 8); x.restore(); } };
    const snap = () => { undoStack.push(JSON.stringify(ink.items)); redoStack.length = 0; if (undoStack.length > 80) undoStack.shift(); };
    const setTool = (t) => { tool = t; store.set('ink.tool', ['pen', 'pencil', 'highlighter'].includes(t) ? t : store.get('ink.tool', 'pen')); d.querySelectorAll('[data-ink-tool]').forEach((b) => b.classList.toggle('primary', b.dataset.inkTool === t)); g('inkShape').value = ''; sel = []; render(); };
    let sel = []; let cur = null; let dragSel = null;
    const pt = (e) => { const rc = cv.getBoundingClientRect(); return [((e.clientX - rc.left) * ink.w) / rc.width, ((e.clientY - rc.top) * ink.h) / rc.height]; };
    const bbox = (its) => { const pts = its.flatMap((i) => (i.t === 'stroke' ? i.pts : i.t === 'shape' ? [[i.x1, i.y1], [i.x2, i.y2]] : i.t === 'text' ? [[i.x, i.y - (i.size || 16)], [i.x + i.text.length * (i.size || 16) * 0.55, i.y]] : [])); if (!pts.length) return { x1: 0, y1: 0, x2: 0, y2: 0 }; return { x1: Math.min(...pts.map((p) => p[0])), y1: Math.min(...pts.map((p) => p[1])), x2: Math.max(...pts.map((p) => p[0])), y2: Math.max(...pts.map((p) => p[1])) }; };
    const hitShape = ([px, py]) => [...ink.items].reverse().find((i) => i.t === 'shape' && px >= Math.min(i.x1, i.x2) - 4 && px <= Math.max(i.x1, i.x2) + 4 && py >= Math.min(i.y1, i.y2) - 4 && py <= Math.max(i.y1, i.y2) + 4);
    const near = (it, [px, py], rad) => (it.t === 'stroke' ? it.pts.some((q) => Math.hypot(q[0] - px, q[1] - py) < rad) : it.t === 'shape' || it.t === 'text' ? (() => { const b = bbox([it]); return px >= b.x1 - rad && px <= b.x2 + rad && py >= b.y1 - rad && py <= b.y2 + rad; })() : false);
    cv.addEventListener('pointerdown', (e) => {
      cv.setPointerCapture(e.pointerId); const p0 = pt(e); const shapeSel = g('inkShape').value; const color = g('inkColor').value; const width = +g('inkW').value;
      if (sel.length && tool === 'lasso') { const b = bbox(sel.map((i) => ink.items[i])); if (p0[0] >= b.x1 - 6 && p0[0] <= b.x2 + 6 && p0[1] >= b.y1 - 6 && p0[1] <= b.y2 + 6) { snap(); dragSel = { p0, orig: JSON.stringify(sel.map((i) => ink.items[i])) }; return; } }
      if (shapeSel === 'text') { const t = prompt('Κείμενο:'); if (t) { snap(); ink.items.push({ t: 'text', x: p0[0], y: p0[1], text: t, color, size: Math.max(12, width * 6) }); render(); } return; }
      if (shapeSel.startsWith('conn:')) { const a = hitShape(p0); if (!a) return toast('Ξεκίνα τη σύνδεση πάνω σε σχήμα.'); cur = { t: 'connDraft', from: a.id, style: shapeSel.slice(5), color, width, p0 }; return; }
      if (shapeSel) { snap(); cur = { t: 'shape', kind: shapeSel, color, width, x1: p0[0], y1: p0[1], x2: p0[0], y2: p0[1], id: 's' + Math.random().toString(36).slice(2, 7) }; ink.items.push(cur); return; }
      if (tool === 'eraser' || tool === 'pointEraser') { snap(); cur = { t: 'erase' }; return; }
      if (tool === 'lasso') { cur = { t: 'lasso', pts: [p0] }; sel = []; return; }
      snap();
      const pw = e.pointerType === 'pen' && e.pressure ? width * (0.4 + e.pressure * 1.2) : width;
      cur = { t: 'stroke', tool: tool === 'ruler' ? 'pen' : tool, color, width: tool === 'highlighter' ? Math.max(width, 10) : pw, pts: [p0], ruler: tool === 'ruler' };
      ink.items.push(cur);
    });
    cv.addEventListener('pointermove', (e) => {
      if (!cur && !dragSel) return; const p = pt(e);
      if (dragSel) { const dx = p[0] - dragSel.p0[0]; const dy = p[1] - dragSel.p0[1]; const orig = JSON.parse(dragSel.orig); sel.forEach((i, k) => { const o = orig[k]; const it = ink.items[i]; if (it.t === 'stroke') it.pts = o.pts.map((q) => [q[0] + dx, q[1] + dy]); if (it.t === 'shape') Object.assign(it, { x1: o.x1 + dx, x2: o.x2 + dx, y1: o.y1 + dy, y2: o.y2 + dy }); if (it.t === 'text') Object.assign(it, { x: o.x + dx, y: o.y + dy }); }); render(); return; }
      if (cur.t === 'stroke') { if (cur.ruler) { let [ex, ey] = p; if (e.shiftKey) { const a = Math.round(Math.atan2(ey - cur.pts[0][1], ex - cur.pts[0][0]) / (Math.PI / 12)) * (Math.PI / 12); const L = Math.hypot(ex - cur.pts[0][0], ey - cur.pts[0][1]); ex = cur.pts[0][0] + L * Math.cos(a); ey = cur.pts[0][1] + L * Math.sin(a); } cur.pts = [cur.pts[0], [ex, ey]]; } else cur.pts.push(p); render(); }
      else if (cur.t === 'shape') { cur.x2 = p[0]; cur.y2 = p[1]; if (e.shiftKey) { const s = Math.max(Math.abs(cur.x2 - cur.x1), Math.abs(cur.y2 - cur.y1)); cur.x2 = cur.x1 + Math.sign(cur.x2 - cur.x1 || 1) * s; cur.y2 = cur.y1 + Math.sign(cur.y2 - cur.y1 || 1) * s; } render(); }
      else if (cur.t === 'erase') {
        const rad = Math.max(6, +g('inkW').value * 2);
        if (tool === 'eraser') { const before = ink.items.length; ink.items = ink.items.filter((it) => !near(it, p, rad) || it.t === 'conn'); if (ink.items.length !== before) { const ids = new Set(ink.items.filter((i) => i.t === 'shape').map((i) => i.id)); ink.items = ink.items.filter((i) => i.t !== 'conn' || (ids.has(i.from) && ids.has(i.to))); render(); } }
        else { const out = []; for (const it of ink.items) { if (it.t !== 'stroke') { out.push(it); continue; } let seg = []; for (const q of it.pts) { if (Math.hypot(q[0] - p[0], q[1] - p[1]) < rad) { if (seg.length > 1) out.push({ ...it, pts: seg }); seg = []; } else seg.push(q); } if (seg.length > 1) out.push({ ...it, pts: seg }); } ink.items = out; render(); }
      } else if (cur.t === 'lasso') { cur.pts.push(p); render(); x.save(); x.setLineDash([4, 3]); x.strokeStyle = '#1b5cb8'; x.beginPath(); cur.pts.forEach((q, i) => (i ? x.lineTo(q[0], q[1]) : x.moveTo(q[0], q[1]))); x.stroke(); x.restore(); }
      else if (cur.t === 'connDraft') { render(); x.save(); x.strokeStyle = cur.color; x.setLineDash([5, 4]); x.beginPath(); x.moveTo(cur.p0[0], cur.p0[1]); x.lineTo(p[0], p[1]); x.stroke(); x.restore(); }
    });
    cv.addEventListener('pointerup', (e) => {
      const p = pt(e);
      if (dragSel) { dragSel = null; return; }
      if (cur?.t === 'lasso') { const poly = cur.pts; const inside = ([px, py]) => { let c = false; for (let i = 0, j = poly.length - 1; i < poly.length; j = i++) { const [xi, yi] = poly[i]; const [xj, yj] = poly[j]; if ((yi > py) !== (yj > py) && px < ((xj - xi) * (py - yi)) / (yj - yi || 1e-6) + xi) c = !c; } return c; }; sel = ink.items.map((it, i) => [it, i]).filter(([it]) => (it.t === 'stroke' ? it.pts.filter(inside).length > it.pts.length / 2 : it.t === 'shape' ? inside(center(it)) : it.t === 'text' ? inside([it.x, it.y]) : false)).map(([, i]) => i); render(); }
      if (cur?.t === 'connDraft') { const b = hitShape(p); if (b && b.id !== cur.from) { snap(); ink.items.push({ t: 'conn', from: cur.from, to: b.id, style: cur.style, color: cur.color, width: cur.width }); } render(); }
      if (cur?.t === 'shape' && Math.abs(cur.x2 - cur.x1) < 3 && Math.abs(cur.y2 - cur.y1) < 3) { ink.items.pop(); undoStack.pop(); render(); }
      cur = null;
    });
    d.addEventListener('keydown', (e) => { if ((e.key === 'Delete' || e.key === 'Backspace') && sel.length && e.target.tagName !== 'INPUT') { e.preventDefault(); snap(); ink.items = ink.items.filter((_, i) => !sel.includes(i)); sel = []; render(); } if (e.ctrlKey && e.key === 'z') { e.preventDefault(); g('inkUndo').click(); } });
    d.querySelectorAll('[data-ink-tool]').forEach((b) => b.addEventListener('click', () => setTool(b.dataset.inkTool)));
    g('inkShape').addEventListener('change', () => { d.querySelectorAll('[data-ink-tool]').forEach((b) => b.classList.remove('primary')); });
    g('inkColor').addEventListener('input', (e) => { store.set('ink.color', e.target.value); if (sel.length) { sel.forEach((i) => { ink.items[i].color = e.target.value; }); render(); } });
    g('inkW').addEventListener('change', (e) => store.set('ink.width', +e.target.value));
    g('inkUndo').onclick = () => { if (!undoStack.length) return; redoStack.push(JSON.stringify(ink.items)); ink.items = JSON.parse(undoStack.pop()); sel = []; render(); };
    g('inkRedo').onclick = () => { if (!redoStack.length) return; undoStack.push(JSON.stringify(ink.items)); ink.items = JSON.parse(redoStack.pop()); render(); };
    g('inkToShape').onclick = () => { snap(); const targets = sel.length ? sel : ink.items.map((_, i) => i); let k = 0; ink.items = ink.items.map((it, i) => { if (!targets.includes(i) || it.t !== 'stroke') return it; const s = recognize(it); if (s) { k++; return s; } return it; }); sel = []; render(); toast(k ? `Μετατράπηκαν ${k} πινελιές σε σχήματα.` : 'Δεν αναγνωρίστηκαν σχήματα.'); };
    g('inkReplay').onclick = () => { let i = 0; const total = ink.items.length; const step = () => { render(i); if (i++ < total) setTimeout(step, Math.max(60, 1200 / Math.max(total, 1))); else render(); }; step(); };
    const bgUpd = () => { ink.bg = g('inkBgOn').checked ? g('inkBg').value : ''; render(); }; g('inkBg').addEventListener('input', () => { g('inkBgOn').checked = true; bgUpd(); }); g('inkBgOn').addEventListener('change', bgUpd);
    const resz = () => { ink.w = Math.max(80, Math.min(1600, +g('inkWw').value || 640)); ink.h = Math.max(60, Math.min(1600, +g('inkHh').value || 360)); size(); render(); }; g('inkWw').addEventListener('change', resz); g('inkHh').addEventListener('change', resz);
    size(); setTool(tool); d._ink = ink;
  });
  if (r !== 'ok') return;
  const out = $('#dlg')._ink; if (!out.items.length && !n) return;
  const src = svgToDataUrl(inkSvg(out));
  if (n) editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, src, ink: out, origSrc: null, fx: null }));
  else editor.chain().focus().insertContent({ type: 'image', attrs: { src, width: Math.min(out.w, 640), ink: out, alt: 'Σχέδιο' } }).run();
  setDirty(true);
}

/* ---------- εικόνες TIFF/ICO ---------- */
async function convertTiff(src) {
  const UTIF = (await import('utif')).default || (await import('utif'));
  const bin = atob(src.split(',')[1]); const buf = Uint8Array.from(bin, (c) => c.charCodeAt(0)).buffer;
  const ifds = UTIF.decode(buf); UTIF.decodeImage(buf, ifds[0]); const rgba = UTIF.toRGBA8(ifds[0]);
  const cv = document.createElement('canvas'); cv.width = ifds[0].width; cv.height = ifds[0].height; cv.getContext('2d').putImageData(new ImageData(new Uint8ClampedArray(rgba.buffer), cv.width, cv.height), 0, 0);
  return cv.toDataURL('image/png');
}
async function fixImageFormats() {
  const list = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'image' && /^data:image\/(tiff|tif|x-tiff)/i.test(n.attrs.src || '')) list.push({ n, pos }); return true; });
  for (const { n, pos } of list.reverse()) { try { const src = await convertTiff(n.attrs.src); const cur = editor.state.doc.nodeAt(pos); if (cur?.attrs.src === n.attrs.src) editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...cur.attrs, src }).setMeta('addToHistory', false)); } catch (e) { console.warn('tiff', e); } }
  const bad = []; editor.state.doc.descendants((n) => { if (n.type.name === 'image' && /^data:image\/(x-emf|emf|x-wmf|wmf|heic|heif)/i.test(n.attrs.src || '')) bad.push(n); return true; });
  if (bad.length && !fixImageFormats.warned) { fixImageFormats.warned = true; toast(`${bad.length} εικόνες σε μορφή EMF/WMF/HEIC δεν μπορούν να εμφανιστούν. Μετάτρεψέ τες σε PNG/JPEG.`); }
}

/* ---------- Επεξεργασία συνδέσεων ---------- */
function links() {
  const out = [];
  editor.state.doc.descendants((n, pos) => {
    if (n.type.name === 'image' && n.attrs.linkPath) out.push({ pos, kind: 'Εικόνα', path: n.attrs.linkPath, attr: 'linkPath' });
    if (n.type.name === 'fileObject' && n.attrs.linked && n.attrs.path) out.push({ pos, kind: 'Αντικείμενο', path: n.attrs.path, attr: 'path' });
    if (n.type.name === 'docField' && /^\s*(INCLUDETEXT|INCLUDEPICTURE)\s+"?([^"\s]+)/i.test(n.attrs.code || '')) out.push({ pos, kind: 'Πεδίο', path: (n.attrs.code.match(/^\s*\w+\s+"?([^"\s]+)/) || [])[1], field: true });
    return true;
  });
  return out;
}
async function updateLink(l) {
  const n = editor.state.doc.nodeAt(l.pos); if (!n) return false;
  if (l.field) { commands.updateFields?.(); return true; }
  const f = await P.readPath(l.path); const data = await new Promise((res) => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(new Blob([f.data])); });
  editor.view.dispatch(editor.state.tr.setNodeMarkup(l.pos, undefined, { ...n.attrs, ...(n.type.name === 'image' ? { src: data } : { data }) })); return true;
}
async function linksDialog() {
  closeMenus(); const list = links(); const auto = !!state.page.autoLinks;
  const r = await dialog('Επεξεργασία συνδέσεων σε αρχεία', `${list.length ? `<table class="src lk-table"><thead><tr><th></th><th>Πηγή</th><th>Τύπος</th></tr></thead><tbody>${list.map((l, i) => `<tr><td><input type="checkbox" data-lk="${i}"></td><td title="${escHtml(l.path)}">${escHtml(P.baseName(l.path))}<br><span class="muted small">${escHtml(l.path)}</span></td><td>${l.kind}</td></tr>`).join('')}</tbody></table>` : '<p class="muted">Το έγγραφο δεν έχει συνδέσεις σε αρχεία.</p>'}
    <div class="ms-row"><button type="button" class="pill sm" id="lkUpd">Άμεση ενημέρωση</button><button type="button" class="pill sm" id="lkOpen">Άνοιγμα πηγής</button><button type="button" class="pill sm" id="lkChange">Αλλαγή πηγής…</button><button type="button" class="pill sm" id="lkBreak">Διακοπή σύνδεσης</button></div>
    <label class="tg"><input type="checkbox" id="lkAuto" ${auto ? 'checked' : ''}> Αυτόματη ενημέρωση κατά το άνοιγμα του εγγράφου</label>`,
  [{ label: 'OK', value: 'ok', primary: true }], (d) => {
    const chosen = () => [...d.querySelectorAll('[data-lk]:checked')].map((c) => list[+c.dataset.lk]);
    d.querySelector('#lkUpd').onclick = async () => { let k = 0; for (const l of chosen()) { try { if (await updateLink(l)) k++; } catch { toast(`Δεν βρέθηκε: ${escHtml(l.path)}`, null, true); } } if (k) toast(`Ενημερώθηκαν ${k} συνδέσεις.`); };
    d.querySelector('#lkOpen').onclick = () => { const l = chosen()[0]; if (l) P.openUrl(l.path); };
    d.querySelector('#lkChange').onclick = async () => { const l = chosen()[0]; if (!l || l.field) return; const f = await P.openFile(); if (!f?.path) return; const n = editor.state.doc.nodeAt(l.pos); editor.view.dispatch(editor.state.tr.setNodeMarkup(l.pos, undefined, { ...n.attrs, [l.attr]: f.path })); l.path = f.path; await updateLink(l).catch(() => {}); d.close('ok'); linksDialog(); };
    d.querySelector('#lkBreak').onclick = () => { const ls = chosen().filter((l) => !l.field).sort((a, b) => b.pos - a.pos); for (const l of ls) { const n = editor.state.doc.nodeAt(l.pos); editor.view.dispatch(editor.state.tr.setNodeMarkup(l.pos, undefined, { ...n.attrs, [l.attr]: n.type.name === 'fileObject' ? n.attrs.path : null, ...(n.type.name === 'fileObject' ? { linked: false } : {}) })); } if (ls.length) { toast(`Διακόπηκαν ${ls.length} συνδέσεις (το περιεχόμενο έμεινε ενσωματωμένο).`); d.close('ok'); } };
    d.querySelector('#lkAuto').onchange = (e) => { state.page.autoLinks = e.target.checked; setDirty(true); };
  });
  void r;
}

function drawRibbon() {
  $('[data-tab="design"]').insertAdjacentHTML('beforebegin', '<button class="tab" data-tab="draw" id="drawTab">Σχέδιο</button>');
  $('#drawTab').addEventListener('click', () => { selectTab('draw'); setTimeout(() => commands.fitRibbon?.(), 0); });
  const pens = [['pen', '#1f1f1f', 2], ['pen', '#c00000', 2], ['pen', '#1b5cb8', 2], ['pencil', '#444444', 1.5], ['highlighter', '#ffeb3b', 14], ['highlighter', '#7fffd4', 14]];
  $('[data-panel="design"]').insertAdjacentHTML('beforebegin', `<div class="panel" data-panel="draw">
    <div class="group"><div class="row"><button class="btn big" data-cmd="inkCanvas"><i data-lucide="pencil-line"></i><span>Καμβάς σχεδίασης</span></button></div><label>Εργαλεία</label></div>
    <div class="group"><div class="row">${pens.map(([t, c, w], i) => `<button class="btn ink-pen" data-pen="${i}" title="${PENS[t].name} ${w} pt"><svg viewBox="0 0 24 24" width="26" height="26"><path d="M4 20 L16 8 L20 12 L8 24 Z" fill="${c}" opacity="${PENS[t].alpha}"/><path d="M16 8 L19 5 L23 9 L20 12 Z" fill="#999"/></svg></button>`).join('')}
      <div class="col"><input type="color" id="drawColor" value="${pen().color}" title="Χρώμα"><select id="drawWidth" class="select" title="Πάχος">${[0.75, 1, 1.5, 2, 3, 4, 6, 8, 12, 16].map((w) => `<option ${w === pen().width ? 'selected' : ''}>${w}</option>`).join('')}</select></div></div><label>Στυλό</label></div>
    <div class="group"><div class="row"><div class="col"><label class="tg small"><input type="checkbox" id="drawHide"> Απόκρυψη μελανιού</label><label class="tg small"><input type="checkbox" id="drawPrint" checked> Εκτύπωση μελανιού</label><label class="tg small"><input type="checkbox" id="drawPenAuto" checked> Σχεδίαση με γραφίδα αυτόματα</label></div></div><label>Μελάνι</label></div>
    <div class="group"><div class="row"><button class="btn big" data-cmd="linksDialog"><i data-lucide="link"></i><span>Συνδέσεις σε αρχεία</span></button></div><label>Συνδέσεις</label></div></div>`);
  $$('[data-pen]').forEach((b) => b.addEventListener('click', () => { const [t, c, w] = pens[+b.dataset.pen]; store.set('ink.tool', t); store.set('ink.color', c); store.set('ink.width', w); $('#drawColor').value = c; $('#drawWidth').value = String(w); $$('[data-pen]').forEach((x) => x.classList.toggle('on', x === b)); if (window.__grafidaPageInk) window.__grafidaPageInk.setMode(true, 'pen'); else inkEditor(); }));
  $('#drawColor').addEventListener('input', (e) => store.set('ink.color', e.target.value));
  $('#drawWidth').addEventListener('change', (e) => store.set('ink.width', +e.target.value));
  const hide = () => { document.body.classList.toggle('ink-hidden', $('#drawHide').checked); document.body.classList.toggle('ink-noprint', !$('#drawPrint').checked); store.set('ink.print', $('#drawPrint').checked); };
  $('#drawPrint').checked = store.get('ink.print', true); $('#drawPenAuto').checked = store.get('ink.penAuto', true); hide();
  $('#drawHide').addEventListener('change', hide); $('#drawPrint').addEventListener('change', hide); $('#drawPenAuto').addEventListener('change', (e) => store.set('ink.penAuto', e.target.checked));
  icons();
}

export function init() {
  drawRibbon();
  commands.inkCanvas = () => inkEditor(); commands.linksDialog = linksDialog;
  editor.view.dom.addEventListener('dblclick', (e) => { const img = e.target.closest('img'); if (!img) return; const pos = editor.view.posAtDOM(img.closest('[data-resize-container]') || img, 0); const n = editor.state.doc.nodeAt(pos); if (n?.attrs.ink) { e.preventDefault(); inkEditor(pos); } });
  // γραφίδα πάνω στο έγγραφο → άνοιγμα καμβά σχεδίασης
  editor.view.dom.addEventListener('pointerdown', (e) => { if (e.pointerType === 'pen' && store.get('ink.penAuto', true) && !e.target.closest('img')) { e.preventDefault(); if (window.__grafidaPageInk) window.__grafidaPageInk.setMode(true, 'pen'); else inkEditor(); } });
  editor.on('update', () => { clearTimeout(fixImageFormats.t); fixImageFormats.t = setTimeout(fixImageFormats, 300); });
  window.addEventListener('doc-opened', async () => { fixImageFormats(); if (state.page.autoLinks && P.isDesktop) { let k = 0; for (const l of links()) { try { if (await updateLink(l)) k++; } catch { /* */ } } if (k) toast(`Ενημερώθηκαν ${k} συνδέσεις σε αρχεία.`); } });
}
