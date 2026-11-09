// Σχήματα: ομαδοποίηση/κατάργηση ομαδοποίησης, επεξεργασία σημείων, συγχώνευση σχημάτων
// (ένωση, συνδυασμός, τμηματοποίηση, τομή, αφαίρεση) και περιστροφή 3D.
import { $, commands, escHtml } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast, toggleMenu } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { SHAPES, svgToDataUrl } from '../graphics/svg.js';
import { polysToD, sampleGeometry } from '../graphics/shapegeo.js';
import { shapeSvg2, EXTRA } from './picture10.js';

const VW = 200; const VH = 120;
const view = () => editor.view.dom;
const scale = () => view().getBoundingClientRect().width / (view().offsetWidth || 1) || 1;
const imgOf = (pos) => { const d = editor.view.nodeDOM(pos); return d?.tagName === 'IMG' ? d : d?.querySelector?.('img'); };

/** Θέση/μέγεθος αντικειμένου σε συντεταγμένες της προβολής (χωρίς ζουμ, χωρίς περιστροφή). */
function geom(pos) {
  const img = imgOf(pos); if (!img) return null; const r = img.getBoundingClientRect(); const v = view().getBoundingClientRect(); const s = scale();
  const w = img.offsetWidth || r.width / s; const h = img.offsetHeight || r.height / s;
  const cx = (r.left + r.width / 2 - v.left) / s; const cy = (r.top + r.height / 2 - v.top) / s;
  return { x: cx - w / 2, y: cy - h / 2, w, h };
}
function allObjects() { const out = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'image') out.push({ n, pos }); return true; }); return out; }
let nameSeq = 1;
const uniqName = (base) => { const used = new Set(allObjects().map((o) => o.n.attrs.objName)); let k; do k = `${base} ${nameSeq++}`; while (used.has(k)); return k; };
const label = (o, i) => o.n.attrs.objName || (o.n.attrs.shape ? 'Σχήμα' : o.n.attrs.group ? 'Ομάδα' : 'Εικόνα') + ' ' + (i + 1);

/** Αντικείμενα της επιλογής· αν είναι λιγότερα από δύο, ζητείται επιλογή από λίστα. */
async function pickObjects(title, filter = () => true, min = 2) {
  const { from, to } = editor.state.selection; const all = allObjects().filter(filter);
  let list = all.filter((o) => o.pos >= from && o.pos < Math.max(to, from + 1));
  if (list.length >= min) return list;
  if (all.length < min) { toast(`Χρειάζονται τουλάχιστον ${min} κατάλληλα αντικείμενα στο έγγραφο.`); return null; }
  const pre = new Set(list.map((o) => o.pos));
  const r = await dialog(title, `<p class="muted small">Επίλεξε τα αντικείμενα (με τη σειρά που εμφανίζονται στο έγγραφο).</p><div class="checks1" style="max-height:280px;overflow:auto">${all.map((o, i) => `<label class="tg"><input type="checkbox" data-op="${o.pos}" ${pre.has(o.pos) ? 'checked' : ''}> ${escHtml(label(o, i))}</label>`).join('')}</div>`,
    [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return null;
  list = all.filter((o) => document.querySelector(`#dlg [data-op="${o.pos}"]`)?.checked);
  if (list.length < min) { toast(`Επίλεξε τουλάχιστον ${min} αντικείμενα.`); return null; }
  return list;
}

/** Εισάγει αντικείμενα μπροστά από το κείμενο σε συγκεκριμένες θέσεις της προβολής. */
function insertFloating(items) {
  const v = view().getBoundingClientRect(); const s = scale();
  const anchors = items.map((it) => {
    const hit = editor.view.posAtCoords({ left: v.left + (view().offsetWidth / 2) * s, top: Math.min(v.bottom - 2, v.top + Math.max(0, it.y) * s) }) || { pos: 0 };
    const $p = editor.state.doc.resolve(Math.min(hit.pos, editor.state.doc.content.size)); return $p.depth ? $p.before(1) : 0;
  });
  const tr = editor.state.tr; const names = items.map((it) => it.attrs.objName || uniqName(it.attrs.shape ? 'Σχήμα' : it.attrs.group ? 'Ομάδα' : 'Εικόνα'));
  items.map((it, i) => i).sort((a, b) => anchors[b] - anchors[a]).forEach((i) => {
    const it = items[i]; const wrap = it.attrs.wrap === 'behind' ? 'behind' : 'front';
    tr.insert(anchors[i], editor.schema.nodes.image.create({ ...it.attrs, objName: names[i], wrap, posX: 0, posY: 0 }));
  });
  editor.view.dispatch(tr); setDirty(true);
  return new Promise((res) => requestAnimationFrame(() => {
    const tr2 = editor.state.tr; const s2 = scale(); const v2 = view().getBoundingClientRect();
    for (const o of allObjects()) {
      const i = names.indexOf(o.n.attrs.objName); if (i < 0) continue;
      const dom = editor.view.nodeDOM(o.pos); if (!dom) continue; const r = dom.getBoundingClientRect();
      tr2.setNodeMarkup(o.pos, undefined, { ...o.n.attrs, posX: Math.round(items[i].x - (r.left - v2.left) / s2), posY: Math.round(items[i].y - (r.top - v2.top) / s2) });
    }
    editor.view.dispatch(tr2.setMeta('addToHistory', false)); res(names);
  }));
}
function deleteObjects(list) { const tr = editor.state.tr; [...list].sort((a, b) => b.pos - a.pos).forEach((o) => tr.delete(o.pos, o.pos + o.n.nodeSize)); editor.view.dispatch(tr); }

/* ---------- Ομαδοποίηση ---------- */
const LAYOUT = ['wrap', 'posX', 'posY', 'align', 'z'];
async function group() {
  closeMenus();
  const list = await pickObjects('Ομαδοποίηση'); if (!list) return;
  const gs = list.map((o) => geom(o.pos)); if (gs.some((g) => !g)) return toast('Δεν βρέθηκε η θέση κάποιου αντικειμένου.');
  const x1 = Math.min(...gs.map((g) => g.x)); const y1 = Math.min(...gs.map((g) => g.y)); const x2 = Math.max(...gs.map((g) => g.x + g.w)); const y2 = Math.max(...gs.map((g) => g.y + g.h));
  const W = Math.ceil(x2 - x1); const H = Math.ceil(y2 - y1);
  const items = list.map((o, i) => { const a = { ...o.n.attrs }; for (const k of LAYOUT) delete a[k]; return { attrs: a, x: +(gs[i].x - x1).toFixed(1), y: +(gs[i].y - y1).toFixed(1), w: +gs[i].w.toFixed(1), h: +gs[i].h.toFixed(1) }; })
    .sort((a, b) => (a.attrs.z || 0) - (b.attrs.z || 0));
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">${items.map((it) => {
    const cx = it.x + it.w / 2; const cy = it.y + it.h / 2; const a = it.attrs; const tf = [];
    if (a.rotate) tf.push(`rotate(${a.rotate} ${cx} ${cy})`); if (a.flipH || a.flipV) tf.push(`translate(${cx} ${cy}) scale(${a.flipH ? -1 : 1} ${a.flipV ? -1 : 1}) translate(${-cx} ${-cy})`);
    return `<image href="${a.src}" xlink:href="${a.src}" x="${it.x}" y="${it.y}" width="${it.w}" height="${it.h}" preserveAspectRatio="none"${tf.length ? ` transform="${tf.join(' ')}"` : ''}${a.hidden ? ' visibility="hidden"' : ''}/>`;
  }).join('')}</svg>`;
  const wrapBehind = list.every((o) => o.n.attrs.wrap === 'behind');
  deleteObjects(list);
  await insertFloating([{ attrs: { src: svgToDataUrl(svg), width: W, height: H, group: { w: W, h: H, items }, alt: 'Ομάδα', wrap: wrapBehind ? 'behind' : 'front' }, x: x1, y: y1 }]);
  toast(`Ομαδοποιήθηκαν ${list.length} αντικείμενα.`);
}
async function ungroup() {
  closeMenus();
  const sel = editor.state.selection.node; let o = sel?.attrs?.group ? { n: sel, pos: editor.state.selection.from } : null;
  if (!o) { const l = await pickObjects('Κατάργηση ομαδοποίησης', (x) => !!x.n.attrs.group, 1); if (!l) return; o = l[0]; }
  const g = geom(o.pos); const G = o.n.attrs.group; const k = g.w / (G.w || g.w); const kh = g.h / (G.h || g.h);
  deleteObjects([o]);
  await insertFloating(G.items.map((it) => ({ attrs: { ...it.attrs, width: Math.round(it.w * k), height: Math.round(it.h * kh) }, x: g.x + it.x * k, y: g.y + it.y * kh })));
  toast(`Η ομάδα χωρίστηκε σε ${G.items.length} αντικείμενα.`);
}

/* ---------- Γεωμετρία σχήματος ---------- */
function baseGeo(spec) {
  if (spec.kind === 'custom') return { polys: spec.polys || [], smooth: !!spec.smooth, open: !!spec.open };
  const fill = '#000'; const inner = SHAPES[spec.kind] ? SHAPES[spec.kind](fill) : `<path d="${EXTRA[spec.kind] || EXTRA.diamond}"/>`;
  return sampleGeometry(inner);
}
/** Σημεία (χώρος 200×120) του σχήματος όπως φαίνεται (με περιστροφή 3D αν υπάρχει). */
function shownGeo(spec) {
  if (!spec.rot3d || (!spec.rot3d.x && !spec.rot3d.y)) return baseGeo(spec);
  const svg = shapeSvg2({ ...spec, text: '', shadow: false, glow: null }); const inner = svg.replace(/^<svg[^>]*>/, '').replace(/<\/svg>$/, '');
  return sampleGeometry(inner);
}
/** Δειγματοληψία καμπυλών για ακριβέστερη συγχώνευση. */
function densify(g) {
  if (!g.smooth) return g.polys;
  const d = polysToD(g.polys, true); const host = document.createElementNS('http://www.w3.org/2000/svg', 'svg'); host.style.cssText = 'position:absolute;left:-9999px'; document.body.appendChild(host);
  const out = d.split(/(?=M)/).map((sub) => { const p = document.createElementNS('http://www.w3.org/2000/svg', 'path'); p.setAttribute('d', sub); host.appendChild(p); const L = p.getTotalLength(); const n = Math.max(16, Math.min(96, Math.round(L / 6))); const pts = []; for (let i = 0; i < n; i++) { const q = p.getPointAtLength((L * i) / n); pts.push([q.x, q.y]); } return pts; });
  host.remove(); return out;
}
/** Πολύγωνα στη σελίδα για ένα σχήμα του εγγράφου. */
function pagePolys(o) {
  const spec = o.n.attrs.shape; const g = geom(o.pos); const a = o.n.attrs;
  const polys = densify(shownGeo(spec));
  let sx = g.w / VW; let sy = g.h / VH; let ox = g.x; let oy = g.y;
  if (!spec.stretch) { const k = Math.min(sx, sy); ox += (g.w - VW * k) / 2; oy += (g.h - VH * k) / 2; sx = k; sy = k; }
  const cx = g.x + g.w / 2; const cy = g.y + g.h / 2; const rad = ((a.rotate || 0) * Math.PI) / 180;
  return polys.map((p) => p.map(([px, py]) => {
    let x = ox + px * sx; let y = oy + py * sy;
    if (a.flipH) x = 2 * cx - x; if (a.flipV) y = 2 * cy - y;
    if (rad) { const dx = x - cx; const dy = y - cy; x = cx + dx * Math.cos(rad) - dy * Math.sin(rad); y = cy + dx * Math.sin(rad) + dy * Math.cos(rad); }
    return [x, y];
  }));
}
const close = (ring) => (ring.length && (ring[0][0] !== ring[ring.length - 1][0] || ring[0][1] !== ring[ring.length - 1][1]) ? [...ring, ring[0]] : ring);

/* ---------- Συγχώνευση σχημάτων ---------- */
const MERGE = { union: 'Ένωση', combine: 'Συνδυασμός', fragment: 'Τμηματοποίηση', intersect: 'Τομή', subtract: 'Αφαίρεση' };
async function merge(op) {
  closeMenus();
  const list = await pickObjects('Συγχώνευση σχημάτων — ' + MERGE[op], (o) => !!o.n.attrs.shape && !o.n.attrs.shape.open && o.n.attrs.shape.kind !== 'line'); if (!list) return;
  const pc = (await import('polygon-clipping')).default;
  // κάθε σχήμα → πολύγωνο με οπές (evenodd: εξωτερικός δακτύλιος + οι υπόλοιποι ως ξεχωριστά πολύγωνα σε xor)
  const shapes = list.map((o) => { const rings = pagePolys(o).map(close).filter((r) => r.length > 3); return rings.slice(1).reduce((acc, r) => pc.xor(acc, [r]), [[rings[0]]]); });
  let results;
  try {
    if (op === 'union') results = [pc.union(...shapes)];
    else if (op === 'combine') results = [shapes.slice(1).reduce((a, b) => pc.xor(a, b), shapes[0])];
    else if (op === 'intersect') results = [pc.intersection(...shapes)];
    else if (op === 'subtract') results = [pc.difference(shapes[0], ...shapes.slice(1))];
    else {
      let pieces = [shapes[0]];
      for (const B of shapes.slice(1)) {
        const rest = pieces.length ? pc.difference(B, ...pieces) : B; const next = [];
        for (const P of pieces) { const a = pc.intersection(P, B); const b = pc.difference(P, B); if (a.length) next.push(a); if (b.length) next.push(b); }
        if (rest.length) next.push(rest); pieces = next;
      }
      results = pieces.flatMap((mp) => mp.map((poly) => [poly]));
    }
  } catch (e) { return toast('Η συγχώνευση απέτυχε: ' + e.message); }
  results = results.filter((mp) => mp.length);
  if (!results.length) return toast('Το αποτέλεσμα είναι κενό (τα σχήματα δεν επικαλύπτονται).');
  const first = list[0].n.attrs.shape;
  const out = results.map((mp, i) => {
    const pts = mp.flat(2); const x1 = Math.min(...pts.map((p) => p[0])); const y1 = Math.min(...pts.map((p) => p[1])); const x2 = Math.max(...pts.map((p) => p[0])); const y2 = Math.max(...pts.map((p) => p[1]));
    const w = Math.max(1, x2 - x1); const h = Math.max(1, y2 - y1);
    const polys = mp.flatMap((poly) => poly.map((ring) => ring.slice(0, -1).map(([x, y]) => [+(((x - x1) / w) * VW).toFixed(2), +(((y - y1) / h) * VH).toFixed(2)])));
    const src = (list[Math.min(i, list.length - 1)].n.attrs.shape);
    const spec = { kind: 'custom', polys, smooth: false, stretch: true, fill: op === 'fragment' ? src.fill : first.fill, stroke: first.stroke, strokeW: first.strokeW ?? 2, text: op === 'fragment' ? '' : first.text || '', fontSize: first.fontSize, textFill: first.textFill, align: first.align || 'center', valign: first.valign || 'middle', pad: first.pad ?? 12, shadow: first.shadow, glow: first.glow };
    return { attrs: { src: svgToDataUrl(shapeSvg2(spec)), width: Math.round(w), height: Math.round(h), shape: spec, alt: MERGE[op] }, x: x1, y: y1 };
  });
  deleteObjects(list); await insertFloating(out);
  toast(`${MERGE[op]}: ${out.length > 1 ? out.length + ' νέα σχήματα' : 'νέο σχήμα'}.`);
}

/* ---------- Επεξεργασία σημείων ---------- */
async function editPoints() {
  closeMenus();
  const sel = editor.state.selection.node; if (!sel?.attrs?.shape) return toast('Επίλεξε πρώτα ένα σχήμα.');
  const pos = editor.state.selection.from; const spec0 = sel.attrs.shape; const g0 = baseGeo(spec0);
  const st = { polys: g0.polys.map((p) => p.map((q) => [...q])), smooth: g0.smooth, open: g0.open };
  if (st.smooth && st.polys[0]?.length > 16) st.polys = st.polys.map((p) => p.filter((_, i) => i % 2 === 0)); // λιγότερα, πιο εύχρηστα σημεία
  const K = 2.4; const PADV = 20;
  const r = await dialog('Επεξεργασία σημείων', `<div class="ms-row"><label class="tg"><input type="checkbox" id="epSmooth" ${st.smooth ? 'checked' : ''}> Ομαλές καμπύλες</label><label class="tg"><input type="checkbox" id="epOpen" ${st.open ? 'checked' : ''}> Ανοιχτή διαδρομή</label></div>
    <svg id="epSvg" width="${VW * K + PADV * 2}" height="${VH * K + PADV * 2}" style="background:#fafafa;border:1px solid #ddd;touch-action:none;user-select:none"></svg>
    <p class="muted small">Σύρε τα σημεία. Διπλό κλικ σε τμήμα για νέο σημείο· Alt+κλικ ή δεξί κλικ σε σημείο για διαγραφή.</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const svg = d.querySelector('#epSvg'); const T = ([x, y]) => [PADV + x * K, PADV + y * K]; let drag = null;
    const toV = (e) => { const rc = svg.getBoundingClientRect(); return [+((e.clientX - rc.left - PADV) / K).toFixed(2), +((e.clientY - rc.top - PADV) / K).toFixed(2)]; };
    const draw = () => {
      const tp = st.polys.map((p) => p.map(T));
      svg.innerHTML = `<rect x="${PADV}" y="${PADV}" width="${VW * K}" height="${VH * K}" fill="none" stroke="#ccc" stroke-dasharray="4 3"/><path d="${polysToD(tp, st.smooth, st.open)}" fill="${st.open ? 'none' : spec0.fill === 'none' ? 'none' : spec0.fill || '#c7d2fe'}" fill-opacity=".6" fill-rule="evenodd" stroke="#1f2937" stroke-width="1.5"/>`
        + st.polys.map((p, pi) => p.map((q, qi) => { const [x, y] = T(q); return `<rect data-pt="${pi}:${qi}" x="${x - 4.5}" y="${y - 4.5}" width="9" height="9" fill="#fff" stroke="#1b5cb8" stroke-width="1.5" style="cursor:move"/>`; }).join('')).join('');
    };
    svg.addEventListener('pointerdown', (e) => {
      const h = e.target.closest('[data-pt]'); if (!h) return; const [pi, qi] = h.dataset.pt.split(':').map(Number);
      if (e.altKey || e.button === 2) { e.preventDefault(); if (st.polys[pi].length > (st.open ? 2 : 3)) { st.polys[pi].splice(qi, 1); draw(); } return; }
      drag = { pi, qi }; svg.setPointerCapture(e.pointerId);
    });
    svg.addEventListener('contextmenu', (e) => e.preventDefault());
    svg.addEventListener('pointermove', (e) => { if (!drag) return; st.polys[drag.pi][drag.qi] = toV(e); draw(); });
    svg.addEventListener('pointerup', () => { drag = null; });
    svg.addEventListener('dblclick', (e) => {
      const p = toV(e); let best = null;
      st.polys.forEach((poly, pi) => poly.forEach((a, i) => { if (st.open && i === poly.length - 1) return; const b = poly[(i + 1) % poly.length]; const dx = b[0] - a[0]; const dy = b[1] - a[1]; const t = Math.max(0, Math.min(1, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / (dx * dx + dy * dy || 1))); const dd = Math.hypot(a[0] + t * dx - p[0], a[1] + t * dy - p[1]); if (!best || dd < best.dd) best = { dd, pi, i }; }));
      if (best) { st.polys[best.pi].splice(best.i + 1, 0, p); draw(); }
    });
    d.querySelector('#epSmooth').addEventListener('change', (e) => { st.smooth = e.target.checked; draw(); });
    d.querySelector('#epOpen').addEventListener('change', (e) => { st.open = e.target.checked; draw(); });
    draw();
  });
  if (r !== 'ok') return;
  const n = editor.state.doc.nodeAt(pos); if (!n) return;
  const spec = { ...spec0, kind: 'custom', polys: st.polys, smooth: st.smooth, open: st.open, stretch: spec0.stretch ?? false };
  editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, shape: spec, src: svgToDataUrl(shapeSvg2(spec)), origSrc: null, fx: null }));
  setDirty(true);
}

/* ---------- Περιστροφή 3D ---------- */
const PRESETS = [['Καμία', 0, 0, 0], ['Παράλληλη: πλάγια επάνω', 45, -30, 0], ['Προοπτική: αριστερά', 0, 35, 400], ['Προοπτική: δεξιά', 0, -35, 400], ['Προοπτική: επάνω', 40, 0, 400], ['Προοπτική: κάτω', -40, 0, 400], ['Προοπτική: χαλαρή', 25, -25, 600], ['Ισομετρική', 35, 45, 0]];
async function rotate3d() {
  closeMenus();
  const sel = editor.state.selection.node; if (sel?.type.name !== 'image') return toast('Επίλεξε πρώτα ένα σχήμα ή μια εικόνα.');
  const pos = editor.state.selection.from; const isShape = !!sel.attrs.shape;
  const cur = (isShape ? sel.attrs.shape.rot3d : sel.attrs.rot3d) || { x: 0, y: 0, persp: 400 };
  const r = await dialog('Περιστροφή 3D', `<label>Προεπιλογές</label><div class="ms-row" style="flex-wrap:wrap">${PRESETS.map((p, i) => `<button type="button" class="pill sm" data-p3="${i}">${p[0]}</button>`).join('')}</div>
    <div class="grid3"><div><label>Περιστροφή X (°)</label><input type="number" id="r3x" min="-85" max="85" value="${cur.x || 0}"></div><div><label>Περιστροφή Y (°)</label><input type="number" id="r3y" min="-85" max="85" value="${cur.y || 0}"></div><div><label>Προοπτική</label><select id="r3p"><option value="0">Χωρίς (παράλληλη)</option><option value="800">Μικρή</option><option value="400">Μεσαία</option><option value="220">Έντονη</option></select></div></div>
    <input type="range" id="r3xr" min="-85" max="85" value="${cur.x || 0}" style="width:100%"><input type="range" id="r3yr" min="-85" max="85" value="${cur.y || 0}" style="width:100%">
    <label>Προεπισκόπηση</label><div class="preview" id="r3prev" style="height:170px;display:flex;align-items:center;justify-content:center"></div>
    ${isShape ? '' : '<p class="muted small">Στις εικόνες η περιστροφή 3D εμφανίζεται στην οθόνη και στην εκτύπωση· στο .docx αποθηκεύεται χωρίς αυτήν.</p>'}`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const g = (id) => d.querySelector('#' + id); g('r3p').value = String([0, 800, 400, 220].includes(+cur.persp) ? cur.persp : 400);
    const read = () => ({ x: +g('r3x').value || 0, y: +g('r3y').value || 0, persp: +g('r3p').value || 0 });
    const prev = () => {
      const v = read();
      if (isShape) g('r3prev').innerHTML = shapeSvg2({ ...sel.attrs.shape, rot3d: v }).replace(/width="200" height="120"/, 'style="max-height:160px;max-width:100%"');
      else g('r3prev').innerHTML = `<img src="${sel.attrs.src}" style="max-height:140px;max-width:260px;transform:perspective(${v.persp || 600}px) rotateX(${-v.x}deg) rotateY(${v.y}deg)">`;
    };
    g('r3xr').addEventListener('input', () => { g('r3x').value = g('r3xr').value; prev(); }); g('r3yr').addEventListener('input', () => { g('r3y').value = g('r3yr').value; prev(); });
    g('r3x').addEventListener('input', () => { g('r3xr').value = g('r3x').value; prev(); }); g('r3y').addEventListener('input', () => { g('r3yr').value = g('r3y').value; prev(); }); g('r3p').addEventListener('change', prev);
    d.querySelectorAll('[data-p3]').forEach((b) => b.addEventListener('click', () => { const p = PRESETS[+b.dataset.p3]; g('r3x').value = g('r3xr').value = p[1]; g('r3y').value = g('r3yr').value = p[2]; g('r3p').value = String(p[3]); prev(); }));
    d._read = read; prev();
  });
  if (r !== 'ok') return;
  const v = $('#dlg')._read(); const rot = v.x || v.y ? v : null; const n = editor.state.doc.nodeAt(pos); if (!n) return;
  if (isShape) { const spec = { ...n.attrs.shape, rot3d: rot }; editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, shape: spec, src: svgToDataUrl(shapeSvg2(spec)), origSrc: null })); }
  else editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, rot3d: rot }));
  setDirty(true);
}

export function init() {
  Object.assign(commands, {
    groupObjects: group, ungroupObjects: ungroup, editPoints, rotate3d,
    mergeUnion: () => merge('union'), mergeCombine: () => merge('combine'), mergeFragment: () => merge('fragment'), mergeIntersect: () => merge('intersect'), mergeSubtract: () => merge('subtract'),
  });
  window.__grafidaShapes = { group, ungroup, merge, editPoints, rotate3d };
  const panel = $('[data-panel="picture"]');
  panel?.insertAdjacentHTML('beforeend', `<div class="group"><div class="row">
    <button class="btn big" data-cmd="editPoints" title="Επεξεργασία των σημείων του σχήματος"><i data-lucide="spline"></i><span>Επεξεργασία σημείων</span></button>
    <div class="dropdown"><button class="btn big" data-cmd="mergeMenu" title="Συγχώνευση σχημάτων"><i data-lucide="combine"></i><span>Συγχώνευση σχημάτων</span></button><div class="menu list-menu" id="mergeMenu">${Object.entries(MERGE).map(([k, l]) => `<button data-cmd="merge${k[0].toUpperCase() + k.slice(1)}">${l}</button>`).join('')}</div></div>
    <div class="col"><button class="btn" data-cmd="groupObjects"><i data-lucide="square-stack"></i>Ομαδοποίηση</button><button class="btn" data-cmd="ungroupObjects"><i data-lucide="layers-2"></i>Κατάργηση ομαδοποίησης</button><button class="btn" data-cmd="rotate3d"><i data-lucide="box"></i>Περιστροφή 3D</button></div>
  </div><label>Σχήματα</label></div>`);
  commands.mergeMenu = () => toggleMenu('#mergeMenu');
  icons();
}
