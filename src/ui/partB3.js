// Μέρος Β — Σχεδίαση, Διάταξη, Αλληλογραφία: υδατογράφημα (επιλογές, εικόνα), εφέ γεμίσματος σελίδας, Περιγράμματα σελίδας,
// διάλογος Στηλών, επιλογές Αριθμών γραμμών, Συλλαβισμός (χειροκίνητος, ζώνη, όρια), Περιθώρια «Office 2003»/Κατοπτρικά,
// Πληκτρολόγηση νέας λίστας ως φόρμα, Φάκελοι και Ετικέτες με μεγέθη/κατάλογο, συγχώνευση «Κατάλογος».
import { $, $$, PAGE_SIZES, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, setDocName, toast } from '../app/ui.js';
import { applyDesign } from './design.js';
import { changeLayout, pageDims } from './page.js';
import { svgToDataUrl } from '../graphics/svg.js';
import * as P from '../core/platform.js';

const D = () => state.page.design || (state.page.design = {});

/* ---------- υδατογράφημα ---------- */
async function watermarkDialog() {
  closeMenus(); const d = D(); const c = d.wmCfg || {};
  const r = await dialog('Υδατογράφημα', `<label class="tg"><input type="radio" name="wmK" value="none" ${!d.wm && !d.wmImg ? 'checked' : ''}> Χωρίς υδατογράφημα</label><br>
    <label class="tg"><input type="radio" name="wmK" value="img" ${d.wmImg ? 'checked' : ''}> Υδατογράφημα εικόνας</label><div class="ms-row" style="margin-left:22px"><button type="button" class="pill sm" id="wmPick">Επιλογή εικόνας…</button><label>Κλίμακα <select id="wmScale"><option value="0">Αυτόματα</option><option value="50">50%</option><option value="100">100%</option><option value="150">150%</option><option value="200">200%</option></select></label><label class="tg"><input type="checkbox" id="wmWash" ${d.wmImg?.washout !== false ? 'checked' : ''}> Ξεθώριασμα</label></div>
    <label class="tg"><input type="radio" name="wmK" value="text" ${d.wm ? 'checked' : ''}> Υδατογράφημα κειμένου</label>
    <div class="grid2" style="margin-left:22px"><div><label>Κείμενο</label><input type="text" id="wmText" list="wmList" value="${escHtml(d.wm || 'ΕΜΠΙΣΤΕΥΤΙΚΟ')}"><datalist id="wmList">${['ΕΜΠΙΣΤΕΥΤΙΚΟ', 'ΠΡΟΣΧΕΔΙΟ', 'ΔΕΙΓΜΑ', 'ΕΠΕΙΓΟΝ', 'ΑΝΤΙΓΡΑΦΟ', 'ΜΗΝ ΑΝΤΙΓΡΑΦΕΤΕ', 'ΑΠΟΡΡΗΤΟ'].map((x) => `<option>${x}</option>`).join('')}</datalist></div>
      <div><label>Γραμματοσειρά</label><input type="text" id="wmFont" list="defaultFontList" value="${escHtml(c.font || 'Calibri')}"></div>
      <div><label>Μέγεθος</label><select id="wmSize"><option value="0">Αυτόματα</option>${[36, 54, 72, 90, 105, 120, 144].map((s) => `<option ${+c.size === s ? 'selected' : ''}>${s}</option>`).join('')}</select></div>
      <div><label>Χρώμα</label><div class="ms-row"><input type="color" id="wmColor" value="${c.color || '#8c8c96'}"><label class="tg"><input type="checkbox" id="wmSemi" ${c.semi !== false ? 'checked' : ''}> Ημιδιαφανές</label></div></div>
      <div><label>Διάταξη</label><label class="tg"><input type="radio" name="wmLay" value="diag" ${c.layout !== 'horiz' ? 'checked' : ''}> Διαγώνια</label> <label class="tg"><input type="radio" name="wmLay" value="horiz" ${c.layout === 'horiz' ? 'checked' : ''}> Οριζόντια</label></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (dl) => {
    dl.querySelector('#wmScale').value = String(d.wmImg?.scale || 0);
    dl.querySelector('#wmPick').onclick = async () => { const src = await P.pickImage(); if (src) { dl._img = src; dl.querySelector('input[value="img"]').checked = true; toast('Η εικόνα επιλέχθηκε.'); } };
  });
  if (r !== 'ok') return; const k = document.querySelector('input[name="wmK"]:checked').value; const dl = $('#dlg');
  d.wm = k === 'text' ? $('#wmText').value.trim() : ''; d.wmCfg = { font: $('#wmFont').value.trim() || 'Calibri', size: +$('#wmSize').value || 0, color: $('#wmColor').value, semi: $('#wmSemi').checked, layout: document.querySelector('input[name="wmLay"]:checked').value };
  d.wmImg = k === 'img' && (dl._img || d.wmImg?.src) ? { src: dl._img || d.wmImg.src, scale: +$('#wmScale').value || 0, washout: $('#wmWash').checked } : null;
  applyDesign(); setDirty(true);
}

/* ---------- εφέ γεμίσματος ---------- */
async function fillEffects() {
  closeMenus(); const f = D().pageFill || {};
  const PAT = { dots: 'radial-gradient(%c 1px, transparent 1.5px) 0 0/8px 8px', grid: 'linear-gradient(%c 1px, transparent 1px) 0 0/12px 12px, linear-gradient(90deg, %c 1px, transparent 1px) 0 0/12px 12px', diag: 'repeating-linear-gradient(45deg, %c 0 1px, transparent 1px 8px)', hstripes: 'repeating-linear-gradient(0deg, %c 0 2px, transparent 2px 10px)', vstripes: 'repeating-linear-gradient(90deg, %c 0 2px, transparent 2px 10px)', check: 'repeating-conic-gradient(%c 0 25%, transparent 0 50%) 0 0/16px 16px' };
  const TEX = { paper: 'radial-gradient(circle at 20% 20%, #fffdf5, #f4ecd8)', canvas: 'repeating-linear-gradient(0deg, #f3efe6 0 2px, #ebe5d6 2px 4px), repeating-linear-gradient(90deg, rgba(0,0,0,.03) 0 2px, transparent 2px 4px)', marble: 'radial-gradient(ellipse at 30% 40%, #fff, #e6e6ea 60%, #d9d9e0)', denim: 'repeating-linear-gradient(45deg, #3b5b85 0 2px, #34507a 2px 4px)', parchment: 'linear-gradient(135deg, #f8efd4, #ead9a8)', water: 'radial-gradient(circle at 30% 30%, #e0f2ff, #b9dcf5 70%)' };
  const r = await dialog('Εφέ γεμίσματος', `<div class="tabs-row">${[['grad', 'Διαβάθμιση'], ['tex', 'Υφή'], ['pat', 'Μοτίβο'], ['pic', 'Εικόνα']].map(([k, l], i) => `<button type="button" class="${(f.type || 'grad') === k ? 'on' : ''}" data-fe="${k}">${l}</button>`).join('')}</div>
    <div data-fep="grad"><div class="grid3"><div><label>Χρώμα 1</label><input type="color" id="feC1" value="${f.c1 || '#ffffff'}"></div><div><label>Χρώμα 2</label><input type="color" id="feC2" value="${f.c2 || '#dce9f9'}"></div><div><label>Στυλ σκίασης</label><select id="feDir"><option value="180deg">Οριζόντια</option><option value="90deg">Κατακόρυφη</option><option value="135deg">Διαγώνια επάνω</option><option value="45deg">Διαγώνια κάτω</option><option value="radial">Από το κέντρο</option></select></div></div></div>
    <div data-fep="tex" hidden><div class="fe-grid">${Object.entries(TEX).map(([k, v]) => `<button type="button" data-tex="${k}" style="background:${v}" title="${k}"></button>`).join('')}</div></div>
    <div data-fep="pat" hidden><div class="fe-grid">${Object.entries(PAT).map(([k, v]) => `<button type="button" data-pat="${k}" style="background:${v.replace(/%c/g, '#666')}"></button>`).join('')}</div><label>Χρώμα μοτίβου</label><input type="color" id="fePc" value="${f.pc || '#c0c8d8'}"></div>
    <div data-fep="pic" hidden><button type="button" class="pill sm" id="fePic">Επιλογή εικόνας…</button></div>
    <label>Δείγμα</label><div class="fe-prev" id="fePrev"></div>`,
  [{ label: 'Κατάργηση', value: 'none', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (dl) => {
    let type = f.type || 'grad'; let tex = f.tex || 'paper'; let pat = f.pat || 'dots'; let pic = f.pic || null;
    dl.querySelector('#feDir').value = f.dir || '180deg';
    const css = () => (type === 'grad' ? (dl.querySelector('#feDir').value === 'radial' ? `radial-gradient(circle, ${dl.querySelector('#feC1').value}, ${dl.querySelector('#feC2').value})` : `linear-gradient(${dl.querySelector('#feDir').value}, ${dl.querySelector('#feC1').value}, ${dl.querySelector('#feC2').value})`) : type === 'tex' ? TEX[tex] : type === 'pat' ? PAT[pat].replace(/%c/g, dl.querySelector('#fePc').value) : pic ? `url("${pic}") center/cover` : '');
    const upd = () => { dl.querySelector('#fePrev').style.background = css(); dl._fill = { type, c1: dl.querySelector('#feC1').value, c2: dl.querySelector('#feC2').value, dir: dl.querySelector('#feDir').value, tex, pat, pc: dl.querySelector('#fePc').value, pic, css: css() }; };
    dl.querySelectorAll('[data-fe]').forEach((b) => b.addEventListener('click', () => { type = b.dataset.fe; dl.querySelectorAll('[data-fe]').forEach((x) => x.classList.toggle('on', x === b)); dl.querySelectorAll('[data-fep]').forEach((p) => { p.hidden = p.dataset.fep !== type; }); upd(); }));
    dl.querySelectorAll('[data-fep]').forEach((p) => { p.hidden = p.dataset.fep !== type; });
    dl.addEventListener('click', (e) => { const t = e.target.closest('[data-tex]'); if (t) { tex = t.dataset.tex; upd(); } const pt = e.target.closest('[data-pat]'); if (pt) { pat = pt.dataset.pat; upd(); } });
    dl.querySelectorAll('input,select').forEach((x) => x.addEventListener('input', upd));
    dl.querySelector('#fePic').onclick = async () => { const s = await P.pickImage(); if (s) { pic = s; upd(); } };
    upd();
  });
  if (r === 'none') { D().pageFill = null; applyDesign(); setDirty(true); return; }
  if (r !== 'ok') return; D().pageFill = $('#dlg')._fill; applyDesign(); setDirty(true);
}

/* ---------- περιγράμματα σελίδας ---------- */
const ART = { '': 'Κανένα', stars: '★', hearts: '♥', diamonds: '◆', flowers: '✿', dots: '●', apples: '🍎', trees: '🌲', suns: '☀' };
async function pageBordersDialog() {
  closeMenus(); const b = D().pageBorderCfg || {};
  const r = await dialog('Περιγράμματα σελίδας', `<div class="grid2"><div><label>Ρύθμιση</label><select id="pbSet"><option value="none">Κανένα</option><option value="box">Πλαίσιο</option><option value="shadow">Σκιά</option><option value="3d">Τρισδιάστατο</option></select>
      <label>Στυλ</label><select id="pbStyle"><option value="solid">─────</option><option value="dashed">- - - -</option><option value="dotted">·······</option><option value="double">═════</option><option value="thickThin">▬═ Παχιά-λεπτή</option></select>
      <label>Χρώμα</label><input type="color" id="pbColor" value="${b.color || '#404040'}"><label>Πάχος (pt)</label><select id="pbW">${[0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((w) => `<option ${w === (b.width || 1) ? 'selected' : ''}>${w}</option>`).join('')}</select>
      <label>Καλλιτεχνικό</label><select id="pbArt">${Object.entries(ART).map(([k, v]) => `<option value="${k}">${v}${k ? ' ' + v + ' ' + v : ''}</option>`).join('')}</select></div>
    <div><label>Εφαρμογή σε</label><select id="pbApply"><option value="all">Όλο το έγγραφο</option><option value="first">Μόνο την πρώτη σελίδα</option><option value="notFirst">Όλες εκτός από την πρώτη</option></select>
      <label>Απόσταση από την άκρη της σελίδας (pt)</label><input type="number" id="pbOff" min="0" max="72" value="${b.offset ?? 24}">
      <div class="ms-row">${['top', 'bottom', 'left', 'right'].map((s) => `<label class="tg"><input type="checkbox" data-pbside="${s}" ${b.sides?.[s] === false ? '' : 'checked'}> ${{ top: 'Επάνω', bottom: 'Κάτω', left: 'Αριστερά', right: 'Δεξιά' }[s]}</label>`).join('')}</div></div></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (dl) => { dl.querySelector('#pbSet').value = b.set || (D().pageBorder ? 'box' : 'none'); dl.querySelector('#pbStyle').value = b.style || 'solid'; dl.querySelector('#pbArt').value = b.art || ''; dl.querySelector('#pbApply').value = b.apply || 'all'; });
  if (r !== 'ok') return;
  const set = $('#pbSet').value;
  D().pageBorderCfg = set === 'none' && !$('#pbArt').value ? null : { set, style: $('#pbStyle').value, color: $('#pbColor').value, width: +$('#pbW').value, art: $('#pbArt').value || null, apply: $('#pbApply').value, offset: +$('#pbOff').value, sides: Object.fromEntries($$('[data-pbside]').map((c) => [c.dataset.pbside, c.checked])) };
  D().pageBorder = D().pageBorderCfg ? 'custom' : ''; applyDesign(); setDirty(true);
}
/** Ζωγραφίζει υδατογράφημα, εφέ γεμίσματος και περίγραμμα σελίδας (καλείται μετά το applyDesign). */
function paintPage() {
  const d = D(); const el = editor.view.dom; const pd = pageDims(); const stride = pd.h + 28; const pages = Math.max(1, Math.ceil(el.scrollHeight / stride));
  const hasExtra = d.wmImg || (d.wm && d.wmCfg) || d.pageBorderCfg || d.pageFill;
  if (!hasExtra) return;
  let svg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="${pd.w}" height="${stride}">`;
  const bc = d.pageBorderCfg;
  const pageSvg = (first) => {
    let s = '';
    if (bc && (bc.apply === 'all' || (bc.apply === 'first') === first)) {
      const o = (bc.offset ?? 24) * 1.333; const w = bc.width * 1.333; const sd = bc.sides || {};
      const dash = bc.style === 'dashed' ? `stroke-dasharray="${w * 4} ${w * 2}"` : bc.style === 'dotted' ? `stroke-dasharray="${w} ${w * 1.6}" stroke-linecap="round"` : '';
      const line = (x1, y1, x2, y2, ww = w) => `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${bc.color}" stroke-width="${ww}" ${dash}/>`;
      const box = (k, ww = w) => [sd.top !== false && line(o + k, o + k, pd.w - o - k, o + k, ww), sd.bottom !== false && line(o + k, pd.h - o - k, pd.w - o - k, pd.h - o - k, ww), sd.left !== false && line(o + k, o + k, o + k, pd.h - o - k, ww), sd.right !== false && line(pd.w - o - k, o + k, pd.w - o - k, pd.h - o - k, ww)].filter(Boolean).join('');
      if (bc.art) { const ch2 = ART[bc.art]; const step = 18; let t = ''; for (let x = o; x <= pd.w - o; x += step) t += `<text x="${x}" y="${o}" font-size="14" fill="${bc.color}" text-anchor="middle" dominant-baseline="middle">${ch2}</text><text x="${x}" y="${pd.h - o}" font-size="14" fill="${bc.color}" text-anchor="middle" dominant-baseline="middle">${ch2}</text>`; for (let y = o + step; y < pd.h - o; y += step) t += `<text x="${o}" y="${y}" font-size="14" fill="${bc.color}" text-anchor="middle" dominant-baseline="middle">${ch2}</text><text x="${pd.w - o}" y="${y}" font-size="14" fill="${bc.color}" text-anchor="middle" dominant-baseline="middle">${ch2}</text>`; s += t; }
      else if (bc.set !== 'none') {
        s += box(0);
        if (bc.style === 'double') s += box(w * 2.5, Math.max(1, w / 2));
        if (bc.style === 'thickThin') s += box(w * 1.8, Math.max(1, w / 3));
        if (bc.set === 'shadow') s += `<line x1="${o + 4}" y1="${pd.h - o + 3}" x2="${pd.w - o + 3}" y2="${pd.h - o + 3}" stroke="#555" stroke-width="${w * 2}"/><line x1="${pd.w - o + 3}" y1="${o + 4}" x2="${pd.w - o + 3}" y2="${pd.h - o + 3}" stroke="#555" stroke-width="${w * 2}"/>`;
        if (bc.set === '3d') s += `<rect x="${o - 3}" y="${o - 3}" width="${pd.w - 2 * o + 6}" height="${pd.h - 2 * o + 6}" fill="none" stroke="rgba(255,255,255,.8)" stroke-width="2"/><rect x="${o + 3}" y="${o + 3}" width="${pd.w - 2 * o - 6}" height="${pd.h - 2 * o - 6}" fill="none" stroke="rgba(0,0,0,.25)" stroke-width="2"/>`;
      }
    }
    if (d.wmImg?.src) { const sc = d.wmImg.scale || 0; const iw = sc ? (pd.w * 0.5 * sc) / 100 : pd.w * 0.6; s += `<image href="${d.wmImg.src}" x="${(pd.w - iw) / 2}" y="${(pd.h - iw) / 2}" width="${iw}" height="${iw}" preserveAspectRatio="xMidYMid meet" opacity="${d.wmImg.washout !== false ? 0.18 : 0.9}"/>`; }
    else if (d.wm && d.wmCfg) { const c = d.wmCfg; const fs = c.size || Math.min(110, (pd.w * 1.2) / Math.max(4, d.wm.length)); s += `<text x="${pd.w / 2}" y="${pd.h / 2}" ${c.layout === 'horiz' ? '' : `transform="rotate(-40 ${pd.w / 2} ${pd.h / 2})"`} text-anchor="middle" dominant-baseline="middle" font-family="${escHtml(c.font)}" font-weight="600" font-size="${fs}" fill="${c.color}" fill-opacity="${c.semi !== false ? 0.25 : 1}">${escHtml(d.wm)}</text>`; }
    return s;
  };
  svg += pageSvg(false) + '</svg>';
  const svgFirst = `<svg xmlns="http://www.w3.org/2000/svg" width="${pd.w}" height="${stride}">${pageSvg(true)}</svg>`;
  const layers = [];
  if (bc && bc.apply !== 'all') layers.push(`url("${svgToDataUrl(svgFirst)}") 0 0 / ${pd.w}px ${stride}px no-repeat`);
  layers.push(`url("${svgToDataUrl(svg)}") 0 ${bc && bc.apply !== 'all' ? stride : 0}px / ${pd.w}px ${stride}px repeat-y`);
  if (d.pageFill?.css) layers.push(d.pageFill.css.includes('/') || d.pageFill.type === 'pic' ? d.pageFill.css : `${d.pageFill.css}`);
  el.style.background = layers.join(', ') + (d.pageColor ? `, ${d.pageColor}` : '');
  el.classList.add('has-page-bg'); void pages;
  const wm = $('#wmPrint'); if (wm && d.wmImg?.src) wm.innerHTML = `<img src="${d.wmImg.src}" style="opacity:${d.wmImg.washout !== false ? 0.18 : 0.9};max-width:60%">`;
}

/* ---------- στήλες ---------- */
async function columnsDialog() {
  closeMenus(); const cur = (() => { const $f = editor.state.selection.$from; for (let dd = $f.depth; dd > 0; dd--) if ($f.node(dd).type.name === 'columns') return $f.node(dd).attrs; return null; })() || {};
  const r = await dialog('Στήλες', `<label>Προκαθορισμένες</label><div class="ms-row">${[['1', 'Μία'], ['2', 'Δύο'], ['3', 'Τρεις'], ['left', 'Αριστερά'], ['right', 'Δεξιά']].map(([k, l]) => `<button type="button" class="pill sm" data-cp="${k}">${l}</button>`).join('')}</div>
    <div class="grid3"><div><label>Αριθμός στηλών</label><input type="number" id="cdN" min="1" max="12" value="${cur.count || 2}"></div><div><label>Διάστημα (cm)</label><input type="number" id="cdGap" min="0" step="0.1" value="${cur.colGap ?? 1.25}"></div><div><label class="tg" style="margin-top:22px"><input type="checkbox" id="cdRule" ${cur.colRule ? 'checked' : ''}> Γραμμή ανάμεσα</label></div></div>
    <label class="tg"><input type="checkbox" id="cdEq" ${cur.colWidths ? '' : 'checked'}> Ίσο πλάτος στηλών</label><div id="cdWidths" class="ms-row"></div>
    <label>Εφαρμογή σε</label><select id="cdApply"><option value="sel">Επιλεγμένο κείμενο / τρέχον τμήμα</option><option value="forward">Από αυτό το σημείο και μετά</option><option value="all">Όλο το έγγραφο</option></select>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const total = (pageDims().w - pageDims().ml - pageDims().mr) / 37.8;
    const widths = () => { const n = +d.querySelector('#cdN').value; const box = d.querySelector('#cdWidths'); if (d.querySelector('#cdEq').checked) { box.innerHTML = ''; return; } const g = +d.querySelector('#cdGap').value; const w = cur.colWidths?.length === n ? cur.colWidths : Array(n).fill(((total - g * (n - 1)) / n).toFixed(2)); box.innerHTML = w.map((x, i) => `<label>Στ. ${i + 1} <input type="number" data-cw="${i}" step="0.1" min="0.5" value="${x}" style="width:64px"></label>`).join(''); };
    d.querySelectorAll('[data-cp]').forEach((b) => b.addEventListener('click', () => { const k = b.dataset.cp; const g = +d.querySelector('#cdGap').value; if (k === 'left' || k === 'right') { d.querySelector('#cdN').value = 2; d.querySelector('#cdEq').checked = false; widths(); const a = (total - g) / 3; const ws = k === 'left' ? [a, 2 * a] : [2 * a, a]; d.querySelectorAll('[data-cw]').forEach((x, i) => { x.value = ws[i].toFixed(2); }); } else { d.querySelector('#cdN').value = k; d.querySelector('#cdEq').checked = true; widths(); } }));
    d.querySelector('#cdN').addEventListener('input', widths); d.querySelector('#cdEq').addEventListener('change', widths); widths();
  });
  if (r !== 'ok') return;
  const n = Math.max(1, +$('#cdN').value); const attrs = { colGap: +$('#cdGap').value, colRule: $('#cdRule').checked || null, colWidths: $('#cdEq').checked ? null : $$('[data-cw]').map((x) => +x.value) };
  const ap = $('#cdApply').value;
  if (ap === 'all') editor.commands.selectAll(); else if (ap === 'forward') editor.commands.setTextSelection({ from: editor.state.selection.$from.before(1) + 1, to: editor.state.doc.content.size - 1 });
  const { setColumns } = await import('../editor/layout.js'); setColumns(editor, n);
  if (n > 1) setTimeout(() => { const $f = editor.state.selection.$from; for (let dd = $f.depth; dd > 0; dd--) { const nd = $f.node(dd); if (nd.type.name === 'columns') { editor.view.dispatch(editor.state.tr.setNodeMarkup($f.before(dd), undefined, { ...nd.attrs, ...attrs, count: n })); break; } } }, 30);
}

/* ---------- αριθμοί γραμμών ---------- */
async function lineNumbersDialog() {
  closeMenus(); const c = state.page.lineNumCfg || {};
  const r = await dialog('Αριθμοί γραμμών', `<label class="tg"><input type="checkbox" id="lnOn" ${D().lineNumbers ? 'checked' : ''}> Προσθήκη αρίθμησης γραμμών</label>
    <div class="grid3"><div><label>Έναρξη από</label><input type="number" id="lnStart" min="1" value="${c.start || 1}"></div><div><label>Από το κείμενο (cm)</label><input type="number" id="lnDist" min="0" step="0.1" value="${c.dist ?? 0.5}"></div><div><label>Αρίθμηση ανά</label><input type="number" id="lnBy" min="1" value="${c.by || 1}"></div></div>
    <label>Αρίθμηση</label><select id="lnRestart"><option value="continuous">Συνεχής</option><option value="page">Επανεκκίνηση σε κάθε σελίδα</option><option value="section">Επανεκκίνηση σε κάθε ενότητα</option></select>
    <p class="muted small">Για να εξαιρέσεις μια παράγραφο: Παράγραφος → Αλλαγές γραμμών και σελίδων → Απόκρυψη αριθμών γραμμών.</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#lnRestart').value = c.restart || 'continuous'; });
  if (r !== 'ok') return;
  D().lineNumbers = $('#lnOn').checked; state.page.lineNumCfg = { start: +$('#lnStart').value || 1, dist: +$('#lnDist').value, by: +$('#lnBy').value || 1, restart: $('#lnRestart').value };
  applyDesign(); applyLineNums(); setDirty(true);
}
/** Αριθμοί γραμμών πραγματικών (οπτικών) γραμμών, με βήμα, έναρξη, επανεκκίνηση ανά σελίδα. */
function applyLineNums() {
  const host = $('#lineNumLayer'); if (host) host.remove();
  if (!D().lineNumbers) { document.body.classList.remove('line-num-custom'); return; }
  const c = state.page.lineNumCfg || {}; const by = c.by || 1; const start = c.start || 1; const dist = (c.dist ?? 0.5) * 37.8;
  const root = editor.view.dom; const layer = document.createElement('div'); layer.id = 'lineNumLayer'; layer.className = 'line-num-layer';
  const rr = root.getBoundingClientRect(); const pd = pageDims(); const stride = pd.h + 28; let n = start - 1; let lastPage = -1; const seenTops = new Set();
  for (const p of root.querySelectorAll(':scope > p, :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6, :scope li > p, :scope td > p')) {
    if (p.closest('table') || p.hasAttribute('data-nolinenum')) continue;
    const range = document.createRange(); range.selectNodeContents(p); const rects = [...range.getClientRects()];
    const tops = [...new Set(rects.map((x) => Math.round(x.top)))].sort((a, b) => a - b); if (!tops.length) tops.push(Math.round(p.getBoundingClientRect().top));
    for (const t of tops) {
      if (seenTops.has(t)) continue; seenTops.add(t);
      const page = Math.floor((t - rr.top) / stride); if (c.restart === 'page' && page !== lastPage) n = start - 1; lastPage = page;
      n++; if (n % by && n !== start) continue;
      const s = document.createElement('span'); s.textContent = n; s.style.top = t - rr.top + 'px'; s.style.left = Math.max(4, pd.ml - dist - 24) + 'px'; layer.appendChild(s);
    }
  }
  root.parentElement.style.position ||= 'relative'; layer.style.top = root.offsetTop + 'px'; layer.style.left = root.offsetLeft + 'px'; root.parentElement.appendChild(layer);
  document.body.classList.add('line-num-custom');
}

/* ---------- συλλαβισμός ---------- */
async function hyphenationDialog() {
  closeMenus(); const h = state.page.hyphenCfg || {};
  const r = await dialog('Συλλαβισμός', `<label class="tg"><input type="checkbox" id="hyAuto" ${D().hyphen ? 'checked' : ''}> Αυτόματος συλλαβισμός εγγράφου</label><br><label class="tg"><input type="checkbox" id="hyCaps" ${h.caps !== false ? 'checked' : ''}> Συλλαβισμός λέξεων με ΚΕΦΑΛΑΙΑ</label>
    <div class="grid2"><div><label>Ζώνη συλλαβισμού (cm)</label><input type="number" id="hyZone" min="0" step="0.05" value="${h.zone ?? 0.63}"></div><div><label>Όριο διαδοχικών ενωτικών</label><select id="hyLimit"><option value="0">Χωρίς όριο</option>${[1, 2, 3, 4, 5].map((x) => `<option ${+h.limit === x ? 'selected' : ''}>${x}</option>`).join('')}</select></div></div>
    <button type="button" class="pill sm" id="hyManual">Χειροκίνητα…</button>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#hyManual').onclick = () => d.close('manual'); });
  if (r === 'manual') return manualHyphenation();
  if (r !== 'ok') return;
  D().hyphen = $('#hyAuto').checked; state.page.hyphenCfg = { caps: $('#hyCaps').checked, zone: +$('#hyZone').value, limit: +$('#hyLimit').value }; applyDesign(); applyHyphenCss(); setDirty(true);
}
function applyHyphenCss() {
  const h = state.page.hyphenCfg || {}; let st = $('#hyphenCss'); if (!st) { st = document.createElement('style'); st.id = 'hyphenCss'; document.head.appendChild(st); }
  st.textContent = `body.hyphenate .ProseMirror p, body.hyphenate .ProseMirror li { hyphenate-limit-chars: 6 3 2; ${h.limit ? `hyphenate-limit-lines: ${h.limit};` : ''} ${h.zone != null ? `hyphenate-limit-zone: ${h.zone}cm;` : ''} }`;
}
async function manualHyphenation() {
  const { syllableBreaks } = await import('../editor/viewext.js');
  const words = []; editor.state.doc.descendants((n, pos) => { if (n.isText) for (const m of n.text.matchAll(/[\p{L}]{7,}/gu)) { if (n.text[m.index + m[0].length] === '­') continue; words.push({ pos: pos + m.index, w: m[0] }); } return true; });
  words.reverse(); let k = 0; let inserted = 0;
  const next = async () => {
    if (k >= words.length) return toast(inserted ? `Προστέθηκαν ${inserted} προαιρετικά ενωτικά.` : 'Ο χειροκίνητος συλλαβισμός ολοκληρώθηκε.');
    const it = words[k++]; const br = syllableBreaks(it.w); if (!br.length) return next();
    const r = await dialog('Χειροκίνητος συλλαβισμός', `<label>Συλλαβισμός σε:</label><div class="hy-word">${[...it.w].map((c, i) => `${br.includes(i) ? `<button type="button" class="hy-pt" data-i="${i}">-</button>` : ''}<span>${c}</span>`).join('')}</div><p class="muted small">Κάνε κλικ στη θέση όπου θέλεις το ενωτικό.</p>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Όχι', value: 'no' }, { label: 'Ναι', value: 'ok', primary: true }], (d) => { d._at = br[Math.floor(br.length / 2)]; d.querySelectorAll('.hy-pt').forEach((b2) => { b2.classList.toggle('on', +b2.dataset.i === d._at); b2.onclick = () => { d._at = +b2.dataset.i; d.querySelectorAll('.hy-pt').forEach((x) => x.classList.toggle('on', x === b2)); }; }); });
    if (r === 'cancel' || r === '') return;
    if (r === 'ok') { editor.view.dispatch(editor.state.tr.insertText('\u00ad', it.pos + $('#dlg')._at)); inserted++; }
    return next();
  };
  next();
}

export function setCustomSize(wmm, hmm) {
  const px = (mm) => Math.round((mm / 25.4) * 96); const tw = (mm) => Math.round((mm / 25.4) * 1440);
  PAGE_SIZES.Custom = [px(wmm), px(hmm), tw(wmm), tw(hmm)]; state.page.size = 'Custom'; state.page.paperW = wmm; state.page.paperH = hmm;
}
async function customSizeDialog() {
  closeMenus();
  const r = await dialog('Προσαρμοσμένο μέγεθος χαρτιού', `<div class="grid2"><div><label>Πλάτος (cm)</label><input type="number" id="csW" step="0.1" min="2" max="300" value="${((state.page.paperW || 210) / 10).toFixed(1)}"></div><div><label>Ύψος (cm)</label><input type="number" id="csH" step="0.1" min="2" max="300" value="${((state.page.paperH || 297) / 10).toFixed(1)}"></div></div>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; setCustomSize(+$('#csW').value * 10, +$('#csH').value * 10); changeLayout({ size: 'Custom', orientation: 'portrait' }); setDirty(true);
}

/* ---------- περιθώρια ---------- */
function marginsExtras() {
  $('[data-margins="wide"]')?.insertAdjacentHTML('afterend', '<button data-mx="mirror"><b>Κατοπτρικά</b><small>Επάνω/κάτω 2,54 · Εσωτερικά 3,18 · Εξωτερικά 2,54 cm</small></button><button data-mx="o2003"><b>Προεπιλογή Office 2003</b><small>Επάνω/κάτω 2,54 · Αριστερά/δεξιά 3,18 cm</small></button><button data-mx="custom"><b>Προσαρμοσμένα περιθώρια…</b></button>');
  document.addEventListener('click', (e) => {
    const b = e.target.closest('[data-mx]'); if (!b) return; closeMenus(); const cm = (v) => Math.round((v / 2.54) * 96);
    if (b.dataset.mx === 'custom') return commands.pageSetupDialog?.();
    changeLayout({ margins: 'custom', custom: { t: cm(2.54), b: cm(2.54), l: cm(3.18), r: cm(b.dataset.mx === 'mirror' ? 2.54 : 3.18) } });
    if (b.dataset.mx === 'mirror') state.page.setup = { ...(state.page.setup || {}), multi: 'mirror' };
    setDirty(true);
  });
}

/* ---------- αλληλογραφία ---------- */
async function typeNewList() {
  closeMenus(); const { merge, setRecipients } = await import('./mailings.js');
  const DEF = ['Τίτλος', 'Όνομα', 'Επώνυμο', 'Εταιρεία', 'Διεύθυνση', 'Πόλη', 'ΤΚ', 'Χώρα', 'Τηλέφωνο', 'Email'];
  let fields = merge.fields?.length ? [...merge.fields] : [...DEF]; let rows = merge.rows?.length ? merge.rows.map((r) => ({ ...r })) : [Object.fromEntries(fields.map((f) => [f, '']))];
  const r = await dialog('Νέα λίστα διευθύνσεων', `<div class="nl-wrap"><table class="src nl-table" id="nlT"></table></div><div class="ms-row"><button type="button" class="pill sm" id="nlAdd">Νέα καταχώριση</button><button type="button" class="pill sm" id="nlDel">Διαγραφή καταχώρισης</button><button type="button" class="pill sm" id="nlCols">Προσαρμογή στηλών…</button><button type="button" class="pill sm" id="nlFind">Εύρεση…</button></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    let sel = 0;
    const draw = () => { d.querySelector('#nlT').innerHTML = `<thead><tr><th></th>${fields.map((f) => `<th>${escHtml(f)}</th>`).join('')}</tr></thead><tbody>${rows.map((rw, i) => `<tr class="${i === sel ? 'on' : ''}" data-r="${i}"><td>${i + 1}</td>${fields.map((f) => `<td><input data-f="${escHtml(f)}" value="${escHtml(rw[f] ?? '')}"></td>`).join('')}</tr>`).join('')}</tbody>`; };
    d.querySelector('#nlT').addEventListener('input', (e) => { const inp = e.target.closest('[data-f]'); if (!inp) return; rows[+inp.closest('tr').dataset.r][inp.dataset.f] = inp.value; });
    d.querySelector('#nlT').addEventListener('focusin', (e) => { const tr = e.target.closest('tr[data-r]'); if (tr) { sel = +tr.dataset.r; d.querySelectorAll('tr[data-r]').forEach((x) => x.classList.toggle('on', x === tr)); } });
    d.querySelector('#nlAdd').onclick = () => { rows.push(Object.fromEntries(fields.map((f) => [f, '']))); sel = rows.length - 1; draw(); d.querySelector(`tr[data-r="${sel}"] input`)?.focus(); };
    d.querySelector('#nlDel').onclick = () => { if (rows.length > 1) { rows.splice(sel, 1); sel = Math.max(0, sel - 1); draw(); } };
    d.querySelector('#nlCols').onclick = () => { const v = prompt('Στήλες (χωρισμένες με κόμμα):', fields.join(', ')); if (!v) return; const nf = v.split(',').map((x) => x.trim()).filter(Boolean); rows = rows.map((rw) => Object.fromEntries(nf.map((f) => [f, rw[f] ?? '']))); fields = nf; draw(); };
    d.querySelector('#nlFind').onclick = () => { const q = (prompt('Εύρεση:') || '').toLowerCase(); if (!q) return; const i = rows.findIndex((rw, k) => k > sel && Object.values(rw).some((v) => String(v).toLowerCase().includes(q))); const j = i >= 0 ? i : rows.findIndex((rw) => Object.values(rw).some((v) => String(v).toLowerCase().includes(q))); if (j >= 0) { sel = j; draw(); d.querySelector(`tr[data-r="${j}"] input`)?.focus(); } else toast('Δεν βρέθηκε.'); };
    draw(); d._get = () => ({ fields, rows });
  });
  if (r !== 'ok') return;
  const { fields: F, rows: R } = $('#dlg')._get(); const clean = R.filter((rw) => Object.values(rw).some((v) => String(v).trim()));
  setRecipients([F, ...clean.map((rw) => F.map((f) => rw[f] ?? ''))]);
  if (await dialog('Αποθήκευση λίστας', '<p>Να αποθηκευτεί η λίστα διευθύνσεων ως αρχείο (.csv) για μελλοντική χρήση;</p>', [{ label: 'Όχι', value: 'no' }, { label: 'Αποθήκευση…', value: 'ok', primary: true }]) === 'ok') {
    const csv = '﻿' + [F, ...clean.map((rw) => F.map((f) => rw[f] ?? ''))].map((rw) => rw.map((x) => (/[;"\n]/.test(String(x)) ? `"${String(x).replace(/"/g, '""')}"` : x)).join(';')).join('\r\n');
    await P.saveFile(new TextEncoder().encode(csv), { suggestedName: 'Λίστα διευθύνσεων.csv' });
  }
}
const ENVS = { DL: [110, 220, 'DL (110 × 220 mm)'], C5: [162, 229, 'C5 (162 × 229 mm)'], C4: [229, 324, 'C4 (229 × 324 mm)'], C6: [114, 162, 'C6 (114 × 162 mm)'], '10': [104.8, 241.3, 'Αρ. 10 (4⅛ × 9½ in)'], B5: [176, 250, 'B5 (176 × 250 mm)'] };
async function envelopesDialog() {
  closeMenus(); const { merge } = await import('./mailings.js');
  const r = await dialog('Φάκελοι', `<div class="grid2"><div><label>Διεύθυνση παράδοσης</label><textarea id="ev2To" rows="5">${merge.rows?.length ? '(από τη λίστα παραληπτών)' : ''}</textarea></div><div><label>Διεύθυνση αποστολέα</label><textarea id="ev2From" rows="5">${escHtml(store.get('userAddress', '') || store.get('user', ''))}</textarea><label class="tg"><input type="checkbox" id="ev2Omit"> Παράλειψη</label></div></div>
    <div class="grid3"><div><label>Μέγεθος φακέλου</label><select id="ev2Size">${Object.entries(ENVS).map(([k, v]) => `<option value="${k}">${v[2]}</option>`).join('')}</select></div><div><label>Γραμματοσειρά παράδοσης</label><input type="text" id="ev2Font" list="defaultFontList" value="Calibri"> <input type="number" id="ev2Fs" value="12" style="width:52px"> pt</div><div><label>Θέση παράδοσης από αριστερά / επάνω (cm)</label><input type="number" id="ev2X" step="0.1" value="10"> <input type="number" id="ev2Y" step="0.1" value="5" style="width:60px"></div></div>
    <label>Τροφοδοσία</label><select id="ev2Feed"><option>Οριζόντια, στο κέντρο, όψη προς τα επάνω</option><option>Οριζόντια, αριστερά, όψη προς τα κάτω</option><option>Κατακόρυφα, στο κέντρο</option></select>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Προσθήκη στο έγγραφο', value: 'add' }, { label: 'Εκτύπωση', value: 'print' }, { label: 'Νέο έγγραφο', value: 'ok', primary: true }]);
  if (!['ok', 'add', 'print'].includes(r)) return;
  const [h, w] = ENVS[$('#ev2Size').value]; const from = $('#ev2Omit').checked ? [] : $('#ev2From').value.split('\n'); const font = $('#ev2Font').value; const fs = +$('#ev2Fs').value || 12;
  const x = +$('#ev2X').value; const y = +$('#ev2Y').value; store.set('userAddress', $('#ev2From').value);
  const toList = merge.rows?.length && $('#ev2To').value.startsWith('(') ? merge.rows.filter((rw) => !rw._off).map((rw) => merge.fields.slice(0, 7).map((f) => rw[f]).filter(Boolean)) : [$('#ev2To').value.split('\n')];
  const lines = (arr, st) => `<p style="${st}">${arr.map(escHtml).join('<br>')}</p>`;
  const one = (to) => `${from.length ? lines(from, 'margin:0;font-size:10pt') : ''}<p style="margin-top:${Math.max(0, y - 2.5)}cm;margin-left:${x - 1}cm;font-family:'${escHtml(font)}';font-size:${fs}pt">${to.map(escHtml).join('<br>')}</p>`;
  const html = toList.map(one).join('<div class="page-break"></div>');
  if (r === 'add') { editor.chain().focus().insertContentAt(0, html + '<div class="page-break"></div>').run(); toast('Ο φάκελος προστέθηκε στην αρχή του εγγράφου (ως ξεχωριστή σελίδα).'); return; }
  const { confirmDiscard } = await import('./file.js'); if (!(await confirmDiscard())) return;
  const { defaultPage } = await import('../app/context.js'); const { applyPage } = await import('./page.js');
  state.page = { ...defaultPage(), orientation: 'portrait', margins: 'custom', custom: { t: 38, b: 38, l: 38, r: 38 } }; setCustomSize(w, h);
  editor.commands.setContent(html); applyPage(); setDocName('Φάκελος.docx', null); setDirty(true);
  if (r === 'print') commands.print?.();
}
const LABELS = { custom: ['Προσαρμοσμένη', 3, 8, 63.5, 33.9, 7.2, 15.1, 2.5, 0], L7160: ['Avery L7160 (21 ανά φύλλο)', 3, 7, 63.5, 38.1, 7.2, 15.1, 2.5, 0], L7163: ['Avery L7163 (14 ανά φύλλο)', 2, 7, 99.1, 38.1, 4.6, 15.1, 2.5, 0], L7159: ['Avery L7159 (24 ανά φύλλο)', 3, 8, 63.5, 33.9, 7.2, 12.9, 2.5, 0], L7161: ['Avery L7161 (18 ανά φύλλο)', 3, 6, 63.5, 46.6, 7.2, 8.8, 2.5, 0], L7165: ['Avery L7165 (8 ανά φύλλο)', 2, 4, 99.1, 67.7, 4.6, 13.1, 2.5, 0], L7173: ['Avery L7173 (10 ανά φύλλο)', 2, 5, 99.1, 57, 4.6, 6, 2.5, 0], '3474': ['Avery 3474 (24 ανά φύλλο)', 3, 8, 70, 37, 0, 0, 0, 0], '3422': ['Avery 3422 (24 ανά φύλλο)', 3, 8, 70, 35, 0, 8.5, 0, 0], L7651: ['Avery L7651 (65 ανά φύλλο)', 5, 13, 38.1, 21.2, 4.7, 10.7, 2.5, 0] };
async function labelsDialog() {
  closeMenus(); const { merge } = await import('./mailings.js');
  const r = await dialog('Ετικέτες', `<label>Διεύθυνση / κείμενο</label><textarea id="lb2T" rows="4">${merge.rows?.length ? '(από τη λίστα παραληπτών)' : escHtml(store.get('userAddress', ''))}</textarea>
    <div class="grid2"><div><label>Προμηθευτής / κωδικός</label><select id="lb2V">${Object.entries(LABELS).map(([k, v]) => `<option value="${k}">${v[0]}</option>`).join('')}</select></div><div class="lb-dims"><label>Διαστάσεις (mm): στήλες × γραμμές, πλάτος × ύψος, περιθ. αριστερά/επάνω, απόσταση</label><div class="ms-row"><input type="number" id="lbC2" style="width:44px">×<input type="number" id="lbR2" style="width:44px"> <input type="number" id="lbW2" step="0.1" style="width:60px">×<input type="number" id="lbH2" step="0.1" style="width:60px"> <input type="number" id="lbML" step="0.1" style="width:52px"> <input type="number" id="lbMT" step="0.1" style="width:52px"> <input type="number" id="lbG" step="0.1" style="width:48px"></div></div></div>
    <label class="tg"><input type="radio" name="lbFull" value="full" checked> Ολόκληρη σελίδα με την ίδια ετικέτα</label> <label class="tg"><input type="radio" name="lbFull" value="one"> Μία ετικέτα: γραμμή <input type="number" id="lbRow" min="1" value="1" style="width:44px"> στήλη <input type="number" id="lbCol" min="1" value="1" style="width:44px"></label>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εκτύπωση', value: 'print' }, { label: 'Νέο έγγραφο', value: 'ok', primary: true }], (d) => {
    const fill = () => { const v = LABELS[d.querySelector('#lb2V').value]; ['lbC2', 'lbR2', 'lbW2', 'lbH2', 'lbML', 'lbMT', 'lbG'].forEach((id, i) => { d.querySelector('#' + id).value = v[i + 1]; }); };
    d.querySelector('#lb2V').addEventListener('change', fill); fill();
  });
  if (r !== 'ok' && r !== 'print') return;
  const C = +$('#lbC2').value; const R = +$('#lbR2').value; const W = +$('#lbW2').value; const H = +$('#lbH2').value; const ML = +$('#lbML').value; const MT = +$('#lbMT').value; const G = +$('#lbG').value;
  const txt = $('#lb2T').value; const one = document.querySelector('input[name="lbFull"]:checked').value === 'one';
  let items;
  if (merge.rows?.length && txt.startsWith('(')) items = merge.rows.filter((rw) => !rw._off).map((rw) => merge.fields.slice(0, 7).map((f) => rw[f]).filter(Boolean).join('\n'));
  else if (one) { items = Array(C * R).fill(''); items[(+$('#lbRow').value - 1) * C + (+$('#lbCol').value - 1)] = txt; } else items = Array(C * R).fill(txt);
  const pages = []; for (let i = 0; i < items.length; i += C * R) pages.push(items.slice(i, i + C * R));
  const cell = (t) => `<td style="width:${W}mm;height:${H}mm;vertical-align:middle;padding:0 3mm"><p style="margin:0">${escHtml(t || '').replace(/\n/g, '<br>')}</p></td>`;
  const html = pages.map((pg) => { const rows = []; for (let i = 0; i < C * R; i += C) rows.push(Array.from({ length: C }, (_, k) => cell(pg[i + k]))); return `<table data-tborder="none" style="border-spacing:${G}mm 0"><tbody>${rows.map((rw) => `<tr data-rheight="${H}">${rw.join('')}</tr>`).join('')}</tbody></table>`; }).join('<div class="page-break"></div>');
  const { confirmDiscard } = await import('./file.js'); if (!(await confirmDiscard())) return;
  const { defaultPage } = await import('../app/context.js'); const { applyPage } = await import('./page.js');
  const px = (mm) => Math.round((mm / 25.4) * 96);
  state.page = { ...defaultPage(), margins: 'custom', custom: { t: px(MT), b: 0, l: px(ML), r: 0 } };
  editor.commands.setContent(html); applyPage(); setDocName('Ετικέτες.docx', null); setDirty(true);
  if (r === 'print') commands.print?.();
}

export function init() {
  // ζωγραφική σελίδας μετά από κάθε applyDesign
  const wrap = (fn) => (...a) => { const r = fn(...a); try { paintPage(); applyLineNums(); applyHyphenCss(); } catch (e) { console.warn(e); } return r; };
  for (const k of Object.keys(commands)) if (/^(wm|pageColor|pborder|lineNumbers|hyphenation|theme)/.test(k)) commands[k] = wrap(commands[k]);
  editor.on('update', () => { clearTimeout(init.t); init.t = setTimeout(() => { try { if (D().lineNumbers) applyLineNums(); paintPage(); } catch { /* */ } }, 600); });
  window.addEventListener('doc-opened', () => setTimeout(() => { paintPage(); applyLineNums(); applyHyphenCss(); }, 300));
  new MutationObserver(() => { if (D().wmImg || D().pageFill || D().pageBorderCfg || D().wmCfg) paintPage(); }).observe(editor.view.dom, { attributes: true, attributeFilter: ['style'] });
  $('#watermarkMenu [data-wm="custom"]')?.setAttribute('data-cmd', 'watermarkDialog'); $('#watermarkMenu [data-wm="custom"]')?.removeAttribute('data-wm');
  $('#pageColorMenu')?.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div><button class="sm-wide" data-cmd="fillEffects">Εφέ γεμίσματος…</button>');
  $('#columnsMenu')?.insertAdjacentHTML('beforeend', '<button data-cmd="columnsDialog">Περισσότερες στήλες…</button>');
  marginsExtras();
  Object.assign(commands, { watermarkDialog, fillEffects, pageBordersDialog, columnsDialog, lineNumbersDialog, hyphenationDialog, typeRecipients: typeNewList, envelopes: envelopesDialog, labels: labelsDialog, customPaperSize: customSizeDialog });
  document.querySelector('[data-psize="A4"]')?.parentElement?.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div><button data-cmd="customPaperSize">Προσαρμοσμένο μέγεθος χαρτιού…</button>');
  // κουμπιά επιλογών δίπλα στους αριθμούς γραμμών/συλλαβισμό
  $('[data-cmd="lineNumbers"]')?.addEventListener('contextmenu', (e) => { e.preventDefault(); lineNumbersDialog(); });
  $('[data-cmd="hyphenation"]')?.addEventListener('contextmenu', (e) => { e.preventDefault(); hyphenationDialog(); });
  $('[data-cmd="hyphenation"]')?.insertAdjacentHTML('afterend', '<button class="btn lbl" data-cmd="hyphenationDialog"><i data-lucide="settings-2"></i><span>Επιλογές συλλαβισμού</span></button><button class="btn lbl" data-cmd="lineNumbersDialog"><i data-lucide="list-ordered"></i><span>Επιλογές αριθμών γραμμών</span></button>');
  $('#pageBorderMenu')?.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div><button data-cmd="pageBordersDialog">Περιγράμματα σελίδας…</button>');
  if (!$('#pageBorderMenu')) commands.pageBorderMenu = pageBordersDialog;
}
