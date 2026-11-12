// Καρτέλα «Διάταξη σελίδας», «Διαμόρφωση σελίδας», αλλαγές σελίδας, εκτύπωση (προεπισκόπηση + εκτυπωτής) και εξαγωγή PDF.
import { S, $, $$, sheet, lastRange, toast, on, emit, commands } from './state.js';
import { render, onPaneDraw, geom } from './grid.js';
import { dialog } from './dialogs.js';
import { registerMenu } from './menus.js';
import { icons } from './icons.js';
import { PAPERS, MARGINS, DEFAULT_PAGE, pageSetup, pageSize, HF_PRESETS, hfRuns } from '../core/print.js';
import { makeJob, drawPage, fontFamilies, printAreaOf, printTitlesOf, refsOf } from '../print/render.js';
import { colName, quoteSheet, MAX_ROWS, MAX_COLS, parseRange } from '../engine/address.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const qs = () => quoteSheet(sheet().name);
const refText = (g) => (g.c1 === 0 && g.c2 === MAX_COLS - 1 ? `$${g.r1 + 1}:$${g.r2 + 1}` : g.r1 === 0 && g.r2 === MAX_ROWS - 1 ? `$${colName(g.c1)}:$${colName(g.c2)}` : `$${colName(g.c1)}$${g.r1 + 1}` + (g.r1 === g.r2 && g.c1 === g.c2 ? '' : `:$${colName(g.c2)}$${g.r2 + 1}`));
let ver = 0; on('changed', () => { ver++; });

/* ---------- ρυθμίσεις με αναίρεση ---------- */
/** fn(page) αλλάζει τις ρυθμίσεις του φύλλου (sheet.props.page). */
export function setPage(label, fn, si = S.si) {
  S.doc.part(label, si, 'props', () => { const p = S.wb.sheets[si].props; const cur = pageSetup(S.wb.sheets[si]); fn(cur); p.page = cur; }, snapSel());
  S.showBreaks = true; ver++; render(); refreshTab(); emit('pageSetup');
}
function setName(label, name, formula) {
  const si = S.si; S.doc.structural(label, () => { if (formula) S.wb.defineName(name, formula, si); else S.wb.deleteName(name, si); });
  S.showBreaks = true; ver++; render(); refreshTab();
}
export const setPrintArea = () => { const refs = S.sel.ranges.map((g) => `${qs()}!${refText(g)}`).join(','); setName('Περιοχή εκτύπωσης', '_xlnm.Print_Area', refs); };
export const addToPrintArea = () => { const cur = S.wb.names.get(S.si + '!_xlnm.print_area')?.formula; const add = S.sel.ranges.map((g) => `${qs()}!${refText(g)}`).join(','); setName('Προσθήκη στην περιοχή εκτύπωσης', '_xlnm.Print_Area', cur ? cur + ',' + add : add); };
export const clearPrintArea = () => setName('Απαλοιφή περιοχής εκτύπωσης', '_xlnm.Print_Area', null);
export function insertBreak() {
  const r = S.sel.r; const c = S.sel.c; const g = lastRange(); const fullRow = g.c1 === 0 && g.c2 === MAX_COLS - 1; const fullCol = g.r1 === 0 && g.r2 === MAX_ROWS - 1;
  S.doc.part('Εισαγωγή αλλαγής σελίδας', S.si, 'props', () => { const p = sheet().props; const rb = new Set(p.rowBreaks || []); const cb = new Set(p.colBreaks || []); if (!fullCol && r > 0) rb.add(r); if (!fullRow && c > 0) cb.add(c); p.rowBreaks = [...rb].sort((a, b) => a - b); p.colBreaks = [...cb].sort((a, b) => a - b); }, snapSel());
  S.showBreaks = true; ver++; render();
}
export function removeBreak() {
  const r = S.sel.r; const c = S.sel.c;
  S.doc.part('Κατάργηση αλλαγής σελίδας', S.si, 'props', () => { const p = sheet().props; p.rowBreaks = (p.rowBreaks || []).filter((x) => x !== r); p.colBreaks = (p.colBreaks || []).filter((x) => x !== c); }, snapSel());
  ver++; render();
}
export function resetBreaks() { S.doc.part('Επαναφορά όλων των αλλαγών σελίδας', S.si, 'props', () => { const p = sheet().props; delete p.rowBreaks; delete p.colBreaks; }, snapSel()); ver++; render(); }

/* ---------- διάλογος «Διαμόρφωση σελίδας» ---------- */
const IN_CM = 2.54; const cm = (inch) => (Math.round(inch * IN_CM * 100) / 100).toString().replace('.', ',');
const inch = (s) => { const v = parseFloat(String(s).replace(',', '.')); return Number.isFinite(v) && v >= 0 ? v / IN_CM : null; };
export async function pageSetupDialog(tab = 'page') {
  const ps = pageSetup(sheet()); const area = S.wb.names.get(S.si + '!_xlnm.print_area')?.formula || ''; const titles = printTitlesOf(S.wb, S.si);
  const hfSel = (name, cur) => `<select data-hf="${name}">${HF_PRESETS.map(([v, l]) => `<option value="${esc(v)}"${(cur.c === v && !cur.l && !cur.r) ? ' selected' : ''}>${esc(l)}</option>`).join('')}${(cur.l || cur.r || !HF_PRESETS.some(([v]) => v === cur.c)) ? '<option value="__custom" selected>(προσαρμοσμένο)</option>' : ''}</select>`;
  const hfBox = (name, cur) => `<div class="ps-hf"><label>Αριστερά<input name="${name}L" value="${esc(cur.l)}"></label><label>Κέντρο<input name="${name}C" value="${esc(cur.c)}"></label><label>Δεξιά<input name="${name}R" value="${esc(cur.r)}"></label></div>`;
  const r = await dialog({
    title: 'Διαμόρφωση σελίδας', width: '560px',
    body: `<div class="ps-tabs"><button type="button" data-t="page">Σελίδα</button><button type="button" data-t="margins">Περιθώρια</button><button type="button" data-t="hf">Κεφαλίδα/Υποσέλιδο</button><button type="button" data-t="sheet">Φύλλο</button></div>
    <div class="ps-pane" data-p="page">
      <div class="fc-lbl">Προσανατολισμός</div><div class="cf-row"><label class="rad"><input type="radio" name="orient" value="portrait"${ps.orientation !== 'landscape' ? ' checked' : ''}> Κατακόρυφος</label><label class="rad"><input type="radio" name="orient" value="landscape"${ps.orientation === 'landscape' ? ' checked' : ''}> Οριζόντιος</label></div>
      <div class="fc-lbl">Κλιμάκωση</div>
      <div class="cf-row"><label class="rad"><input type="radio" name="fitMode" value="scale"${ps.fitW == null && ps.fitH == null ? ' checked' : ''}> Ρύθμιση στο</label><input name="scale" type="number" min="10" max="400" value="${ps.scale || 100}" style="width:70px"> % του κανονικού μεγέθους</div>
      <div class="cf-row"><label class="rad"><input type="radio" name="fitMode" value="fit"${ps.fitW != null || ps.fitH != null ? ' checked' : ''}> Προσαρμογή σε</label><input name="fitW" type="number" min="0" max="999" value="${ps.fitW ?? 1}" style="width:56px"> σελίδες πλάτος επί <input name="fitH" type="number" min="0" max="999" value="${ps.fitH ?? (ps.fitW != null ? 0 : 1)}" style="width:56px"> ύψος <span class="fc-note">(0 = αυτόματα)</span></div>
      <label>Μέγεθος χαρτιού:<select name="paper">${Object.entries(PAPERS).map(([k, p]) => `<option value="${k}"${ps.paper === k ? ' selected' : ''}>${p.name}</option>`).join('')}</select></label>
      <label>Αριθμός πρώτης σελίδας:<input name="first" value="${ps.firstPage ?? 'Αυτόματα'}" style="width:110px"></label>
    </div>
    <div class="ps-pane" data-p="margins" hidden><div class="fc-note">Σε εκατοστά.</div>
      <div class="ps-margins"><label>Επάνω<input name="mt" value="${cm(ps.margins.t)}"></label><label>Κεφαλίδα<input name="mh" value="${cm(ps.margins.h)}"></label><label>Αριστερά<input name="ml" value="${cm(ps.margins.l)}"></label><label>Δεξιά<input name="mr" value="${cm(ps.margins.r)}"></label><label>Κάτω<input name="mb" value="${cm(ps.margins.b)}"></label><label>Υποσέλιδο<input name="mf" value="${cm(ps.margins.f)}"></label></div>
      <div class="fc-lbl">Κεντράρισμα στη σελίδα</div><div class="cf-row"><label class="rad"><input type="checkbox" name="centerH"${ps.centerH ? ' checked' : ''}> Οριζόντια</label><label class="rad"><input type="checkbox" name="centerV"${ps.centerV ? ' checked' : ''}> Κατακόρυφα</label></div>
    </div>
    <div class="ps-pane" data-p="hf" hidden>
      <label>Κεφαλίδα:${hfSel('header', ps.header)}</label>${hfBox('hd', ps.header)}
      <label>Υποσέλιδο:${hfSel('footer', ps.footer)}</label>${hfBox('ft', ps.footer)}
      <div class="fc-note">Κωδικοί: &amp;P σελίδα, &amp;N σύνολο σελίδων, &amp;D ημερομηνία, &amp;T ώρα, &amp;F αρχείο, &amp;A φύλλο, &amp;B έντονα, &amp;I πλάγια, &amp;14 μέγεθος.</div>
    </div>
    <div class="ps-pane" data-p="sheet" hidden>
      <label>Περιοχή εκτύπωσης:<input name="area" value="${esc(area)}" spellcheck="false" placeholder="π.χ. $A$1:$F$40"></label>
      <div class="fc-lbl">Εκτύπωση τίτλων</div>
      <label>Γραμμές προς επανάληψη στην κορυφή:<input name="tRows" value="${titles.rows ? `$${titles.rows[0] + 1}:$${titles.rows[1] + 1}` : ''}" spellcheck="false" placeholder="π.χ. $1:$1"></label>
      <label>Στήλες προς επανάληψη στα αριστερά:<input name="tCols" value="${titles.cols ? `$${colName(titles.cols[0])}:$${colName(titles.cols[1])}` : ''}" spellcheck="false" placeholder="π.χ. $A:$A"></label>
      <div class="fc-lbl">Εκτύπωση</div><div class="cf-row"><label class="rad"><input type="checkbox" name="grid"${ps.gridlines ? ' checked' : ''}> Γραμμές πλέγματος</label><label class="rad"><input type="checkbox" name="heads"${ps.headings ? ' checked' : ''}> Επικεφαλίδες γραμμών και στηλών</label></div>
      <div class="fc-lbl">Σειρά σελίδων</div><div class="cf-row"><label class="rad"><input type="radio" name="order" value="down"${ps.order !== 'over' ? ' checked' : ''}> Προς τα κάτω, μετά δεξιά</label><label class="rad"><input type="radio" name="order" value="over"${ps.order === 'over' ? ' checked' : ''}> Δεξιά, μετά προς τα κάτω</label></div>
    </div>`,
    onOpen: (d) => {
      const show = (t) => { d.querySelectorAll('.ps-tabs button').forEach((b) => b.classList.toggle('on', b.dataset.t === t)); d.querySelectorAll('.ps-pane').forEach((p) => { p.hidden = p.dataset.p !== t; }); };
      d.querySelector('.ps-tabs').addEventListener('click', (e) => { const b = e.target.closest('[data-t]'); if (b) show(b.dataset.t); }); show(tab);
      d.querySelectorAll('[data-hf]').forEach((sel) => sel.addEventListener('change', () => { if (sel.value === '__custom') return; const p = sel.dataset.hf === 'header' ? 'hd' : 'ft'; d.querySelector(`[name=${p}L]`).value = ''; d.querySelector(`[name=${p}C]`).value = sel.value; d.querySelector(`[name=${p}R]`).value = ''; }));
      for (const n of ['scale']) d.querySelector(`[name=${n}]`).addEventListener('input', () => { d.querySelector('[name=fitMode][value=scale]').checked = true; });
      for (const n of ['fitW', 'fitH']) d.querySelector(`[name=${n}]`).addEventListener('input', () => { d.querySelector('[name=fitMode][value=fit]').checked = true; });
    },
  });
  if (!r) return;
  // επικύρωση αναφορών
  const parseRefs = (t, kind) => { if (!t.trim()) return []; const out = []; for (const part of t.split(/[,;]/)) { const m = /^(?:(?:'(?:[^']|'')+'|[^!]+)!)?(.+)$/.exec(part.trim()); const g = m && parseRange(m[1].replace(/\$/g, '').toUpperCase()); if (!g) return null; if (kind === 'rows' && !(g.c1 === 0 && g.c2 === MAX_COLS - 1)) return null; if (kind === 'cols' && !(g.r1 === 0 && g.r2 === MAX_ROWS - 1)) return null; out.push(g); } return out; };
  const areaG = parseRefs(r.area); const rowsG = parseRefs(r.tRows, 'rows'); const colsG = parseRefs(r.tCols, 'cols');
  if (!areaG || !rowsG || !colsG) { toast('Μη έγκυρη αναφορά (περιοχή εκτύπωσης ή τίτλοι).'); return; }
  const keepM = (v, k) => (String(v).trim() === cm(ps.margins[k]) ? ps.margins[k] : inch(v)); // αμετάβλητο πεδίο: η αρχική τιμή σε ίντσες
  const m = { t: keepM(r.mt, 't'), b: keepM(r.mb, 'b'), l: keepM(r.ml, 'l'), r: keepM(r.mr, 'r'), h: keepM(r.mh, 'h'), f: keepM(r.mf, 'f') };
  if (Object.values(m).some((v) => v == null)) { toast('Μη έγκυρα περιθώρια.'); return; }
  const si = S.si;
  S.doc.structural('Διαμόρφωση σελίδας', () => {
    const p = S.wb.sheets[si].props; const cur = pageSetup(S.wb.sheets[si]);
    cur.orientation = r.orient; cur.paper = r.paper; cur.margins = m; cur.centerH = !!r.centerH; cur.centerV = !!r.centerV;
    if (r.fitMode === 'fit') { cur.fitW = Math.max(0, +r.fitW || 0); cur.fitH = Math.max(0, +r.fitH || 0); if (!cur.fitW && !cur.fitH) cur.fitW = 1; cur.scale = 100; } else { cur.fitW = null; cur.fitH = null; cur.scale = Math.max(10, Math.min(400, +r.scale || 100)); }
    if (cur.fitW === 0) cur.fitW = null; if (cur.fitH === 0) cur.fitH = null; if (r.fitMode === 'fit' && cur.fitW == null && cur.fitH == null) cur.fitW = 1;
    cur.firstPage = /^\d+$/.test(String(r.first).trim()) ? +r.first : null;
    cur.header = { l: r.hdL, c: r.hdC, r: r.hdR }; cur.footer = { l: r.ftL, c: r.ftC, r: r.ftR };
    cur.gridlines = !!r.grid; cur.headings = !!r.heads; cur.order = r.order === 'over' ? 'over' : 'down';
    p.page = cur;
    const name = (g) => `${qs()}!${refText(g)}`;
    if (areaG.length) S.wb.defineName('_xlnm.Print_Area', areaG.map(name).join(','), si); else if (S.wb.names.has(si + '!_xlnm.print_area')) S.wb.deleteName('_xlnm.Print_Area', si);
    const t = [...rowsG.slice(0, 1), ...colsG.slice(0, 1)].map(name).join(',');
    if (t) S.wb.defineName('_xlnm.Print_Titles', t, si); else if (S.wb.names.has(si + '!_xlnm.print_titles')) S.wb.deleteName('_xlnm.Print_Titles', si);
  });
  S.showBreaks = true; ver++; render(); refreshTab();
}

/* ---------- καρτέλα «Διάταξη σελίδας» ---------- */
registerMenu('plMargins', () => { const ps = pageSetup(sheet()); return [...Object.entries(MARGINS).map(([k, m]) => ({ label: `${m.name} — επάνω ${cm(m.t)} · κάτω ${cm(m.b)} · αριστερά ${cm(m.l)} · δεξιά ${cm(m.r)} εκ.`, icon: Math.abs(ps.margins.l - m.l) < 0.01 && Math.abs(ps.margins.t - m.t) < 0.01 ? 'check' : undefined, fn: () => setPage('Περιθώρια', (p) => { const { name, ...mm } = m; void name; p.margins = mm; }) })), '-', { label: 'Προσαρμοσμένα περιθώρια…', fn: () => pageSetupDialog('margins') }]; });
registerMenu('plOrient', () => { const o = pageSetup(sheet()).orientation; return [{ label: 'Κατακόρυφος', icon: o !== 'landscape' ? 'check' : 'rectangle-vertical', fn: () => setPage('Προσανατολισμός', (p) => { p.orientation = 'portrait'; }) }, { label: 'Οριζόντιος', icon: o === 'landscape' ? 'check' : 'rectangle-horizontal', fn: () => setPage('Προσανατολισμός', (p) => { p.orientation = 'landscape'; }) }]; });
registerMenu('plSize', () => { const cur = pageSetup(sheet()).paper; return [...Object.entries(PAPERS).map(([k, p]) => ({ label: p.name, icon: cur === k ? 'check' : undefined, fn: () => setPage('Μέγεθος χαρτιού', (x) => { x.paper = k; }) })), '-', { label: 'Περισσότερα μεγέθη χαρτιού…', fn: () => pageSetupDialog('page') }]; });
registerMenu('plArea', () => [{ label: 'Ορισμός περιοχής εκτύπωσης', fn: setPrintArea }, { label: 'Προσθήκη στην περιοχή εκτύπωσης', disabled: !S.wb.names.has(S.si + '!_xlnm.print_area'), fn: addToPrintArea }, { label: 'Απαλοιφή περιοχής εκτύπωσης', disabled: !S.wb.names.has(S.si + '!_xlnm.print_area'), fn: clearPrintArea }]);
registerMenu('plBreaks', () => [{ label: 'Εισαγωγή αλλαγής σελίδας', fn: insertBreak }, { label: 'Κατάργηση αλλαγής σελίδας', fn: removeBreak }, { label: 'Επαναφορά όλων των αλλαγών σελίδας', fn: resetBreaks }]);
export function refreshTab() {
  if (!S.wb) return; const ps = pageSetup(sheet());
  const set = (id, v) => { const el = $(id); if (el && document.activeElement !== el) el.value = v; };
  set('#plFitW', ps.fitW == null ? (ps.fitH != null ? '0' : '') : String(ps.fitW)); set('#plFitH', ps.fitH == null ? (ps.fitW != null ? '0' : '') : String(ps.fitH)); set('#plScale', ps.fitW != null || ps.fitH != null ? '' : String(ps.scale || 100));
  const sc = $('#plScale'); if (sc) sc.disabled = ps.fitW != null || ps.fitH != null;
  const chk = (id, v) => { const el = $(id); if (el) el.checked = !!v; };
  chk('#plGridPrint', ps.gridlines); chk('#plHeadPrint', ps.headings); chk('#plGridView', S.showGrid); chk('#plHeadView', S.showHead); chk('#chkBreaks', S.showBreaks);
  $('#viewBreakPrev')?.classList.toggle('on', !!S.breakPreview); $('#viewNormal')?.classList.toggle('on', !S.breakPreview);
}
on('sheetChanged', refreshTab); on('pageSetup', refreshTab);
export function initPageLayoutTab() {
  const fit = () => { const v = (x) => (x === '' || x === '0' ? null : Math.max(1, +x || 1)); const w = v($('#plFitW').value); const h = v($('#plFitH').value); setPage('Προσαρμογή', (p) => { p.fitW = w; p.fitH = h; if (w != null || h != null) p.scale = 100; }); };
  $('#plFitW')?.addEventListener('change', fit); $('#plFitH')?.addEventListener('change', fit);
  $('#plScale')?.addEventListener('change', (e) => { const v = Math.max(10, Math.min(400, +e.target.value || 100)); setPage('Κλίμακα', (p) => { p.scale = v; p.fitW = null; p.fitH = null; }); });
  $('#plGridPrint')?.addEventListener('change', (e) => setPage('Εκτύπωση γραμμών πλέγματος', (p) => { p.gridlines = e.target.checked; }));
  $('#plHeadPrint')?.addEventListener('change', (e) => setPage('Εκτύπωση επικεφαλίδων', (p) => { p.headings = e.target.checked; }));
  $('#plGridView')?.addEventListener('change', () => { $('#chkGrid')?.click(); refreshTab(); });
  $('#plHeadView')?.addEventListener('change', () => { $('#chkHeadings')?.click(); refreshTab(); });
  $('#chkBreaks')?.addEventListener('change', (e) => { S.showBreaks = e.target.checked; render(); });
  refreshTab();
}

/* ---------- αλλαγές σελίδας στο πλέγμα ---------- */
let cache = { key: null, job: null };
function jobForView() {
  const sh = sheet(); const key = `${ver}|${S.si}|${JSON.stringify(sh.props.page || null)}|${(sh.props.rowBreaks || []).join()}|${(sh.props.colBreaks || []).join()}`;
  if (cache.key !== key) { cache = { key, job: makeJob(S.wb, { what: 'sheet', si: S.si }) }; }
  return cache.job;
}
onPaneDraw(({ ctx, z, rectIn, p }) => {
  if (!S.wb || !(S.showBreaks || S.breakPreview)) return; const job = jobForView(); if (!job.pages.length) return;
  const sh = sheet(); const manualR = new Set(sh.props.rowBreaks || []); const manualC = new Set(sh.props.colBreaks || []);
  ctx.save();
  if (S.breakPreview) { // εκτός περιοχής εκτύπωσης: γκρι
    ctx.beginPath(); ctx.rect(p.x, p.y, p.w, p.h); for (const part of job.parts) { const a = part.area; const ra = rectIn(a.r1, a.c1, a.r2, a.c2); if (ra) ctx.rect(ra.x, ra.y, ra.w, ra.h); }
    ctx.fillStyle = 'rgba(128,128,128,0.35)'; ctx.fill('evenodd');
  }
  for (const part of job.parts) {
    const a = part.area; const ra = rectIn(a.r1, a.c1, a.r2, a.c2);
    if (S.breakPreview && ra) { ctx.strokeStyle = '#2b5fd9'; ctx.lineWidth = 3; ctx.setLineDash([]); ctx.strokeRect(ra.x + 1, ra.y + 1, ra.w - 2, ra.h - 2); }
    part.pag.pages.forEach((pg, i) => {
      const rc = rectIn(pg.r1, pg.c1, pg.r2, pg.c2); if (!rc) return;
      if (S.breakPreview) { ctx.fillStyle = 'rgba(120,130,150,0.28)'; ctx.font = `bold ${Math.max(10, Math.round(Math.min(48 * z, rc.w / 4.5)))}px Calibri, Carlito, sans-serif`; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(`Σελίδα ${job.pages.findIndex((x) => x.pg === pg) + 1}`, rc.x + rc.w / 2, rc.y + rc.h / 2); }
    });
    const line = (x1, y1, x2, y2, manual) => { ctx.strokeStyle = S.breakPreview ? '#2b5fd9' : '#555'; ctx.lineWidth = S.breakPreview ? (manual ? 3 : 2) : manual ? 1.5 : 1; ctx.setLineDash(manual ? [] : S.breakPreview ? [8, 4] : [3, 3]); ctx.beginPath(); ctx.moveTo(x1, y1); ctx.lineTo(x2, y2); ctx.stroke(); };
    for (const [c1, c2] of part.pag.cols.slice(0, -1)) { void c1; const rc = rectIn(a.r1, c2, a.r2, c2); if (rc) line(rc.x + rc.w, rc.y, rc.x + rc.w, rc.y + rc.h, manualC.has(c2 + 1)); }
    for (const [r1, r2] of part.pag.rows.slice(0, -1)) { void r1; const rc = rectIn(r2, a.c1, r2, a.c2); if (rc) line(rc.x, rc.y + rc.h, rc.x + rc.w, rc.y + rc.h, manualR.has(r2 + 1)); }
  }
  ctx.restore();
});

/* ---------- εκτύπωση ---------- */
const info = () => ({ file: S.file?.name || $('#docName')?.textContent || '', path: S.file?.path || '' });
/** Σελίδες ως εικόνες (για τον εκτυπωτή): Promise<[ { url, w, h } ]> */
async function renderImages(job, k = 2, onProgress) {
  const out = [];
  for (let i = 0; i < job.pages.length; i++) {
    const { w, h } = pageSize(job.pages[i].part.ps); const c = document.createElement('canvas'); c.width = Math.round(w * k); c.height = Math.round(h * k);
    const ctx = c.getContext('2d'); ctx.scale(k, k); drawPage(ctx, S.wb, job, i, info());
    const blob = await new Promise((res) => c.toBlob(res, 'image/png')); out.push({ url: URL.createObjectURL(blob), w, h }); onProgress?.(i + 1, job.pages.length);
  }
  return out;
}
export async function printJob(job) {
  if (!job.pages.length) { toast('Δεν υπάρχει τίποτα για εκτύπωση.'); return; }
  if (job.pages.length > 300 && !(await dialog({ title: 'Εκτύπωση', body: `<p>Η εκτύπωση έχει ${job.pages.length} σελίδες. Θέλετε να συνεχίσετε;</p>` }))) return;
  const st = $('#stMode'); const imgs = await renderImages(job, 2, (i, n) => { if (st) st.textContent = `Προετοιμασία εκτύπωσης ${i}/${n}…`; });
  if (st) st.textContent = 'Έτοιμο';
  const host = document.createElement('div'); host.id = 'printHost'; const style = document.createElement('style');
  const sizes = [...new Set(imgs.map((x) => `${Math.round(x.w * 0.75)}x${Math.round(x.h * 0.75)}`))];
  style.textContent = `@media print { body > *:not(#printHost) { display: none !important; } #printHost { display: block !important; } body { overflow: visible !important; display: block !important; } }
    #printHost { display: none; } #printHost img { display: block; width: 100%; height: 100%; break-after: page; page-break-after: always; }
    ${sizes.map((s, i) => { const [w, h] = s.split('x'); return `@page pg${i} { size: ${w}pt ${h}pt; margin: 0; } #printHost .pg${i} { page: pg${i}; width: ${w}pt; height: ${h}pt; }`; }).join('\n')} @page { margin: 0; }`;
  host.innerHTML = imgs.map((x) => `<img class="pg${sizes.indexOf(`${Math.round(x.w * 0.75)}x${Math.round(x.h * 0.75)}`)}" src="${x.url}">`).join('');
  document.head.appendChild(style); document.body.appendChild(host);
  await Promise.all([...host.querySelectorAll('img')].map((im) => (im.complete ? 0 : new Promise((r) => { im.onload = im.onerror = r; }))));
  const cleanup = () => { host.remove(); style.remove(); imgs.forEach((x) => URL.revokeObjectURL(x.url)); removeEventListener('afterprint', cleanup); };
  addEventListener('afterprint', cleanup);
  S.showBreaks = true; render();
  setTimeout(() => { window.print(); setTimeout(() => { if (document.getElementById('printHost')) cleanup(); }, 60000); }, 50);
}
/** PDF (Uint8Array) της εργασίας. */
export async function pdfBytes(job, title = '') {
  const [{ PdfDoc }, { prepareFonts, configureFonts }, F] = await Promise.all([import('../print/pdf.js'), import('../print/fonts.js'), import('./files.js')]);
  configureFonts({ system: F.systemFont, base: new URL('./', document.baseURI).href });
  const fonts = await prepareFonts(fontFamilies(S.wb, job));
  const doc = new PdfDoc({ fonts, title });
  for (let i = 0; i < job.pages.length; i++) { const { w, h } = pageSize(job.pages[i].part.ps); const ctx = doc.addPage(w, h); drawPage(ctx, S.wb, job, i, info()); }
  return doc.build();
}
export async function exportPdf(job) {
  if (!job.pages.length) { toast('Δεν υπάρχει τίποτα για εξαγωγή.'); return; }
  const st = $('#stMode'); if (st) st.textContent = 'Δημιουργία PDF…';
  try {
    const base = (S.file?.name || $('#docName')?.textContent || 'Βιβλίο1').replace(/\.[^.]+$/, '');
    const bytes = await pdfBytes(job, base); const F = await import('./files.js');
    const name = await F.saveFile(bytes, base + '.pdf', { name: 'PDF (.pdf)', extensions: ['pdf'] });
    if (name) toast(`Δημιουργήθηκε: ${name}`, 2400);
    return bytes;
  } catch (e) { console.error(e); toast('Η εξαγωγή PDF απέτυχε: ' + (e.message || e)); return null; } finally { if (st) st.textContent = 'Έτοιμο'; }
}

/* ---------- σελίδα «Εκτύπωση» στο Αρχείο ---------- */
let pv = { n: 0, what: 'sheet', ignoreArea: false };
const currentJob = () => makeJob(S.wb, { what: pv.what, si: S.si, selection: S.sel.ranges, ignoreArea: pv.ignoreArea });
export function printPage(body, mode = 'print') {
  const ps = pageSetup(sheet()); const fitKey = ps.fitW === 1 && ps.fitH === 1 ? 'one' : ps.fitW === 1 && ps.fitH == null ? 'cols' : ps.fitH === 1 && ps.fitW == null ? 'rows' : ps.fitW != null || ps.fitH != null ? 'custom' : 'none';
  const mKey = Object.keys(MARGINS).find((k) => ['l', 'r', 't', 'b'].every((x) => Math.abs(MARGINS[k][x] - ps.margins[x]) < 0.01)) || 'custom';
  body.innerHTML = `<h1>${mode === 'pdf' ? 'Εξαγωγή σε PDF' : 'Εκτύπωση'}</h1><div class="pr-wrap"><div class="pr-side">
    <div class="pr-act">${mode === 'pdf' ? '<button class="bs-big" data-act="pdf"><i data-lucide="file-down"></i> Δημιουργία PDF</button>' : '<button class="bs-big" data-act="print"><i data-lucide="printer"></i> Εκτύπωση</button><button class="bs-big" data-act="pdf"><i data-lucide="file-down"></i> Αποθήκευση ως PDF</button>'}</div>
    <div class="fc-lbl">Ρυθμίσεις</div>
    <select data-k="what"><option value="sheet">Εκτύπωση ενεργών φύλλων</option><option value="book">Εκτύπωση ολόκληρου του βιβλίου εργασίας</option><option value="selection">Εκτύπωση επιλογής</option></select>
    <label class="rad"><input type="checkbox" data-k="ignore"${pv.ignoreArea ? ' checked' : ''}> Παράβλεψη περιοχής εκτύπωσης</label>
    <select data-k="orient"><option value="portrait">Κατακόρυφος προσανατολισμός</option><option value="landscape"${ps.orientation === 'landscape' ? ' selected' : ''}>Οριζόντιος προσανατολισμός</option></select>
    <select data-k="paper">${Object.entries(PAPERS).map(([k, p]) => `<option value="${k}"${ps.paper === k ? ' selected' : ''}>${p.name}</option>`).join('')}</select>
    <select data-k="margins">${Object.entries(MARGINS).map(([k, m]) => `<option value="${k}"${mKey === k ? ' selected' : ''}>${m.name} περιθώρια</option>`).join('')}${mKey === 'custom' ? '<option value="custom" selected>Προσαρμοσμένα περιθώρια</option>' : ''}</select>
    <select data-k="fit"><option value="none">Χωρίς κλιμάκωση</option><option value="one"${fitKey === 'one' ? ' selected' : ''}>Προσαρμογή φύλλου σε μία σελίδα</option><option value="cols"${fitKey === 'cols' ? ' selected' : ''}>Προσαρμογή όλων των στηλών σε μία σελίδα</option><option value="rows"${fitKey === 'rows' ? ' selected' : ''}>Προσαρμογή όλων των γραμμών σε μία σελίδα</option>${fitKey === 'custom' ? '<option value="custom" selected>Προσαρμοσμένη κλιμάκωση</option>' : ''}</select>
    <button class="pbtn" data-act="setup">Διαμόρφωση σελίδας…</button>
    <div class="fc-note pr-note">${mode === 'pdf' ? 'Το PDF περιέχει κείμενο που επιλέγεται και αναζητείται, με ενσωματωμένες γραμματοσειρές.' : 'Ο εκτυπωτής και ο αριθμός αντιτύπων επιλέγονται στο παράθυρο εκτύπωσης των Windows.'}</div>
    </div><div class="pr-main"><div class="pr-canvas"><canvas></canvas></div><div class="pr-nav"><button class="btn ic" data-act="prev" title="Προηγούμενη σελίδα"><i data-lucide="chevron-left"></i></button><span data-pages></span><button class="btn ic" data-act="next" title="Επόμενη σελίδα"><i data-lucide="chevron-right"></i></button></div></div></div>`;
  body.querySelector('[data-k=what]').value = pv.what; icons(body);
  const draw = () => {
    const job = currentJob(); const N = job.pages.length; pv.n = Math.max(0, Math.min(pv.n, N - 1));
    body.querySelector('[data-pages]').textContent = N ? `${pv.n + 1} από ${N}` : '0 από 0';
    const cv = body.querySelector('.pr-canvas canvas'); const box = body.querySelector('.pr-canvas');
    const ps2 = N ? job.pages[pv.n].part.ps : pageSetup(sheet()); const { w, h } = pageSize(ps2);
    const k = Math.min((box.clientWidth - 24) / w, (box.clientHeight - 24) / h, 1.6) || 0.6; const dpr = window.devicePixelRatio || 1;
    cv.width = Math.round(w * k * dpr); cv.height = Math.round(h * k * dpr); cv.style.width = Math.round(w * k) + 'px'; cv.style.height = Math.round(h * k) + 'px';
    const ctx = cv.getContext('2d'); ctx.setTransform(k * dpr, 0, 0, k * dpr, 0, 0); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, w, h);
    if (N) drawPage(ctx, S.wb, job, pv.n, info()); else { ctx.fillStyle = '#888'; ctx.font = '16px Calibri, sans-serif'; ctx.textAlign = 'center'; ctx.fillText('Δεν υπάρχει τίποτα για εκτύπωση.', w / 2, h / 3); }
  };
  body.onchange = (e) => {
    const k = e.target.dataset.k; if (!k) return; const v = e.target.value;
    if (k === 'what') { pv.what = v; pv.n = 0; return draw(); }
    if (k === 'ignore') { pv.ignoreArea = e.target.checked; pv.n = 0; return draw(); }
    if (k === 'orient') setPage('Προσανατολισμός', (p) => { p.orientation = v; });
    if (k === 'paper') setPage('Μέγεθος χαρτιού', (p) => { p.paper = v; });
    if (k === 'margins' && MARGINS[v]) setPage('Περιθώρια', (p) => { const { name, ...m } = MARGINS[v]; void name; p.margins = m; });
    if (k === 'fit') setPage('Κλιμάκωση', (p) => { p.scale = 100; ({ none: () => { p.fitW = null; p.fitH = null; }, one: () => { p.fitW = 1; p.fitH = 1; }, cols: () => { p.fitW = 1; p.fitH = null; }, rows: () => { p.fitW = null; p.fitH = 1; }, custom: () => {} })[v](); });
    pv.n = 0; draw();
  };
  body.onclick = async (e) => {
    const b = e.target.closest('[data-act]'); if (!b) return; const a = b.dataset.act;
    if (a === 'prev') { pv.n--; draw(); } else if (a === 'next') { pv.n++; draw(); }
    else if (a === 'setup') { await pageSetupDialog(); printPage(body, mode); }
    else if (a === 'print') { const job = currentJob(); commands.closeBackstage?.(); await printJob(job); }
    else if (a === 'pdf') { const job = currentJob(); await exportPdf(job); }
  };
  body.onwheel = (e) => { if (Math.abs(e.deltaY) < 20) return; pv.n += e.deltaY > 0 ? 1 : -1; draw(); };
  requestAnimationFrame(draw);
  S.showBreaks = true; render();
}
Object.assign(commands, {
  pageSetup: () => pageSetupDialog('page'), printTitles: () => pageSetupDialog('sheet'), headerFooter: () => pageSetupDialog('hf'),
  setPrintArea, clearPrintArea, insertPageBreak: insertBreak, removePageBreak: removeBreak, resetPageBreaks: resetBreaks,
  viewNormal: () => { S.breakPreview = false; refreshTab(); render(); }, viewBreakPreview: () => { S.breakPreview = true; S.showBreaks = true; refreshTab(); render(); },
  quickPrint: () => printJob(currentJob()), exportPdf: () => exportPdf(currentJob()),
});
void printAreaOf; void refsOf; void DEFAULT_PAGE; void geom; void $$; void hfRuns;
