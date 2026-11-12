// Παράθυρα διαλόγου.
import { S, $, sheet, lastRange, toast, commands } from './state.js';
import { icons } from './icons.js';
import { selectRange, selectCell, nameBoxText } from './sel.js';
import { geom } from './grid.js';
import { startEdit } from './editor.js';
import { FN, CATS } from './fninfo.js';
import { colName, parseRange, parseA1 } from '../engine/address.js';
import { sheetPrefix } from '../engine/refedit.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
/** Γενικό παράθυρο: επιστρέφει Promise με τα πεδία της φόρμας (ή null αν ακυρωθεί). */
export function dialog({ title, body, ok = 'OK', cancel = 'Άκυρο', onOpen, width }) {
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); if (width) d.style.width = width;
    d.innerHTML = `<form method="dialog"><div class="dlg-h">${title}</div><div class="dlg-b">${body}</div><div class="dlg-f">${cancel ? `<button class="pbtn" value="cancel" type="button" data-x>${cancel}</button>` : ''}<button class="pbtn primary" value="ok">${ok}</button></div></form>`;
    document.body.appendChild(d); icons(d);
    const form = d.querySelector('form'); let res = null;
    form.addEventListener('submit', (e) => { e.preventDefault(); const fd = new FormData(form); res = Object.fromEntries(fd.entries()); for (const cb of form.querySelectorAll('input[type=checkbox]')) res[cb.name] = cb.checked; d.close(); });
    d.querySelector('[data-x]')?.addEventListener('click', () => d.close());
    d.addEventListener('close', () => { d.remove(); resolve(res); $('#cellInput').focus(); });
    d.showModal(); onOpen?.(d);
    const first = d.querySelector('input:not([type=radio]):not([type=checkbox]), select, textarea'); first?.focus(); first?.select?.();
  });
}

export async function insertDialog() {
  const rs = S.sel.ranges; const full = rs.every((g) => g.r1 === 0 && g.r2 === 1048575) ? 'col' : rs.every((g) => g.c1 === 0 && g.c2 === 16383) ? 'row' : null;
  if (full === 'col') return commands.insertCols(); if (full === 'row') return commands.insertRows();
  const r = await dialog({ title: 'Εισαγωγή', body: ['right:Μετακίνηση κελιών προς τα δεξιά', 'down:Μετακίνηση κελιών προς τα κάτω', 'row:Ολόκληρη γραμμή', 'col:Ολόκληρη στήλη'].map((x, i) => { const [v, l] = x.split(':'); return `<label class="tg" style="flex-direction:row;color:var(--text)"><input type="radio" name="how" value="${v}" ${i === 1 ? 'checked' : ''}> ${l}</label>`; }).join('') });
  if (!r) return; ({ right: () => commands.shiftCells('right'), down: () => commands.shiftCells('down'), row: () => commands.insertRows(), col: () => commands.insertCols() })[r.how]();
}
export async function deleteDialog() {
  const rs = S.sel.ranges; if (rs.every((g) => g.r1 === 0 && g.r2 === 1048575)) return commands.deleteCols(); if (rs.every((g) => g.c1 === 0 && g.c2 === 16383)) return commands.deleteRows();
  const r = await dialog({ title: 'Διαγραφή', body: ['left:Μετακίνηση κελιών προς τα αριστερά', 'up:Μετακίνηση κελιών προς τα πάνω', 'row:Ολόκληρη γραμμή', 'col:Ολόκληρη στήλη'].map((x, i) => { const [v, l] = x.split(':'); return `<label class="tg" style="flex-direction:row;color:var(--text)"><input type="radio" name="how" value="${v}" ${i === 1 ? 'checked' : ''}> ${l}</label>`; }).join('') });
  if (!r) return; ({ left: () => commands.shiftCells('left'), up: () => commands.shiftCells('up'), row: () => commands.deleteRows(), col: () => commands.deleteCols() })[r.how]();
}
/** Ύψος γραμμής σε στιγμές (pt) / πλάτος στήλης σε χαρακτήρες, όπως στο Excel. */
export async function sizeDialog(axis) {
  const g = geom(); const cur = axis === 'row' ? g.rows.size(S.sel.r) * 0.75 : Math.max(0, (g.cols.size(S.sel.c) - 5) / 7);
  const r = await dialog({ title: axis === 'row' ? 'Ύψος γραμμής' : 'Πλάτος στήλης', body: `<label>${axis === 'row' ? 'Ύψος γραμμής (στιγμές):' : 'Πλάτος στήλης (χαρακτήρες):'}<input name="v" type="number" step="0.01" min="0" max="${axis === 'row' ? 409 : 255}" value="${+cur.toFixed(2)}"></label>` });
  if (!r) return; const v = parseFloat(r.v); if (!(v >= 0)) return toast('Μη έγκυρη τιμή.');
  commands.setSize(axis, axis === 'row' ? v / 0.75 : v === 0 ? 0 : Math.round(v * 7 + 5));
}
export async function goToDialog() {
  const names = [...S.wb.names.values()].map((n) => `<option value="${esc(n.name)}">`).join('');
  const r = await dialog({ title: 'Μετάβαση σε', body: `<label>Αναφορά (π.χ. B12, A1:C20, Φύλλο2!D4 ή όνομα):<input name="ref" list="gotoNames" autocomplete="off"></label><datalist id="gotoNames">${names}</datalist>` });
  if (r?.ref) goTo(r.ref.trim());
}
/** Μετάβαση σε αναφορά/όνομα (και από το πλαίσιο ονόματος). Επιστρέφει true αν βρέθηκε. */
export function goTo(text) {
  let t = text; let si = S.si;
  const nm = S.wb.getName(t, S.si); if (nm) t = nm.formula;
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(t);
  if (m) { const name = (m[1] || m[2]).replace(/''/g, "'"); si = S.wb.sheetIndex(name); if (si < 0) { toast('Δεν βρέθηκε το φύλλο.'); return false; } t = m[3]; }
  const g = parseRange(t.replace(/\$/g, '')) || (parseA1(t.replace(/\$/g, '')) && { ...parseA1(t.replace(/\$/g, '')), r2: parseA1(t.replace(/\$/g, '')).r, c2: parseA1(t.replace(/\$/g, '')).c });
  if (!g) { toast('Μη έγκυρη αναφορά.'); return false; }
  const rg = 'r1' in g ? g : { r1: g.r, c1: g.c, r2: g.r2, c2: g.c2 };
  if (si !== S.si) commands.activateSheet(si);
  if (rg.r1 === rg.r2 && rg.c1 === rg.c2) selectCell(rg.r1, rg.c1); else selectRange(rg.r1, rg.c1, rg.r2, rg.c2);
  return true;
}
/** Εισαγωγή συνάρτησης: αναζήτηση, κατηγορίες, περιγραφή. */
export async function insertFunctionDialog() {
  const all = [...new Set([...S.wb.functions.values()])].map((d) => ({ name: d.name, cat: d.cat || 'other' })).sort((a, b) => a.name.localeCompare(b.name));
  const used = JSON.parse(localStorage.getItem('xls.recentFns') || '["SUM","AVERAGE","IF","COUNT","MAX","MIN","VLOOKUP","XLOOKUP","SUMIF","ROUND"]');
  let pick = null;
  const r = await dialog({
    title: 'Εισαγωγή συνάρτησης', width: '520px',
    body: `<label>Αναζήτηση:<input id="fnSearch" placeholder="Πληκτρολόγησε το όνομα ή μια περιγραφή"></label>
      <label>Κατηγορία:<select id="fnCat"><option value="recent">Χρησιμοποιήθηκαν πρόσφατα</option><option value="all">Όλες</option>${Object.entries(CATS).map(([k, v]) => `<option value="${k}">${v}</option>`).join('')}</select></label>
      <div class="fn-list" id="fnList"></div><div class="fn-desc" id="fnDesc"></div>`,
    ok: 'Εισαγωγή',
    onOpen: (d) => {
      const list = d.querySelector('#fnList'); const desc = d.querySelector('#fnDesc'); const search = d.querySelector('#fnSearch'); const cat = d.querySelector('#fnCat');
      const show = () => {
        const q = search.value.trim().toLowerCase();
        let items = q ? all.filter((f) => f.name.toLowerCase().includes(q) || (FN[f.name]?.[1] || '').toLowerCase().includes(q)) : cat.value === 'recent' ? used.map((n) => all.find((f) => f.name === n)).filter(Boolean) : cat.value === 'all' ? all : all.filter((f) => f.cat === cat.value);
        list.innerHTML = items.map((f) => `<div data-n="${f.name}">${f.name}</div>`).join(''); select(items[0]?.name);
      };
      const select = (n) => { pick = n; for (const el of list.children) el.classList.toggle('on', el.dataset.n === n); const info = FN[n]; desc.innerHTML = n ? `<b>${n}(${esc(info?.[0] ?? '…')})</b><br>${esc(info?.[1] || CATS[all.find((f) => f.name === n)?.cat] || '')}` : ''; };
      list.addEventListener('click', (e) => { const el = e.target.closest('[data-n]'); if (el) select(el.dataset.n); });
      list.addEventListener('dblclick', (e) => { if (e.target.closest('[data-n]')) d.querySelector('form').requestSubmit(); });
      search.addEventListener('input', show); cat.addEventListener('change', () => { search.value = ''; show(); });
      search.addEventListener('keydown', (e) => { if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); const els = [...list.children]; const i = els.findIndex((x) => x.dataset.n === pick); const n = els[Math.max(0, Math.min(els.length - 1, i + (e.key === 'ArrowDown' ? 1 : -1)))]; if (n) { select(n.dataset.n); n.scrollIntoView({ block: 'nearest' }); } } });
      show();
    },
  });
  if (!r || !pick) return;
  localStorage.setItem('xls.recentFns', JSON.stringify([pick, ...used.filter((n) => n !== pick)].slice(0, 10)));
  if (S.editing) { const el = S.editing.origin === 'fx' ? $('#fx') : $('#cellInput'); const p = el.selectionStart; el.value = el.value.slice(0, p) + pick + '(' + el.value.slice(el.selectionEnd); el.setSelectionRange(p + pick.length + 1, p + pick.length + 1); el.dispatchEvent(new Event('input')); el.focus(); return; }
  const cur = S.wb.getInput(S.si, S.sel.r, S.sel.c);
  if (cur.startsWith('=')) startEdit({ text: cur.replace(/\)?$/, '') + (cur.length > 1 ? '+' : '') + pick + '()', caret: cur.length + pick.length + 1 });
  else startEdit({ replace: true, text: `=${pick}()`, caret: pick.length + 2 });
}
export async function defineNameDialog() {
  const g = lastRange(); const ref = sheetPrefix(sheet().name) + `$${colName(g.c1)}$${g.r1 + 1}` + (g.r1 !== g.r2 || g.c1 !== g.c2 ? `:$${colName(g.c2)}$${g.r2 + 1}` : '');
  const top = S.wb.getValue(S.si, g.r1 > 0 ? g.r1 - 1 : g.r1, g.c1); const sug = typeof top === 'string' ? top.replace(/[^\p{L}\d_]+/gu, '_').replace(/^(\d)/, '_$1') : '';
  const r = await dialog({ title: 'Νέο όνομα', body: `<label>Όνομα:<input name="name" value="${esc(sug)}" required></label><label>Εμβέλεια:<select name="scope"><option value="">Βιβλίο εργασίας</option>${S.wb.sheets.map((s, i) => `<option value="${i}">${esc(s.name)}</option>`).join('')}</select></label><label>Σχόλιο:<input name="comment"></label><label>Αναφέρεται σε:<input name="ref" value="=${esc(ref)}"></label>` });
  if (!r) return;
  const err = validName(r.name); if (err) return toast(err);
  S.doc.structural('Ορισμός ονόματος', () => S.wb.defineName(r.name, r.ref, r.scope === '' ? null : +r.scope, r.comment));
  commands.refreshAll();
}
export function validName(n) {
  if (!n) return 'Δώσε όνομα.';
  if (!/^[\p{L}_\\][\p{L}\d_.]*$/u.test(n)) return 'Το όνομα πρέπει να αρχίζει με γράμμα ή _ και να περιέχει μόνο γράμματα, ψηφία, _ και τελείες.';
  if (/^[A-Za-z]{1,3}\d+$/.test(n) || /^R\d*C\d*$/i.test(n) || /^[rc]$/i.test(n)) return 'Το όνομα δεν μπορεί να είναι αναφορά κελιού.';
  if (n.length > 255) return 'Το όνομα είναι πολύ μεγάλο.';
  return null;
}
export async function nameManager() {
  let sel = null;
  const rows = () => [...S.wb.names.values()].map((n) => `<tr data-k="${esc((n.sheet == null ? '' : n.sheet + '!') + n.name.toLowerCase())}"><td>${esc(n.name)}</td><td>${esc(fmtVal(n))}</td><td>=${esc(n.formula)}</td><td>${n.sheet == null ? 'Βιβλίο' : esc(S.wb.sheets[n.sheet]?.name)}</td></tr>`).join('') || '<tr><td colspan="4" style="color:var(--muted)">Δεν υπάρχουν ονόματα.</td></tr>';
  await dialog({
    title: 'Διαχείριση ονομάτων', width: '640px', ok: 'Κλείσιμο', cancel: null,
    body: `<div class="row" style="gap:6px"><button type="button" class="pbtn" id="nmNew">Νέο…</button><button type="button" class="pbtn" id="nmDel">Διαγραφή</button></div><div style="max-height:300px;overflow:auto"><table class="names-tbl"><thead><tr><th>Όνομα</th><th>Τιμή</th><th>Αναφέρεται σε</th><th>Εμβέλεια</th></tr></thead><tbody id="nmBody">${rows()}</tbody></table></div><label>Αναφέρεται σε:<input id="nmRef" disabled></label>`,
    onOpen: (d) => {
      const body = d.querySelector('#nmBody'); const refInp = d.querySelector('#nmRef');
      body.addEventListener('click', (e) => { const tr = e.target.closest('tr[data-k]'); if (!tr) return; sel = tr.dataset.k; for (const x of body.children) x.classList.toggle('on', x === tr); const n = S.wb.names.get(sel); refInp.disabled = false; refInp.value = '=' + n.formula; });
      refInp.addEventListener('change', () => { const n = S.wb.names.get(sel); if (!n) return; S.doc.structural('Αλλαγή ονόματος', () => S.wb.defineName(n.name, refInp.value, n.sheet, n.comment)); body.innerHTML = rows(); commands.refreshAll(); });
      d.querySelector('#nmDel').addEventListener('click', () => { const n = S.wb.names.get(sel); if (!n) return; S.doc.structural('Διαγραφή ονόματος', () => S.wb.deleteName(n.name, n.sheet)); sel = null; body.innerHTML = rows(); refInp.value = ''; refInp.disabled = true; commands.refreshAll(); });
      d.querySelector('#nmNew').addEventListener('click', () => { d.close(); setTimeout(() => defineNameDialog(), 0); });
    },
  });
}
function fmtVal(n) { try { const v = S.wb.ev.evalFormula(n.ast, n.sheet ?? S.si, 0, 0); if (v && v.data) return `{${v.data.slice(0, 3).map((r) => r.slice(0, 4).join(', ')).join('; ')}${v.rows > 3 ? '; …' : ''}}`; return v && v.code ? v.code : String(v); } catch { return ''; } }
export { nameBoxText };
