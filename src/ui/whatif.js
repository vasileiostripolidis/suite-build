// Ανάλυση What-If: Αναζήτηση στόχου και Επίλυση (Solver).
import { S, $, sheet, toast, emit, commands } from './state.js';
import { render } from './grid.js';
import { dialog } from './dialogs.js';
import { registerMenu } from './menus.js';
import { goalSeek, solveModel } from '../engine/solver.js';
import { key, colName, parseRange, MAX_ROWS } from '../engine/address.js';
import { numberToText } from '../engine/values.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const snapSel = () => ({ ...S.sel, ranges: S.sel.ranges.map((x) => ({ ...x })) });
const abs = (si, g) => { const nm = si === S.si ? '' : (/^[\wͰ-Ͽ]+$/.test(S.wb.sheets[si].name) ? S.wb.sheets[si].name : `'${S.wb.sheets[si].name}'`) + '!'; const a = `$${colName(g.c1)}$${g.r1 + 1}`; return nm + (g.r1 === g.r2 && g.c1 === g.c2 ? a : `${a}:$${colName(g.c2)}$${g.r2 + 1}`); };
/** «Φύλλο!$A$1:$B$2» → { si, g } */
export function refOf(text) {
  let t = String(text || '').trim().replace(/^=/, ''); let si = S.si;
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(t); if (m) { si = S.wb.sheetIndex((m[1] || m[2]).replace(/''/g, "'")); t = m[3]; if (si < 0) return null; }
  const nm = S.wb.getName(t, S.si); if (nm) return refOf(nm.formula);
  const g = parseRange(t.replace(/\$/g, '').toUpperCase()); return g ? { si, g } : null;
}
const cellsOf = (ref) => { const out = []; for (let r = ref.g.r1; r <= ref.g.r2; r++) for (let c = ref.g.c1; c <= ref.g.c2; c++) out.push([ref.si, r, c]); return out; };
function setValues(cells, xs) { S.wb.transact(() => cells.forEach(([si, r, c], j) => { const cur = S.wb.sheets[si].cells.get(key(r, c)); S.wb.setCell(si, r, c, { v: xs[j], s: cur?.s }); })); }
const getNum = (si, r, c) => { const v = S.wb.getValue(si, r, c); return typeof v === 'number' ? v : v == null ? 0 : NaN; };
const fmtN = (v) => (typeof v === 'number' ? numberToText(+v.toPrecision(12)) : String(v ?? ''));

/* ---------- Αναζήτηση στόχου ---------- */
export async function goalSeekDialog() {
  const r = await dialog({ title: 'Αναζήτηση στόχου', body: `<label>Ορισμός κελιού:<input name="set" value="${abs(S.si, { r1: S.sel.r, c1: S.sel.c, r2: S.sel.r, c2: S.sel.c })}"></label><label>Στην τιμή:<input name="to"></label><label>Αλλάζοντας το κελί:<input name="by"></label>` });
  if (!r) return;
  const set = refOf(r.set); const by = refOf(r.by); const goal = Number(String(r.to).replace(',', '.'));
  if (!set || set.g.r1 !== set.g.r2 || set.g.c1 !== set.g.c2) return toast('Το κελί ορισμού πρέπει να είναι αναφορά σε ένα κελί.');
  if (!by || by.g.r1 !== by.g.r2 || by.g.c1 !== by.g.c2) return toast('Το κελί που αλλάζει πρέπει να είναι αναφορά σε ένα κελί.');
  if (!Number.isFinite(goal) || String(r.to).trim() === '') return toast('Η τιμή πρέπει να είναι αριθμός.');
  if (S.wb.sheets[set.si].cells.get(key(set.g.r1, set.g.c1))?.f == null) return toast('Το κελί ορισμού πρέπει να περιέχει τύπο.');
  const byCell = S.wb.sheets[by.si].cells.get(key(by.g.r1, by.g.c1)); if (byCell?.f != null) return toast('Το κελί που αλλάζει πρέπει να περιέχει τιμή, όχι τύπο.');
  const orig = byCell?.v ?? null; const x0 = typeof orig === 'number' ? orig : 0; const cells = [[by.si, by.g.r1, by.g.c1]];
  const res = goalSeek((x) => { setValues(cells, [x]); return S.wb.getValue(set.si, set.g.r1, set.g.c1); }, x0, goal);
  const now = S.wb.getValue(set.si, set.g.r1, set.g.c1);
  setValues(cells, [orig]); // επαναφορά· η τελική τιμή μπαίνει με αναίρεση
  const keep = await dialog({ title: 'Κατάσταση αναζήτησης στόχου', ok: 'OK', body: `<div>${res.ok ? `Η αναζήτηση στόχου για το κελί ${esc(r.set)} βρήκε λύση.` : `Η αναζήτηση στόχου για το κελί ${esc(r.set)} ενδέχεται να μην έχει βρει λύση.`}</div><div style="margin-top:8px">Τιμή στόχου: <b>${fmtN(goal)}</b><br>Τρέχουσα τιμή: <b>${fmtN(now)}</b></div>` });
  if (keep) { S.doc.change('Αναζήτηση στόχου', () => { const cur = S.wb.sheets[by.si].cells.get(key(by.g.r1, by.g.c1)); S.doc.put(by.si, by.g.r1, by.g.c1, { v: res.x, s: cur?.s }); }, snapSel()); }
  emit('changed'); render();
}

/* ---------- Επίλυση ---------- */
const OPS = [['<=', '<='], ['=', '='], ['>=', '>='], ['int', 'ακέραιος'], ['bin', 'δυαδικός']];
export async function solverDialog() {
  const sh = sheet(); const saved = sh.props.solver || {};
  const m = { obj: saved.obj || abs(S.si, { r1: S.sel.r, c1: S.sel.c, r2: S.sel.r, c2: S.sel.c }), sense: saved.sense || 'max', target: saved.target ?? 0, vars: saved.vars || '', cons: JSON.parse(JSON.stringify(saved.cons || [])), nonneg: saved.nonneg !== false, method: saved.method || 'auto' };
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'solver-dlg';
    d.innerHTML = `<form method="dialog"><div class="dlg-h">Παράμετροι Επίλυσης</div><div class="dlg-b">
      <label>Ορισμός στόχου:<input data-k="obj" value="${esc(m.obj)}"></label>
      <div class="cf-row"><span>Προς:</span><label><input type="radio" name="sense" value="max"${m.sense === 'max' ? ' checked' : ''}> Μέγ.</label><label><input type="radio" name="sense" value="min"${m.sense === 'min' ? ' checked' : ''}> Ελάχ.</label><label><input type="radio" name="sense" value="value"${m.sense === 'value' ? ' checked' : ''}> Τιμή του:</label><input data-k="target" value="${esc(m.target)}" style="width:100px"></div>
      <label>Αλλάζοντας τα κελιά μεταβλητών:<input data-k="vars" value="${esc(m.vars)}" placeholder="π.χ. $B$2:$C$2"></label>
      <div class="fc-lbl">Με την επιφύλαξη των περιορισμών:</div>
      <div class="solver-cons"><div class="solver-list"></div><div class="solver-btns"><button type="button" class="pbtn" data-a="add">Προσθήκη</button><button type="button" class="pbtn" data-a="edit">Αλλαγή</button><button type="button" class="pbtn" data-a="del">Διαγραφή</button><button type="button" class="pbtn" data-a="reset">Επαναφορά όλων</button></div></div>
      <label style="flex-direction:row;align-items:center;gap:6px;color:var(--text)"><input type="checkbox" data-k="nonneg"${m.nonneg ? ' checked' : ''}> Οι μη περιορισμένες μεταβλητές να γίνουν μη αρνητικές</label>
      <label>Επιλέξτε μέθοδο επίλυσης:<select data-k="method"><option value="auto"${m.method === 'auto' ? ' selected' : ''}>Αυτόματη (γραμμική αν το μοντέλο είναι γραμμικό)</option><option value="simplex"${m.method === 'simplex' ? ' selected' : ''}>Simplex LP</option><option value="grg"${m.method === 'grg' ? ' selected' : ''}>GRG μη γραμμική</option></select></label>
      <div class="fc-note">Simplex LP για γραμμικά προβλήματα (και με ακέραιους/δυαδικούς περιορισμούς). Η μη γραμμική μέθοδος βρίσκει τοπικό βέλτιστο από τις τρέχουσες τιμές.</div></div>
      <div class="dlg-f"><button class="pbtn" type="button" data-x>Κλείσιμο</button><button class="pbtn primary" value="ok">Επίλυση</button></div></form>`;
    document.body.appendChild(d); let cur = -1; let ok = false;
    const list = d.querySelector('.solver-list');
    const draw = () => { list.innerHTML = m.cons.map((c, i) => `<div data-i="${i}" class="${i === cur ? 'on' : ''}">${esc(c.lhs)} ${c.op === 'int' ? '= ακέραιος' : c.op === 'bin' ? '= δυαδικός' : esc(c.op) + ' ' + esc(c.rhs)}</div>`).join('') || '<div class="fc-note" style="padding:6px">Κανένας περιορισμός.</div>'; };
    list.addEventListener('mousedown', (e) => { const x = e.target.closest('[data-i]'); if (x) { cur = +x.dataset.i; draw(); } });
    list.addEventListener('dblclick', () => act('edit'));
    const consDialog = async (c0) => { const r = await dialog({ title: c0 ? 'Αλλαγή περιορισμού' : 'Προσθήκη περιορισμού', body: `<div class="cf-row"><label>Αναφορά κελιού:<input name="lhs" value="${esc(c0?.lhs || '')}" style="width:150px"></label><label>&nbsp;<select name="op">${OPS.map(([v, l]) => `<option value="${v}"${v === (c0?.op || '<=') ? ' selected' : ''}>${l}</option>`).join('')}</select></label><label>Περιορισμός:<input name="rhs" value="${esc(c0?.rhs ?? '')}" style="width:150px"></label></div>` }); if (!r) return null; if (!refOf(r.lhs)) { toast('Μη έγκυρη αναφορά κελιού.'); return null; } if (!['int', 'bin'].includes(r.op) && String(r.rhs).trim() === '') { toast('Συμπλήρωσε τον περιορισμό.'); return null; } return { lhs: r.lhs.trim(), op: r.op, rhs: ['int', 'bin'].includes(r.op) ? '' : String(r.rhs).trim() }; };
    const act = async (a) => {
      if (a === 'add') { const c = await consDialog(null); if (c) { m.cons.push(c); cur = m.cons.length - 1; } }
      if (a === 'edit' && cur >= 0) { const c = await consDialog(m.cons[cur]); if (c) m.cons[cur] = c; }
      if (a === 'del' && cur >= 0) { m.cons.splice(cur, 1); cur = Math.min(cur, m.cons.length - 1); }
      if (a === 'reset') { m.cons = []; cur = -1; m.vars = ''; d.querySelector('[data-k=vars]').value = ''; }
      draw();
    };
    d.querySelectorAll('[data-a]').forEach((b) => b.addEventListener('click', () => act(b.dataset.a)));
    d.querySelectorAll('[data-k]').forEach((el) => el.addEventListener(el.type === 'checkbox' || el.tagName === 'SELECT' ? 'change' : 'input', () => { m[el.dataset.k] = el.type === 'checkbox' ? el.checked : el.value; }));
    d.querySelectorAll('input[name=sense]').forEach((el) => el.addEventListener('change', () => { m.sense = el.value; }));
    d.querySelector('[data-x]').addEventListener('click', () => d.close());
    d.querySelector('form').addEventListener('submit', (e) => { e.preventDefault(); ok = true; d.close(); });
    d.addEventListener('close', async () => {
      d.remove(); $('#cellInput').focus();
      S.doc.part('Παράμετροι Επίλυσης', S.si, 'props', () => { sh.props.solver = { obj: m.obj, sense: m.sense, target: m.target, vars: m.vars, cons: m.cons, nonneg: m.nonneg, method: m.method }; });
      if (ok) await runSolver(m);
      resolve(ok);
    });
    d.showModal(); draw();
  });
}
async function runSolver(m) {
  const obj = refOf(m.obj); if (!obj || obj.g.r1 !== obj.g.r2 || obj.g.c1 !== obj.g.c2) return toast('Ο στόχος πρέπει να είναι αναφορά σε ένα κελί.');
  const varRefs = String(m.vars).split(/[,;]/).map((t) => t.trim()).filter(Boolean).map(refOf);
  if (!varRefs.length || varRefs.some((x) => !x)) return toast('Συμπλήρωσε σωστά τα κελιά μεταβλητών.');
  const vars = varRefs.flatMap(cellsOf); if (vars.length > 200) return toast('Η Επίλυση υποστηρίζει έως 200 κελιά μεταβλητών.');
  for (const [si, r, c] of vars) if (S.wb.sheets[si].cells.get(key(r, c))?.f != null) return toast(`Το κελί μεταβλητής ${colName(c)}${r + 1} περιέχει τύπο· οι μεταβλητές πρέπει να είναι σταθερές τιμές.`);
  const idxOf = new Map(vars.map(([si, r, c], i) => [`${si}:${r}:${c}`, i]));
  const orig = vars.map(([si, r, c]) => S.wb.sheets[si].cells.get(key(r, c))?.v ?? null);
  const x0 = orig.map((v) => (typeof v === 'number' ? v : 0));
  const constraints = []; const ints = []; const bins = [];
  for (const c of m.cons) {
    const L = refOf(c.lhs); if (!L) return toast(`Μη έγκυρος περιορισμός: ${c.lhs}`); const lc = cellsOf(L);
    if (c.op === 'int' || c.op === 'bin') { for (const [si, r, cc] of lc) { const i = idxOf.get(`${si}:${r}:${cc}`); if (i == null) return toast('Οι περιορισμοί «ακέραιος/δυαδικός» αφορούν μόνο κελιά μεταβλητών.'); (c.op === 'int' ? ints : bins).push(i); } continue; }
    const R = /^[-+]?[\d.,]+(E[+-]?\d+)?$/i.test(c.rhs) ? null : refOf(c.rhs); const rnum = Number(String(c.rhs).replace(',', '.'));
    if (!R && !Number.isFinite(rnum)) return toast(`Μη έγκυρος περιορισμός: ${c.rhs}`);
    const rc = R ? cellsOf(R) : null; if (rc && rc.length !== 1 && rc.length !== lc.length) return toast('Οι δύο πλευρές ενός περιορισμού πρέπει να έχουν το ίδιο μέγεθος.');
    constraints.push({ op: c.op, lhs: () => lc.map(([si, r, cc]) => getNum(si, r, cc)), rhs: () => lc.map((_, i) => (rc ? getNum(...rc[rc.length === 1 ? 0 : i]) : rnum)) });
  }
  if (m.sense === 'value' && !Number.isFinite(Number(String(m.target).replace(',', '.')))) return toast('Η τιμή στόχου πρέπει να είναι αριθμός.');
  const busy = document.createElement('div'); busy.className = 'toast'; busy.textContent = 'Επίλυση…'; $('#toasts').appendChild(busy);
  await new Promise((r) => setTimeout(r, 30));
  let res; const t0 = performance.now();
  try {
    res = solveModel({ n: vars.length, x0, sense: m.sense, target: Number(String(m.target).replace(',', '.')), nonneg: m.nonneg, method: m.method, ints, bins,
      objective: (x) => { setValues(vars, x); return S.wb.getValue(obj.si, obj.g.r1, obj.g.c1); }, constraints: constraints.map((k) => ({ op: k.op, lhs: (x) => { setValues(vars, x); return k.lhs(); }, rhs: (x) => { setValues(vars, x); return k.rhs(); } })) });
  } catch (e) { res = { status: 'error', message: String(e.message || e) }; }
  busy.remove();
  const found = res.status === 'optimal';
  if (found) setValues(vars, res.x); const objVal = S.wb.getValue(obj.si, obj.g.r1, obj.g.c1);
  setValues(vars, orig);
  const msg = found ? `Η Επίλυση βρήκε λύση. Ικανοποιούνται όλοι οι περιορισμοί και οι συνθήκες βελτιστοποίησης.${res.local ? '<div class="fc-note" style="margin-top:6px">Με τη μη γραμμική μέθοδο η λύση είναι τοπικό βέλτιστο (εξαρτάται από τις αρχικές τιμές).</div>' : ''}` : esc(res.message || 'Η Επίλυση δεν βρήκε λύση.');
  const r = await dialog({ title: 'Αποτελέσματα Επίλυσης', ok: 'OK', body: `<div>${msg}</div>${found ? `<div style="margin-top:8px">Τιμή στόχου: <b>${fmtN(objVal)}</b> · Μέθοδος: ${res.linear ? 'Simplex LP' : 'GRG μη γραμμική'} · ${Math.round(performance.now() - t0)} ms</div><label style="flex-direction:row;align-items:center;gap:6px;color:var(--text);margin-top:10px"><input type="radio" name="keep" value="1" checked> Διατήρηση λύσης Επίλυσης</label><label style="flex-direction:row;align-items:center;gap:6px;color:var(--text)"><input type="radio" name="keep" value="0"> Επαναφορά αρχικών τιμών</label>` : ''}` });
  if (found && r && r.keep !== '0') S.doc.change('Επίλυση', () => vars.forEach(([si, rr, c], j) => { const cur = S.wb.sheets[si].cells.get(key(rr, c)); S.doc.put(si, rr, c, { v: res.x[j], s: cur?.s }); }), snapSel());
  emit('changed'); render();
}
registerMenu('whatIfMenu', () => [{ label: 'Αναζήτηση στόχου…', icon: 'crosshair', fn: goalSeekDialog }, { label: 'Επίλυση (Solver)…', icon: 'sigma-square', fn: solverDialog }]);
Object.assign(commands, { goalSeek: goalSeekDialog, solver: solverDialog });
void MAX_ROWS;
