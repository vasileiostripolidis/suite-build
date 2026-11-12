// Ανάλυση What-If: Αναζήτηση στόχου και Επίλυση (Solver).
import { S, $, sheet, toast, emit, commands } from './state.js';
import { render } from './grid.js';
import { dialog } from './dialogs.js';
import { registerMenu } from './menus.js';
import { goalSeek, solveModel } from '../engine/solver.js';
import { key, colName, parseRange, MAX_ROWS } from '../engine/address.js';
import { numberToText } from '../engine/values.js';
import { intern } from '../core/styles.js';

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
      <label>Επιλέξτε μέθοδο επίλυσης:<select data-k="method"><option value="auto"${m.method === 'auto' ? ' selected' : ''}>Αυτόματη (γραμμική αν το μοντέλο είναι γραμμικό)</option><option value="simplex"${m.method === 'simplex' ? ' selected' : ''}>Simplex LP</option><option value="grg"${m.method === 'grg' ? ' selected' : ''}>GRG μη γραμμική</option><option value="evo"${m.method === 'evo' ? ' selected' : ''}>Εξελικτική</option></select></label>
      <div class="fc-note">Simplex LP για γραμμικά προβλήματα (και με ακέραιους/δυαδικούς περιορισμούς). Η μη γραμμική μέθοδος βρίσκει τοπικό βέλτιστο από τις τρέχουσες τιμές. Η εξελικτική είναι για μη ομαλά μοντέλα (IF, VLOOKUP, ABS) και χρησιμοποιεί τα όρια των μεταβλητών από τους περιορισμούς.</div></div>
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
  const constraints = []; const ints = []; const bins = []; const bounds = []; const consInfo = [];
  for (const c of m.cons) {
    const L = refOf(c.lhs); if (!L) return toast(`Μη έγκυρος περιορισμός: ${c.lhs}`); const lc = cellsOf(L);
    if (c.op === 'int' || c.op === 'bin') { for (const [si, r, cc] of lc) { const i = idxOf.get(`${si}:${r}:${cc}`); if (i == null) return toast('Οι περιορισμοί «ακέραιος/δυαδικός» αφορούν μόνο κελιά μεταβλητών.'); (c.op === 'int' ? ints : bins).push(i); } continue; }
    const R = /^[-+]?[\d.,]+(E[+-]?\d+)?$/i.test(c.rhs) ? null : refOf(c.rhs); const rnum = Number(String(c.rhs).replace(',', '.'));
    if (!R && !Number.isFinite(rnum)) return toast(`Μη έγκυρος περιορισμός: ${c.rhs}`);
    const rc = R ? cellsOf(R) : null; if (rc && rc.length !== 1 && rc.length !== lc.length) return toast('Οι δύο πλευρές ενός περιορισμού πρέπει να έχουν το ίδιο μέγεθος.');
    constraints.push({ op: c.op, lhs: () => lc.map(([si, r, cc]) => getNum(si, r, cc)), rhs: () => lc.map((_, i) => (rc ? getNum(...rc[rc.length === 1 ? 0 : i]) : rnum)) });
    lc.forEach(([si, r, cc], i) => consInfo.push({ ci: constraints.length - 1, t: i, si, r, c: cc, op: c.op, text: `${abs(si, { r1: r, c1: cc, r2: r, c2: cc })}${c.op}${rc ? abs(rc[rc.length === 1 ? 0 : i][0], { r1: rc[rc.length === 1 ? 0 : i][1], c1: rc[rc.length === 1 ? 0 : i][2], r2: rc[rc.length === 1 ? 0 : i][1], c2: rc[rc.length === 1 ? 0 : i][2] }) : c.rhs}` }));
    if (!rc) for (const [si, r, cc] of lc) { const j = idxOf.get(`${si}:${r}:${cc}`); if (j != null) bounds.push(c.op === '<=' ? { j, hi: rnum } : c.op === '>=' ? { j, lo: rnum } : { j, lo: rnum, hi: rnum }); }
  }
  if (m.sense === 'value' && !Number.isFinite(Number(String(m.target).replace(',', '.')))) return toast('Η τιμή στόχου πρέπει να είναι αριθμός.');
  const busy = document.createElement('div'); busy.className = 'toast'; busy.textContent = 'Επίλυση…'; $('#toasts').appendChild(busy);
  await new Promise((r) => setTimeout(r, 30));
  let res; let model; const t0 = performance.now();
  try {
    model = { n: vars.length, x0, sense: m.sense, target: Number(String(m.target).replace(',', '.')), nonneg: m.nonneg, method: m.method, ints, bins, bounds,
      objective: (x) => { setValues(vars, x); return S.wb.getValue(obj.si, obj.g.r1, obj.g.c1); }, constraints: constraints.map((k) => ({ op: k.op, lhs: (x) => { setValues(vars, x); return k.lhs(); }, rhs: (x) => { setValues(vars, x); return k.rhs(); } })) };
    res = solveModel(model);
  } catch (e) { res = { status: 'error', message: String(e.message || e) }; }
  busy.remove();
  const objOrigVal = S.wb.getValue(obj.si, obj.g.r1, obj.g.c1);
  const found = res.status === 'optimal';
  if (found) setValues(vars, res.x); const objVal = S.wb.getValue(obj.si, obj.g.r1, obj.g.c1);
  setValues(vars, orig);
  const msg = found ? `Η Επίλυση βρήκε λύση. Ικανοποιούνται όλοι οι περιορισμοί και οι συνθήκες βελτιστοποίησης.${res.local ? '<div class="fc-note" style="margin-top:6px">Με τη μη γραμμική μέθοδο η λύση είναι τοπικό βέλτιστο (εξαρτάται από τις αρχικές τιμές).</div>' : ''}` : esc(res.message || 'Η Επίλυση δεν βρήκε λύση.');
  const lin = !!res.linear; const methodName = res.evo ? 'Εξελικτική' : lin ? 'Simplex LP' : 'GRG μη γραμμική';
  const r = await dialog({ title: 'Αποτελέσματα Επίλυσης', ok: 'OK', body: `<div>${msg}</div>${found ? `<div style="margin-top:8px">Τιμή στόχου: <b>${fmtN(objVal)}</b> · Μέθοδος: ${methodName} · ${Math.round(performance.now() - t0)} ms</div><div class="sv-res"><div><label class="rad"><input type="radio" name="keep" value="1" checked> Διατήρηση λύσης Επίλυσης</label><label class="rad"><input type="radio" name="keep" value="0"> Επαναφορά αρχικών τιμών</label></div><div><div class="fc-lbl">Αναφορές</div><label class="rad"><input type="checkbox" name="repA"> Απαντήσεων</label><label class="rad"${lin ? '' : ' title="Μόνο για γραμμικά μοντέλα"'}><input type="checkbox" name="repS"${lin ? '' : ' disabled'}> Ευαισθησίας</label><label class="rad"${lin ? '' : ' title="Μόνο για γραμμικά μοντέλα"'}><input type="checkbox" name="repL"${lin ? '' : ' disabled'}> Ορίων</label></div></div><label class="fld" style="margin-top:6px">Αποθήκευση ως σενάριο (προαιρετικό όνομα)<input name="scen" placeholder="π.χ. Βέλτιστο"></label>` : ''}` });
  if (found && r) {
    const keep = r.keep !== '0';
    const reports = { A: !!r.repA, S: lin && !!r.repS, L: lin && !!r.repL };
    if (keep) S.doc.change('Επίλυση', () => vars.forEach(([si, rr, c], j) => { const cur = S.wb.sheets[si].cells.get(key(rr, c)); S.doc.put(si, rr, c, { v: res.x[j], s: cur?.s }); }), snapSel());
    if (r.scen?.trim()) { const sh = S.wb.sheets[vars[0][0]]; const cellsTxt = vars.map(([, rr, c]) => `$${colName(c)}$${rr + 1}`).join(','); S.doc.part('Αποθήκευση σεναρίου', vars[0][0], 'props', () => { sh.props.scenarios = [...(sh.props.scenarios || []).filter((x) => x.name !== r.scen.trim()), { name: r.scen.trim(), cells: cellsTxt, values: res.x.map((v) => String(+v.toPrecision(15))), comment: 'Από την Επίλυση', locked: true }]; }); toast(`Αποθηκεύτηκε το σενάριο «${r.scen.trim()}».`); }
    if (reports.A || reports.S || reports.L) await makeReports(reports, { model, res, vars, orig: keep ? orig : orig, obj, consInfo, objOrig: objOrigVal, keep });
  }
  emit('changed'); render();
}
/* ---------- Αναφορές Επίλυσης ---------- */
/** Ετικέτα κελιού όπως στο Excel: κείμενο αριστερά στη γραμμή + κείμενο από πάνω στη στήλη. */
function labelOf(si, r, c) {
  const txt = (rr, cc) => { const v = S.wb.getValue(si, rr, cc); return typeof v === 'string' && v.trim() ? v.trim() : null; };
  let left = null; for (let cc = c - 1; cc >= 0 && cc >= c - 30; cc--) { const t = txt(r, cc); if (t) { left = t; break; } }
  let top = null; for (let rr = r - 1; rr >= 0 && rr >= r - 200; rr--) { const t = txt(rr, c); if (t) { top = t; break; } }
  return [left, top].filter(Boolean).join(' ');
}
async function makeReports(which, { model, res, vars, orig, obj, consInfo, objOrig, keep }) {
  const x = res.x; const n = vars.length;
  // τιμές στη λύση
  setValues(vars, x); S.wb.recalcAll();
  const objFinal = S.wb.getValue(obj.si, obj.g.r1, obj.g.c1);
  const cons = consInfo.map((k) => { const lhs = getNum(k.si, k.r, k.c); const rhs = model.constraints[k.ci].rhs(x)[k.t]; const slack = k.op === '<=' ? rhs - lhs : k.op === '>=' ? lhs - rhs : 0; return { ...k, lhs, rhs, slack, binding: Math.abs(slack) < 1e-7 * (1 + Math.abs(rhs)) }; });
  // ευαισθησία (γραμμικό): σκιώδεις τιμές με διαταραχή του δεξιού μέλους, μειωμένο κόστος από τις κλίσεις
  let shadow = []; let reduced = []; let objCoef = [];
  if (which.S || which.L) {
    const base = model.objective(x); objCoef = Array.from({ length: n }, (_, j) => { const y = [...x]; y[j] += 1; return model.objective(y) - base; });
    shadow = cons.map((k) => {
      if (!k.binding || cons.length > 60) return 0;
      const d = Math.max(1e-3, Math.abs(k.rhs) * 1e-3); const m2 = { ...model, x0: x, method: 'simplex', constraints: model.constraints.map((c, ci) => (ci !== k.ci ? c : { ...c, rhs: (xx) => c.rhs(xx).map((v, t) => (t === k.t ? v + d : v)) })) };
      const r2 = solveModel(m2); if (r2.status !== 'optimal') return 0; const o2 = model.objective(r2.x); setValues(vars, x); return (o2 - objFinal) / d;
    });
    const aij = (k, j) => { const y = [...x]; y[j] += 1; const v = model.constraints[k.ci].lhs(y)[k.t] - model.constraints[k.ci].rhs(y)[k.t]; const v0 = model.constraints[k.ci].lhs(x)[k.t] - model.constraints[k.ci].rhs(x)[k.t]; return v - v0; };
    reduced = Array.from({ length: n }, (_, j) => { const atBound = Math.abs(x[j]) < 1e-9; if (!atBound) return 0; return objCoef[j] - cons.reduce((s, k, i) => s + shadow[i] * aij(k, j), 0); });
    setValues(vars, x);
  }
  // όρια (γραμμικό): διάστημα κάθε μεταβλητής με τις άλλες σταθερές, ώστε να ισχύουν οι περιορισμοί
  let limits = [];
  if (which.L) {
    limits = vars.map((_, j) => {
      let lo = model.nonneg ? 0 : -Infinity; let hi = Infinity;
      for (const k of cons) { const y = [...x]; y[j] += 1; const a = (model.constraints[k.ci].lhs(y)[k.t] - model.constraints[k.ci].rhs(y)[k.t]) - (k.lhs - k.rhs); if (Math.abs(a) < 1e-12) continue; const room = k.op === '<=' ? (k.rhs - k.lhs) / a : k.op === '>=' ? (k.lhs - k.rhs) / -a : 0;
        if (k.op === '=') { lo = Math.max(lo, x[j]); hi = Math.min(hi, x[j]); continue; }
        const lim = x[j] + room; if ((k.op === '<=' && a > 0) || (k.op === '>=' && a < 0)) hi = Math.min(hi, lim); else lo = Math.max(lo, lim); }
      const at = (v) => { if (!Number.isFinite(v)) return null; const y = [...x]; y[j] = v; const o = model.objective(y); setValues(vars, x); return o; };
      return { lo, hi, oLo: at(lo), oHi: at(hi) };
    });
  }
  setValues(vars, keep ? x : orig);
  const si0 = obj.si; const cur = S.wb.sheets[S.si]; const ref = (si, r, c) => abs(si, { r1: r, c1: c, r2: r, c2: c }); const sense = model.sense === 'max' ? 'Μέγ.' : model.sense === 'min' ? 'Ελάχ.' : `Τιμή ${model.target}`;
  const stamp = `Δημιουργήθηκε: ${new Date().toLocaleString('el-GR')}`;
  const sheets = [];
  if (which.A) sheets.push(['Αναφορά απαντήσεων', [
    ['Αναφορά απαντήσεων Επίλυσης'], [`Φύλλο εργασίας: [${$('#docName')?.textContent || 'Βιβλίο'}]${S.wb.sheets[si0].name}`], [stamp], [`Μέθοδος: ${res.evo ? 'Εξελικτική' : res.linear ? 'Simplex LP' : 'GRG μη γραμμική'} · Η Επίλυση βρήκε λύση.`], [],
    [`Κελί στόχου (${sense})`], ['Κελί', 'Όνομα', 'Αρχική τιμή', 'Τελική τιμή'], [ref(obj.si, obj.g.r1, obj.g.c1), labelOf(obj.si, obj.g.r1, obj.g.c1), objOrig, objFinal], [],
    ['Κελιά μεταβλητών'], ['Κελί', 'Όνομα', 'Αρχική τιμή', 'Τελική τιμή', 'Ακέραιος'], ...vars.map(([si, r, c], j) => [ref(si, r, c), labelOf(si, r, c), orig[j] ?? 0, x[j], model.ints.includes(j) ? 'Ακέραιος' : model.bins.includes(j) ? 'Δυαδικός' : 'Συνεχής']), [],
    ['Περιορισμοί'], ['Κελί', 'Όνομα', 'Τιμή κελιού', 'Τύπος', 'Κατάσταση', 'Περιθώριο'], ...cons.map((k) => [ref(k.si, k.r, k.c), labelOf(k.si, k.r, k.c), k.lhs, k.text, k.binding ? 'Δεσμευτικός' : 'Μη δεσμευτικός', k.slack])]]);
  if (which.S) sheets.push(['Αναφορά ευαισθησίας', [
    ['Αναφορά ευαισθησίας Επίλυσης'], [`Φύλλο εργασίας: ${S.wb.sheets[si0].name}`], [stamp], [],
    ['Κελιά μεταβλητών'], ['Κελί', 'Όνομα', 'Τελική τιμή', 'Μειωμένο κόστος', 'Συντελεστής στόχου'], ...vars.map(([si, r, c], j) => [ref(si, r, c), labelOf(si, r, c), x[j], round(reduced[j]), round(objCoef[j])]), [],
    ['Περιορισμοί'], ['Κελί', 'Όνομα', 'Τελική τιμή', 'Σκιώδης τιμή', 'Δεξί μέλος'], ...cons.map((k, i) => [ref(k.si, k.r, k.c), labelOf(k.si, k.r, k.c), k.lhs, round(shadow[i]), k.rhs])]]);
  if (which.L) sheets.push(['Αναφορά ορίων', [
    ['Αναφορά ορίων Επίλυσης'], [`Φύλλο εργασίας: ${S.wb.sheets[si0].name}`], [stamp], [],
    ['Στόχος'], ['Κελί', 'Όνομα', 'Τιμή'], [ref(obj.si, obj.g.r1, obj.g.c1), labelOf(obj.si, obj.g.r1, obj.g.c1), objFinal], [],
    ['Μεταβλητές'], ['Κελί', 'Όνομα', 'Τιμή', 'Κάτω όριο', 'Αποτέλεσμα στόχου', 'Άνω όριο', 'Αποτέλεσμα στόχου'], ...vars.map(([si, r, c], j) => [ref(si, r, c), labelOf(si, r, c), x[j], fin(limits[j].lo), limits[j].oLo, fin(limits[j].hi), limits[j].oHi])]]);
  S.doc.structural('Αναφορές Επίλυσης', () => {
    for (const [title, rows] of sheets) {
      let name = title; let k = 1; while (S.wb.sheetIndex(`${name} ${k}`) >= 0) k++; name = `${name} ${k}`;
      const at = S.wb.sheets.indexOf(S.wb.sheets[si0]); const sh = S.wb.addSheet(name, at); const si = S.wb.sheets.indexOf(sh);
      const bold = intern(S.wb, { font: { b: true } }); const head = intern(S.wb, { font: { b: true }, border: { b: { style: 'thin', color: '#808080' } } });
      rows.forEach((row, r) => row.forEach((v, c) => { S.wb.setCell(si, r, c + 1, { v: v ?? null }); const cell = sh.cell(r, c + 1); if (cell && (r === 0 || (row.length === 1 && typeof v === 'string'))) cell.s = bold; if (cell && rows[r + 1] && /^(Κελί)$/.test(row[0])) cell.s = head; }));
      sh.cols.set(1, { w: 90 }); sh.cols.set(2, { w: 170 }); for (let c = 3; c <= 7; c++) sh.cols.set(c, { w: 110 });
    }
  }, snapSel());
  { const i = S.wb.sheets.indexOf(cur); S.si = -1; const m = await import('./sheets.js'); m.activateSheet(i); m.renderTabs(); }
}
const round = (v) => (typeof v === 'number' ? +v.toPrecision(10) : v);
const fin = (v) => (Number.isFinite(v) ? v : v > 0 ? '1E+30' : '-1E+30');

registerMenu('whatIfMenu', () => [{ label: 'Αναζήτηση στόχου…', icon: 'crosshair', fn: goalSeekDialog }, { label: 'Επίλυση (Solver)…', icon: 'sigma-square', fn: solverDialog }]);
Object.assign(commands, { goalSeek: goalSeekDialog, solver: solverDialog });
void MAX_ROWS;
