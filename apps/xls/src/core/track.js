// Παρακολούθηση αλλαγών (όπως το «Track Changes» του Excel): όταν είναι ενεργή, κάθε αλλαγή τιμής/τύπου
// κελιού καταγράφεται ως αναθεώρηση στο wb.props.track = { on, highlight, seq, revs:[…] }.
// Αναθεώρηση: { id, entry, sheet, r, c, old:{v,f}|null, now:{v,f}|null, user, time } ή
// { id, entry, kind:'struct', label, user, time } για δομικές αλλαγές (γραμμές/στήλες/φύλλα), που καταγράφονται μόνο στο ιστορικό.
import { key } from '../engine/address.js';

export const trackOn = (wb) => !!wb.props.track?.on;
const vf = (d) => (d && (d.v != null || d.f != null) ? { v: d.v ?? null, f: d.f ?? null } : null);
const sameVF = (a, b) => (!a && !b) || (a && b && a.v === b.v && a.f === b.f);

/** Καταγραφή μιας νέας εγγραφής αναίρεσης ως αναθεωρήσεις. */
export function recordEntry(wb, e, user, time = new Date().toISOString()) {
  const t = wb.props.track; if (!t?.on) return [];
  t.revs ||= []; t.seq ||= 0; e.tid ||= 't' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  const out = [];
  if (e.type === 'snap') { if (/Παρακολούθηση/.test(e.label)) return out; out.push({ id: ++t.seq, entry: e.tid, kind: 'struct', label: e.label, user, time }); }
  else for (const it of e.items || []) {
    const old = vf(it.before); const now = vf(it.after); if (sameVF(old, now)) continue; // μόνο μορφοποίηση
    const sh = wb.sheets[it.si]; if (!sh) continue;
    out.push({ id: ++t.seq, entry: e.tid, sheet: sh.name, r: it.r, c: it.c, old, now, user, time });
  }
  t.revs.push(...out); e.trevs = out; return out;
}
/** Αναίρεση/επανάληψη εγγραφής: αφαιρεί/επαναφέρει τις αναθεωρήσεις της. */
export function undoEntry(wb, e) { const t = wb.props.track; if (!t?.revs || !e.tid) return; t.revs = t.revs.filter((x) => x.entry !== e.tid); }
export function redoEntry(wb, e) { const t = wb.props.track; if (!t?.on || !e.trevs?.length) return; const have = new Set(t.revs.map((x) => x.id)); t.revs.push(...e.trevs.filter((x) => !have.has(x.id))); t.revs.sort((a, b) => a.id - b.id); }

/** Εκκρεμείς αλλαγές ανά κελί (η αρχική «παλιά» τιμή και η τελευταία «νέα»). */
export function pending(wb, sheetName) {
  const m = new Map();
  for (const x of wb.props.track?.revs || []) {
    if (x.kind || x.done || (sheetName && x.sheet !== sheetName)) continue;
    const k = x.sheet + '!' + key(x.r, x.c); const cur = m.get(k);
    if (cur) { cur.now = x.now; cur.user = x.user; cur.time = x.time; cur.ids.push(x.id); cur.n++; }
    else m.set(k, { sheet: x.sheet, r: x.r, c: x.c, old: x.old, now: x.now, user: x.user, time: x.time, ids: [x.id], n: 1 });
  }
  return [...m.values()];
}
/** Σήμανση αναθεωρήσεων ως ολοκληρωμένων (αποδοχή/απόρριψη) — μένουν στο ιστορικό. */
export function resolve(wb, ids, how) { const s = new Set(ids); for (const x of wb.props.track?.revs || []) if (s.has(x.id)) x.done = how; }
export const showVal = (d) => (d == null ? '<κενό>' : d.f != null ? '=' + d.f : d.v === true ? 'TRUE' : d.v === false ? 'FALSE' : String(d.v));
/** Γραμμές για το φύλλο «Ιστορικό». */
export function historyRows(wb, colName) {
  const head = ['Αρ. ενέργειας', 'Ημερομηνία', 'Ώρα', 'Χρήστης', 'Αλλαγή', 'Φύλλο', 'Περιοχή', 'Νέα τιμή', 'Παλιά τιμή', 'Ενέργεια'];
  const rows = (wb.props.track?.revs || []).map((x) => {
    const d = new Date(x.time); const date = isNaN(d) ? '' : d.toLocaleDateString('el-GR'); const tm = isNaN(d) ? '' : d.toLocaleTimeString('el-GR', { hour: '2-digit', minute: '2-digit' });
    const act = x.done === 'accept' ? 'Αποδοχή' : x.done === 'reject' ? 'Απόρριψη' : '';
    if (x.kind) return [x.id, date, tm, x.user, x.label, '', '', '', '', act];
    return [x.id, date, tm, x.user, 'Αλλαγή κελιού', x.sheet, colName(x.c) + (x.r + 1), showVal(x.now), showVal(x.old), act];
  });
  return [head, ...rows];
}
