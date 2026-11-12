// Ελεγκτής εγγράφου: όλες οι αλλαγές από τη διεπαφή περνούν από εδώ, ώστε να καταγράφονται για αναίρεση/επανάληψη.
import { key } from '../engine/address.js';
import { workbookToJSON, restoreWorkbook } from './serialize.js';

const clone = (c) => (c ? { v: c.v ?? null, f: c.f ?? null, s: c.s, q: c.q } : null);
const same = (a, b) => (!a && !b) || (a && b && a.v === b.v && a.f === b.f && (a.s || 0) === (b.s || 0) && !!a.q === !!b.q);

export class Doc {
  /** Άγκιστρα (doc, εγγραφή, 'push'|'undo'|'redo'), π.χ. για την παρακολούθηση αλλαγών. */
  static hooks = [];
  constructor(wb) {
    this.wb = wb; this.undoStack = []; this.redoStack = []; this.rec = null; this.dirty = false; this.listeners = new Set(); this.limit = 200;
  }
  on(fn) { this.listeners.add(fn); return () => this.listeners.delete(fn); }
  emit(e) { for (const fn of this.listeners) fn(e); }

  /* ---------- καταγραφή ---------- */
  /** Ομαδική αλλαγή με μία εγγραφή αναίρεσης. sel: η επιλογή πριν (για επαναφορά). */
  change(label, fn, sel) {
    if (this.readOnly && !this.rec) { this.onBlocked?.(label); return undefined; }
    const outer = !this.rec;
    if (outer) this.rec = { cells: new Map(), lines: new Map(), parts: new Map(), label, sel };
    let res;
    try { res = this.wb.transact(fn); }
    finally {
      if (outer) {
        const r = this.rec; this.rec = null;
        const items = []; for (const [, it] of r.cells) { it.after = clone(this.wb.sheets[it.si]?.cells.get(key(it.r, it.c))); if (!same(it.before, it.after)) items.push(it); }
        const lines = []; for (const [, it] of r.lines) { const m = this.lineMap(it.si, it.axis); it.after = m.has(it.i) ? { ...m.get(it.i) } : null; if (JSON.stringify(it.before) !== JSON.stringify(it.after)) lines.push(it); }
        const parts = []; for (const [, it] of r.parts) { it.after = this.partGet(it.si, it.prop); if (it.before !== it.after) parts.push(it); }
        if (items.length || lines.length || parts.length) this.push({ type: 'patch', label, items, lines, parts, sel });
      }
    }
    return res;
  }
  /** Δομική αλλαγή (εισαγωγή/διαγραφή γραμμών, φύλλα): στιγμιότυπο πριν/μετά. */
  structural(label, fn, sel) {
    if (this.readOnly) { this.onBlocked?.(label); return undefined; }
    const before = workbookToJSON(this.wb); const res = fn(); const after = workbookToJSON(this.wb);
    this.push({ type: 'snap', label, before, after, sel }); return res;
  }
  push(e) { for (const h of Doc.hooks) h(this, e, 'push'); this.undoStack.push(e); if (this.undoStack.length > this.limit) this.undoStack.shift(); this.redoStack = []; this.touch(); }
  touch() { this.dirty = true; this.emit({ type: 'change' }); }
  capture(si, r, c) { if (!this.rec) return; const k = si + ':' + key(r, c); if (!this.rec.cells.has(k)) this.rec.cells.set(k, { si, r, c, before: clone(this.wb.sheets[si].cells.get(key(r, c))) }); }
  lineMap(si, axis) { const sh = this.wb.sheets[si]; return axis === 'row' ? sh.rows : sh.cols; }
  captureLine(si, axis, i) { if (!this.rec) return; const k = `${si}:${axis}:${i}`; if (!this.rec.lines.has(k)) { const m = this.lineMap(si, axis); this.rec.lines.set(k, { si, axis, i, before: m.has(i) ? { ...m.get(i) } : null }); } }

  /** Καταγραφή ενός τμήματος του φύλλου (merges, cf, validations, props…) πριν αλλάξει. */
  capturePart(si, prop) { if (!this.rec) return; const k = si + ':' + prop; if (!this.rec.parts.has(k)) this.rec.parts.set(k, { si, prop, before: this.partGet(si, prop) }); }
  partGet(si, prop) { const sh = this.wb.sheets[si]; let v = prop === 'tables' ? this.wb.tables : prop === 'wbprops' ? this.wb.props : sh?.[prop]; if (v instanceof Map) v = { __map: [...v] }; return JSON.stringify(v ?? null); }
  partSet(si, prop, json) { let v = JSON.parse(json); if (v && v.__map) v = new Map(v.__map); if (prop === 'tables') this.wb.tables = v || []; else if (prop === 'wbprops') this.wb.props = v || {}; else if (this.wb.sheets[si]) this.wb.sheets[si][prop] = v ?? (prop === 'props' ? {} : []); }
  /** Αλλαγή τμήματος φύλλου με αναίρεση: fn(τρέχουσα τιμή) μπορεί να την τροποποιήσει. */
  part(label, si, prop, fn, sel) { return this.change(label, () => { this.capturePart(si, prop); return fn(); }, sel); }

  /* ---------- πράξεις κελιών ---------- */
  input(si, r, c, text) { this.capture(si, r, c); const old = this.wb.sheets[si].cells.get(key(r, c)); this.wb.setInput(si, r, c, text); const now = this.wb.sheets[si].cells.get(key(r, c)); if (old?.s != null && now && now.s == null) now.s = old.s; else if (old?.s && !now && text === '') this.wb.setCell(si, r, c, { s: old.s }); }
  /** Ορισμός ακατέργαστων δεδομένων κελιού ({v,f,s,q} ή null). */
  put(si, r, c, d) {
    this.capture(si, r, c);
    if (!d) return this.wb.setCell(si, r, c, { v: null, f: null, s: 0 });
    this.wb.setCell(si, r, c, { v: d.f != null ? null : d.v ?? null, f: d.f ?? null, s: d.s || 0, textPrefix: d.q });
  }
  /** Αλλαγή μόνο του στυλ ενός κελιού (κρατά τιμή/τύπο). */
  styleCell(si, r, c, s) {
    this.capture(si, r, c); const cell = this.wb.sheets[si].cells.get(key(r, c));
    if (cell) { cell.s = s || undefined; if (!s && cell.v == null && cell.f == null) this.wb.sheets[si].cells.delete(key(r, c)); this.wb.emit({ type: 'cell', si, r, c }); }
    else if (s) this.wb.sheets[si].cells.set(key(r, c), { v: null, f: null, s });
  }
  setLine(si, axis, i, patch) {
    this.captureLine(si, axis, i); const m = this.lineMap(si, axis); const cur = { ...(m.get(i) || {}), ...patch };
    for (const k of Object.keys(cur)) if (cur[k] == null || cur[k] === false) delete cur[k];
    if (Object.keys(cur).length) m.set(i, cur); else m.delete(i);
  }

  /* ---------- αναίρεση ---------- */
  apply(e, dir) {
    if (e.type === 'snap') { restoreWorkbook(this.wb, dir < 0 ? e.before : e.after); return; }
    this.wb.transact(() => {
      for (const it of e.items) { const d = dir < 0 ? it.before : it.after; const sh = this.wb.sheets[it.si]; if (!sh) continue; if (!d) this.wb.setCell(it.si, it.r, it.c, { v: null, f: null, s: 0 }); else { this.wb.setCell(it.si, it.r, it.c, { v: d.f != null ? null : d.v, f: d.f, s: d.s || 0, textPrefix: d.q }); } }
      for (const it of e.lines) { const m = this.lineMap(it.si, it.axis); const d = dir < 0 ? it.before : it.after; if (d) m.set(it.i, { ...d }); else m.delete(it.i); }
      for (const it of e.parts || []) this.partSet(it.si, it.prop, dir < 0 ? it.before : it.after);
    });
    this.wb.emit({ type: 'recalc' });
  }
  undo() { const e = this.undoStack.pop(); if (!e) return null; this.apply(e, -1); for (const h of Doc.hooks) h(this, e, 'undo'); this.redoStack.push(e); this.touch(); return e; }
  redo() { const e = this.redoStack.pop(); if (!e) return null; this.apply(e, 1); for (const h of Doc.hooks) h(this, e, 'redo'); this.undoStack.push(e); this.touch(); return e; }
}
