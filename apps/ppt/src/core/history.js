// Αναίρεση και επανάληψη με στιγμιότυπα της παρουσίασης (χωρίς τα πολυμέσα, που μόνο προστίθενται).
const snap = (pres) => { const { media: _media, ...rest } = pres; return JSON.stringify(rest); };

export class History {
  constructor(pres, onChange) { this.pres = pres; this.undoStack = []; this.redoStack = []; this.onChange = onChange; this.last = null; }
  /**
   * Αλλαγή με όνομα (για το μενού αναίρεσης). Με το ίδιο key μέσα σε 1,5″ οι αλλαγές ενώνονται (π.χ. πληκτρολόγηση, μετακίνηση με βέλη).
   * extra: κατάσταση της διεπαφής που επανέρχεται μαζί (τρέχουσα διαφάνεια, επιλογή).
   */
  change(label, fn, { key, ui } = {}) {
    const now = Date.now();
    const merge = key && this.last && this.last.key === key && now - this.last.t < 1500 && this.undoStack.length;
    const before = merge ? null : snap(this.pres);
    const r = fn();
    if (!merge) { this.undoStack.push({ label, state: before, ui }); if (this.undoStack.length > 200) this.undoStack.shift(); }
    this.redoStack = []; this.last = { key, t: now };
    this.onChange?.({ label });
    return r;
  }
  restore(state) { const media = this.pres.media; const o = JSON.parse(state); for (const k of Object.keys(this.pres)) delete this.pres[k]; Object.assign(this.pres, o, { media }); }
  undo() { const e = this.undoStack.pop(); if (!e) return null; this.redoStack.push({ label: e.label, state: snap(this.pres), ui: e.ui }); this.restore(e.state); this.last = null; this.onChange?.({ undo: true }); return e; }
  redo() { const e = this.redoStack.pop(); if (!e) return null; this.undoStack.push({ label: e.label, state: snap(this.pres), ui: e.ui }); this.restore(e.state); this.last = null; this.onChange?.({ redo: true }); return e; }
  get canUndo() { return this.undoStack.length > 0; } get canRedo() { return this.redoStack.length > 0; }
}
