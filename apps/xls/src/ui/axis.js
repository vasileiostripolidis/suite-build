// Γεωμετρία γραμμών/στηλών: προεπιλεγμένο μέγεθος + αραιές εξαιρέσεις (προσαρμοσμένο ύψος/πλάτος, κρυφές).
// pos(i) και index(p) σε O(log n), ώστε να δουλεύει άνετα ως 1.048.576 γραμμές.
export class Axis {
  constructor(def, max) { this.def = def; this.max = max; this.idx = []; this.sz = []; this.pre = [0]; }
  /** map: Map(i → {h|w, hidden}), prop: 'h' ή 'w'. */
  build(map, prop) {
    const list = [];
    for (const [i, o] of map) { if (i >= this.max) continue; const s = o.hidden ? 0 : o[prop] ?? this.def; if (s !== this.def) list.push([i, s]); }
    list.sort((a, b) => a[0] - b[0]);
    this.idx = list.map((x) => x[0]); this.sz = list.map((x) => x[1]);
    this.pre = [0]; for (let k = 0; k < this.sz.length; k++) this.pre.push(this.pre[k] + this.sz[k] - this.def);
    return this;
  }
  /** Πλήθος εξαιρέσεων με δείκτη < i. */
  below(i) { let lo = 0; let hi = this.idx.length; while (lo < hi) { const m = (lo + hi) >> 1; if (this.idx[m] < i) lo = m + 1; else hi = m; } return lo; }
  pos(i) { return i * this.def + this.pre[this.below(i)]; }
  size(i) { const k = this.below(i); return this.idx[k] === i ? this.sz[k] : this.def; }
  /** Ο δείκτης που περιέχει τη θέση p (ή ο τελευταίος). */
  index(p) {
    if (p <= 0) return this.firstVisible(0);
    let lo = 0; let hi = this.max - 1;
    while (lo < hi) { const m = (lo + hi + 1) >> 1; if (this.pos(m) <= p) lo = m; else hi = m - 1; }
    return this.firstVisible(lo);
  }
  firstVisible(i) { while (i < this.max - 1 && this.size(i) === 0) i++; return i; }
  hidden(i) { return this.size(i) === 0; }
}
