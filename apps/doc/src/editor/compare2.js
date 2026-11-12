// Σύγκριση εγγράφων με διατήρηση μορφοποίησης: στοίχιση μπλοκ (LCS) αναδρομικά σε λίστες/πίνακες,
// διαφορές λέξεων/χαρακτήρων μέσα στις παραγράφους με τα δικά τους σημάδια, και επισήμανση αλλαγών
// μορφοποίησης (formatChange) εκεί όπου το κείμενο είναι ίδιο αλλά διαφέρει η μορφή.
import { DOMParser as PMParser } from '@tiptap/pm/model';
import { getHTMLFromFragment } from '@tiptap/core';

const TRACK = new Set(['insertion', 'deletion', 'formatChange', 'comment']);
const OBJ = '￼';

export function parseHtml(schema, html) { const d = document.createElement('div'); d.innerHTML = html || '<p></p>'; return PMParser.fromSchema(schema).parse(d); }
export const toHtml = (schema, doc) => getHTMLFromFragment(doc.content, schema);

function lcs(A, B) {
  const n = A.length; const m = B.length;
  if (n * m > 6e6) return null;
  const dp = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = A[i] === B[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
  const out = []; let i = 0; let j = 0;
  while (i < n && j < m) { if (A[i] === B[j]) out.push(['eq', i++, j++]); else if (dp[i + 1][j] >= dp[i][j + 1]) out.push(['del', i++, -1]); else out.push(['ins', -1, j++]); }
  while (i < n) out.push(['del', i++, -1]); while (j < m) out.push(['ins', -1, j++]);
  return out;
}

export function compareDocs(schema, docA, docB, o = {}) {
  const date = new Date().toISOString();
  const authB = o.authB || 'Αναθεωρημένο'; const authA = o.combine ? authB : o.authA || authB;
  const M = schema.marks;
  const insM = M.insertion.create({ author: authB, date }); const delM = M.deletion.create({ author: authA, date });
  const norm = (s) => { let x = s; if (o.case === false) x = x.toLocaleLowerCase('el'); if (o.ws === false) x = x.replace(/\s+/g, ' '); if (o.punct === false) x = x.replace(/[.,;:!?«»"'()\-–—…]/g, ''); return x; };
  let stats = { ins: 0, del: 0, fmt: 0 };

  /* ---------- εσωτερικό παραγράφου ---------- */
  const units = (node) => { // [{ch, marks} | {node}]
    const u = [];
    node.forEach((c) => { if (c.isText) for (const ch of c.text) u.push({ ch, marks: c.marks }); else u.push({ node: c, ch: OBJ }); });
    return u;
  };
  const tokens = (u) => { // ομάδες μονάδων ανά λέξη/κενό/χαρακτήρα
    const t = []; let cur = null; const kind = (x) => (x.node ? 'o' : /\s/.test(x.ch) ? 's' : /[\p{L}\p{N}_]/u.test(x.ch) ? 'w' : 'p');
    for (const x of u) {
      const k = kind(x);
      if (o.lvl !== 'char' && cur && k === cur.k && (k === 'w' || k === 's')) { cur.u.push(x); continue; }
      cur = { k, u: [x] }; t.push(cur);
    }
    for (const x of t) x.key = x.k === 'o' ? 'o:' + JSON.stringify(x.u[0].node.toJSON()) : norm(x.u.map((y) => y.ch).join(''));
    return t;
  };
  const keyOf = (marks) => marks.filter((m) => !TRACK.has(m.type.name)).map((m) => JSON.stringify(m.toJSON())).sort();
  const pushText = (out, ch, marks) => { const l = out[out.length - 1]; if (l && l.t && l.marks.length === marks.length && l.marks.every((m, i) => m.eq(marks[i]))) l.t += ch; else out.push({ t: ch, marks }); };
  const allow = (parent, mark) => parent.type.allowsMarkType(mark.type);
  function inline(a, b) {
    const ua = units(a); const ub = units(b); const ta = tokens(ua); const tb = tokens(ub);
    const ops = lcs(ta.map((x) => x.key), tb.map((x) => x.key)) || [...ta.map((_, i) => ['del', i, -1]), ...tb.map((_, j) => ['ins', -1, j])];
    const out = []; // {t, marks} | {node}
    const add = (x, extra) => {
      if (x.node) { out.push({ node: extra && allow(b, extra) ? x.node.mark(extra.addToSet(x.node.marks)) : x.node }); return; }
      let marks = x.marks.filter((m) => !TRACK.has(m.type.name)); if (extra && allow(b, extra)) marks = extra.addToSet(marks);
      pushText(out, x.ch, marks);
    };
    for (const [op, i, j] of ops) {
      if (op === 'del') { stats.del++; for (const x of ta[i].u) add(x, delM); }
      else if (op === 'ins') { stats.ins++; for (const x of tb[j].u) add(x, insM); }
      else {
        const A = ta[i].u; const B = tb[j].u;
        B.forEach((x, k) => {
          const y = A[k];
          if (o.fmt === false || x.node || !y || y.node || !M.formatChange || !allow(b, M.formatChange)) return add(x);
          const ka = keyOf(y.marks); const kb = keyOf(x.marks);
          if (ka.join('|') === kb.join('|')) return add(x);
          const added = x.marks.filter((m) => !TRACK.has(m.type.name) && !ka.includes(JSON.stringify(m.toJSON()))).map((m) => m.toJSON());
          const removed = y.marks.filter((m) => !TRACK.has(m.type.name) && !kb.includes(JSON.stringify(m.toJSON()))).map((m) => m.toJSON());
          if (k === 0) stats.fmt++;
          add(x, M.formatChange.create({ author: authB, date, added: added.length ? added : null, removed: removed.length ? removed : null }));
        });
      }
    }
    return out.map((x) => (x.node ? x.node : schema.text(x.t, x.marks)));
  }

  /* ---------- μπλοκ ---------- */
  const withAttr = (n, k, v) => (k in n.attrs ? n.type.create({ ...n.attrs, [k]: v }, n.content, n.marks) : n);
  function markAll(n, kind) {
    const m = kind === 'ins' ? insM : delM;
    if (n.isTextblock) {
      stats[kind]++;
      const kids = []; n.forEach((c) => { if (!allow(n, m)) kids.push(c); else if (c.isText) kids.push(c.mark(m.addToSet(c.marks))); else kids.push(c.mark(m.addToSet(c.marks))); });
      return withAttr(n.type.create(n.attrs, kids, n.marks), 'tcPara', { kind, author: m.attrs.author, date });
    }
    if (n.isLeaf) return n;
    const kids = []; n.forEach((c) => kids.push(markAll(c, kind)));
    let r = n.type.create(n.attrs, kids, n.marks);
    if (n.type.name === 'tableRow') r = withAttr(r, 'tcRow', { kind, author: m.attrs.author, date });
    return r;
  }
  const words = (s) => new Set(s.toLocaleLowerCase('el').split(/\s+/).filter(Boolean));
  const similar = (a, b) => { if (a.type !== b.type) return false; if (!a.isTextblock) return true; const A = words(a.textContent); const B = words(b.textContent); if (!A.size && !B.size) return true; let c = 0; for (const w of A) if (B.has(w)) c++; return c / Math.max(A.size, B.size) >= 0.34; };
  const bkey = (n) => n.type.name + ':' + (n.isLeaf ? JSON.stringify(n.toJSON()) : norm(n.textContent));
  function merge(a, b) {
    if (a.eq(b)) return [b];
    if (a.isTextblock && b.isTextblock) {
      try { const r = b.type.create(b.attrs, inline(a, b), b.marks); r.check(); return [r]; } catch { return [markAll(a, 'del'), markAll(b, 'ins')]; }
    }
    if (a.type === b.type && !a.isLeaf && !(a.type.name === 'tableRow' && a.childCount !== b.childCount)) {
      try { const r = b.type.create(b.attrs, children(a, b), b.marks); r.check(); return [r]; } catch { /* πέφτει παρακάτω */ }
    }
    if (a.isLeaf) return [b];
    return [markAll(a, 'del'), markAll(b, 'ins')];
  }
  function children(a, b) {
    const A = []; a.forEach((c) => A.push(c)); const B = []; b.forEach((c) => B.push(c));
    const ops = lcs(A.map(bkey), B.map(bkey)) || [...A.map((_, i) => ['del', i, -1]), ...B.map((_, j) => ['ins', -1, j])];
    const out = []; let k = 0;
    while (k < ops.length) {
      if (ops[k][0] === 'eq') { out.push(...merge(A[ops[k][1]], B[ops[k][2]])); k++; continue; }
      // κενό: ζεύγη διαγραφών/προσθηκών που μοιάζουν → τροποποίηση
      const dels = []; const inss = []; while (k < ops.length && ops[k][0] !== 'eq') { if (ops[k][0] === 'del') dels.push(A[ops[k][1]]); else inss.push(B[ops[k][2]]); k++; }
      let di = 0;
      for (const bn of inss) {
        let hit = -1; for (let t = di; t < dels.length; t++) if (similar(dels[t], bn) || (dels.length === 1 && inss.length === 1 && dels[t].type === bn.type)) { hit = t; break; }
        if (hit < 0) { out.push(markAll(bn, 'ins')); continue; }
        for (; di < hit; di++) out.push(markAll(dels[di], 'del'));
        out.push(...merge(dels[di++], bn));
      }
      for (; di < dels.length; di++) out.push(markAll(dels[di], 'del'));
    }
    return out;
  }
  const doc = schema.topNodeType.create(docB.attrs, children(docA, docB));
  return { doc, stats };
}
