// Ελαφρύς αναλυτής XML (χωρίς DOM, λειτουργεί και στο node για τις δοκιμές).
// Δέντρο: { n: τοπικό όνομα, q: πλήρες όνομα, a: {ιδιότητες}, c: [παιδιά: στοιχεία ή κείμενο] }

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
export function decode(s) {
  if (s.indexOf('&') < 0) return s;
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (m, e) => (e[0] === '#' ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : +e.slice(1)) : ENT[e] ?? m));
}
export function parseXML(src) {
  const root = { n: '#root', q: '#root', a: {}, c: [] }; const stack = [root]; let i = 0; const L = src.length;
  if (src.charCodeAt(0) === 0xfeff) i = 1;
  while (i < L) {
    const lt = src.indexOf('<', i);
    if (lt < 0) { addText(stack, src.slice(i)); break; }
    if (lt > i) addText(stack, src.slice(i, lt));
    const c1 = src[lt + 1];
    if (c1 === '?') { i = src.indexOf('?>', lt) + 2; continue; }
    if (c1 === '!') {
      if (src.startsWith('<!--', lt)) { i = src.indexOf('-->', lt) + 3; continue; }
      if (src.startsWith('<![CDATA[', lt)) { const e = src.indexOf(']]>', lt); stack[stack.length - 1].c.push(src.slice(lt + 9, e)); i = e + 3; continue; }
      i = src.indexOf('>', lt) + 1; continue; // DOCTYPE
    }
    if (c1 === '/') { const e = src.indexOf('>', lt); if (stack.length > 1) stack.pop(); i = e + 1; continue; }
    // ετικέτα ανοίγματος
    let j = lt + 1; while (j < L && !/[\s/>]/.test(src[j])) j++;
    const q = src.slice(lt + 1, j); const colon = q.indexOf(':'); const el = { n: colon >= 0 ? q.slice(colon + 1) : q, q, a: {}, c: [] };
    // ιδιότητες
    for (;;) {
      while (j < L && /\s/.test(src[j])) j++;
      const ch = src[j];
      if (ch === '>') { j++; stack[stack.length - 1].c.push(el); stack.push(el); break; }
      if (ch === '/') { j += 2; stack[stack.length - 1].c.push(el); break; }
      let k = j; while (k < L && src[k] !== '=' && !/[\s/>]/.test(src[k])) k++;
      const an = src.slice(j, k); while (k < L && /\s/.test(src[k])) k++;
      if (src[k] !== '=') { el.a[an] = ''; j = k; continue; }
      k++; while (/\s/.test(src[k])) k++;
      const qch = src[k]; const end = src.indexOf(qch, k + 1);
      el.a[an] = decode(src.slice(k + 1, end)); j = end + 1;
    }
    i = j;
  }
  return root.c.find((x) => typeof x === 'object') || root;
}
function addText(stack, t) { const top = stack[stack.length - 1]; if (top === stack[0]) return; top.c.push(decode(t)); }
export const kids = (el, name) => (el ? el.c.filter((x) => typeof x === 'object' && (!name || x.n === name)) : []);
export const kid = (el, name) => (el ? el.c.find((x) => typeof x === 'object' && x.n === name) : undefined);
/** Όλο το κείμενο ενός στοιχείου (αναδρομικά). */
export function text(el) { if (!el) return ''; let s = ''; for (const x of el.c) s += typeof x === 'string' ? x : text(x); return s; }
/** Πρώτος απόγονος με το όνομα (αναζήτηση σε βάθος). */
export function find(el, name) { if (!el) return; for (const x of el.c) { if (typeof x !== 'object') continue; if (x.n === name) return x; const f = find(x, name); if (f) return f; } }

/* ---------- γραφή ---------- */
export const esc = (s) => String(s).replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, (c) => `_x${c.charCodeAt(0).toString(16).padStart(4, '0')}_`);
export const escA = (s) => esc(s).replace(/"/g, '&quot;').replace(/\n/g, '&#10;').replace(/\r/g, '&#13;').replace(/\t/g, '&#9;');
/** Στοιχείο ως κείμενο: tag('c', {r:'A1'}, inner) */
export function tag(name, attrs = {}, inner = null) {
  let s = '<' + name; for (const [k, v] of Object.entries(attrs)) if (v != null && v !== false) s += ` ${k}="${escA(v === true ? 1 : v)}"`;
  return inner == null || inner === '' ? s + '/>' : s + '>' + inner + '</' + name + '>';
}
export const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
/** Αποκωδικοποίηση «_x000D_» κ.λπ. των κειμένων του Excel. */
export const unescX = (s) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));
