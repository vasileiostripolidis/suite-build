// Εξισώσεις, πλαίσια κειμένου, σελιδοδείκτες, εικόνες.
import { Node } from '@tiptap/core';

/* ---------- Εξίσωση (LaTeX → MathML, εμφάνιση με τις μαθηματικές γραμματοσειρές του συστήματος) ---------- */
let temml = null;
async function loadTemml() { if (!temml) temml = (await import('temml')).default; return temml; }
export const Equation = Node.create({
  name: 'equation',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      latex: { default: 'x^2', parseHTML: (el) => el.getAttribute('data-latex') || '' },
      display: { default: false, parseHTML: (el) => el.hasAttribute('data-display') },
      align: { default: null, parseHTML: (el) => el.getAttribute('data-eq-align') },
      num: { default: null, parseHTML: (el) => el.getAttribute('data-eq-num') },
      linear: { default: false, parseHTML: (el) => el.hasAttribute('data-linear') },
    };
  },
  parseHTML() { return [{ tag: 'span[data-latex]', priority: 1000 }]; },
  renderHTML({ node }) { const a = node.attrs; return ['span', { 'data-latex': a.latex, class: 'equation' + (a.display ? ' eq-display' : ''), ...(a.display ? { 'data-display': '' } : {}), ...(a.align ? { 'data-eq-align': a.align } : {}), ...(a.num ? { 'data-eq-num': a.num } : {}), ...(a.linear ? { 'data-linear': '' } : {}) }, a.latex]; },
  addNodeView() {
    return ({ node, editor, getPos }) => {
      const dom = document.createElement('span');
      dom.className = 'equation';
      dom.contentEditable = 'false';
      dom.title = 'Διπλό κλικ για επεξεργασία';
      let cur = node;
      const render = () => {
        const a = cur.attrs;
        dom.className = 'equation' + (a.display ? ' eq-display' : '') + (a.align ? ' eq-' + a.align : '') + (a.linear ? ' eq-linear' : '');
        if (a.num) dom.setAttribute('data-eq-num', a.num); else dom.removeAttribute('data-eq-num');
        if (a.linear) { dom.textContent = a.latex; return; }
        loadTemml().then((t) => {
          try { dom.innerHTML = t.renderToString(a.latex, { displayMode: !!a.display, throwOnError: false }); } catch { dom.textContent = a.latex; }
        });
      };
      render();
      dom.addEventListener('dblclick', () => editor.emit('editEquation', { pos: getPos(), latex: cur.attrs.latex, attrs: cur.attrs }));
      return {
        dom,
        update(n) { if (n.type.name !== 'equation') return false; cur = n; render(); return true; },
        ignoreMutation: () => true,
      };
    };
  },
});
/* ---------- Πλαίσιο κειμένου ---------- */
export const TextBox = Node.create({
  name: 'textBox',
  group: 'block',
  content: 'block+',
  defining: true,
  addAttributes() {
    return {
      align: { default: 'full', parseHTML: (el) => el.getAttribute('data-align') || 'full' },
      style: { default: 'plain', parseHTML: (el) => el.getAttribute('data-box-style') || 'plain' },
    };
  },
  parseHTML() { return [{ tag: 'div[data-textbox]' }]; },
  renderHTML({ HTMLAttributes: a }) {
    return ['div', { 'data-textbox': '', 'data-align': a.align, 'data-box-style': a.style, class: `text-box tb-${a.align} tbs-${a.style}` }, 0];
  },
});

/* ---------- Σελιδοδείκτης ---------- */
export const Bookmark = Node.create({
  name: 'bookmark',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() { return { name: { default: '', parseHTML: (el) => el.getAttribute('data-bookmark') || el.id } }; },
  parseHTML() { return [{ tag: 'span[data-bookmark]' }]; },
  renderHTML({ HTMLAttributes }) { return ['span', { 'data-bookmark': HTMLAttributes.name, id: 'bm-' + HTMLAttributes.name, class: 'bookmark', title: 'Σελιδοδείκτης: ' + HTMLAttributes.name }]; },
});
/* ---------- Εικόνα με αλλαγή μεγέθους, στοίχιση, περίγραμμα ---------- */
export function imageExtension(Image) {
  return Image.extend({
    addAttributes() {
      return {
        ...this.parent?.(),
        align: { default: null, parseHTML: (el) => el.getAttribute('data-align'), renderHTML: (a) => (a.align ? { 'data-align': a.align } : {}) },
        frame: { default: null, parseHTML: (el) => el.getAttribute('data-frame'), renderHTML: (a) => (a.frame ? { 'data-frame': a.frame } : {}) },
        smartart: { default: null, parseHTML: (el) => el.getAttribute('data-smartart'), renderHTML: (a) => (a.smartart ? { 'data-smartart': a.smartart } : {}) },
        // Διάταξη: περιστροφή/αναστροφή, αναδίπλωση κειμένου, ελεύθερη θέση, σειρά, όνομα/απόκρυψη (παράθυρο επιλογής)
        rotate: { default: 0, parseHTML: (el) => +el.getAttribute('data-rotate') || 0, renderHTML: () => ({}) },
        flipH: { default: false, parseHTML: (el) => el.hasAttribute('data-flip-h'), renderHTML: () => ({}) },
        flipV: { default: false, parseHTML: (el) => el.hasAttribute('data-flip-v'), renderHTML: () => ({}) },
        wrap: { default: null, parseHTML: (el) => el.getAttribute('data-wrap'), renderHTML: (a) => (a.wrap ? { 'data-wrap': a.wrap } : {}) },
        posX: { default: 0, parseHTML: (el) => +el.getAttribute('data-x') || 0, renderHTML: () => ({}) },
        posY: { default: 0, parseHTML: (el) => +el.getAttribute('data-y') || 0, renderHTML: () => ({}) },
        dist: { default: null, parseHTML: (el) => (el.getAttribute('data-dist') ? +el.getAttribute('data-dist') : null), renderHTML: () => ({}) },
        z: { default: 0, parseHTML: (el) => +el.getAttribute('data-z') || 0, renderHTML: () => ({}) },
        objName: { default: null, parseHTML: (el) => el.getAttribute('data-name'), renderHTML: (a) => (a.objName ? { 'data-name': a.objName } : {}) },
        hidden: { default: false, parseHTML: (el) => el.hasAttribute('data-hidden-obj'), renderHTML: (a) => (a.hidden ? { 'data-hidden-obj': '' } : {}) },
        origSrc: { default: null, parseHTML: (el) => el.getAttribute('data-orig'), renderHTML: (a) => (a.origSrc ? { 'data-orig': a.origSrc } : {}) },
        fx: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-fx')); } catch { return null; } }, renderHTML: (a) => (a.fx ? { 'data-fx': JSON.stringify(a.fx) } : {}) },
        shape: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-shape')); } catch { return null; } }, renderHTML: (a) => (a.shape ? { 'data-shape': JSON.stringify(a.shape) } : {}) },
        model3d: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-model3d')); } catch { return null; } }, renderHTML: (a) => (a.model3d ? { 'data-model3d': JSON.stringify(a.model3d) } : {}) },
        chart: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-chart')); } catch { return null; } }, renderHTML: (a) => (a.chart ? { 'data-chart': JSON.stringify(a.chart) } : {}) },
        icon: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-icon')); } catch { return null; } }, renderHTML: (a) => (a.icon ? { 'data-icon': JSON.stringify(a.icon) } : {}) },
        linkPath: { default: null, parseHTML: (el) => el.getAttribute('data-link-path'), renderHTML: (a) => (a.linkPath ? { 'data-link-path': a.linkPath } : {}) },
        group: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-group')); } catch { return null; } }, renderHTML: (a) => (a.group ? { 'data-group': JSON.stringify(a.group) } : {}) },
        ole: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-ole')); } catch { return null; } }, renderHTML: (a) => (a.ole ? { 'data-ole': JSON.stringify(a.ole) } : {}) },
        sigline: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-sigline')); } catch { return null; } }, renderHTML: (a) => (a.sigline ? { 'data-sigline': JSON.stringify(a.sigline) } : {}) },
        rot3d: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-rot3d')); } catch { return null; } }, renderHTML: (a) => (a.rot3d ? { 'data-rot3d': JSON.stringify(a.rot3d) } : {}) },
        ink: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-ink')); } catch { return null; } }, renderHTML: (a) => (a.ink ? { 'data-ink': JSON.stringify(a.ink) } : {}) },
        decorative: { default: false, parseHTML: (el) => el.hasAttribute('data-decorative'), renderHTML: (a) => (a.decorative ? { 'data-decorative': '', role: 'presentation' } : {}) },
        lockAnchor: { default: false, parseHTML: (el) => el.hasAttribute('data-lock'), renderHTML: (a) => (a.lockAnchor ? { 'data-lock': '' } : {}) },
        layoutCss: {
          default: null, parseHTML: () => null,
          renderHTML: (a) => {
            const tf = []; if (a.rot3d && (a.rot3d.x || a.rot3d.y)) tf.push(`perspective(${a.rot3d.persp || 600}px) rotateX(${-(a.rot3d.x || 0)}deg) rotateY(${a.rot3d.y || 0}deg)`); if (a.rotate) tf.push(`rotate(${a.rotate}deg)`); if (a.flipH) tf.push('scaleX(-1)'); if (a.flipV) tf.push('scaleY(-1)');
            const st = []; if (tf.length) st.push(`transform:${tf.join(' ')}`);
            const free = a.wrap === 'behind' || a.wrap === 'front';
            if (free) st.push(`translate:${a.posX || 0}px ${a.posY || 0}px`);
            if (a.dist != null && (a.wrap === 'square' || a.wrap === 'tight')) st.push(`--wrap-dist:${a.dist}px`);
            if (a.z) st.push(`--z:${a.z}`);
            // το nodeView αντικαθιστά όλο το style σε κάθε ενημέρωση· κρατάμε εδώ και το μέγεθος
            if (a.width) st.push(`width:${a.width}px`); if (a.height) st.push(`height:${a.height}px`);
            return { ...(a.rotate ? { 'data-rotate': a.rotate } : {}), ...(a.flipH ? { 'data-flip-h': '' } : {}), ...(a.flipV ? { 'data-flip-v': '' } : {}), ...(free ? { 'data-x': a.posX || 0, 'data-y': a.posY || 0 } : {}), ...(a.dist != null ? { 'data-dist': a.dist } : {}), ...(a.z ? { 'data-z': a.z } : {}), ...(st.length ? { style: st.join(';') } : {}) };
          },
        },
      };
    },
  }).configure({ allowBase64: true, inline: false, resize: { enabled: true, minWidth: 30, minHeight: 30, alwaysPreserveAspectRatio: true } });
}
