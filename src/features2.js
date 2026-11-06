// Γραφίδα — περισσότερες δυνατότητες τύπου επεξεργαστή κειμένου:
// εξισώσεις, πλαίσια κειμένου, αρχίγραμμα, σκίαση/περιγράμματα παραγράφου, στυλ υπογράμμισης, εφέ κειμένου,
// παραπομπές & βιβλιογραφία, λεζάντες, σελιδοδείκτες, αλλαγή στήλης, στυλ λιστών.
import { Extension, Mark, Node, mergeAttributes } from '@tiptap/core';

const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/* ---------- Επιπλέον ιδιότητες χαρακτήρων (μέσα στο textStyle) ---------- */
export const CharFormat = Extension.create({
  name: 'charFormat',
  addGlobalAttributes() {
    return [{
      types: ['textStyle'],
      attributes: {
        letterSpacing: {
          default: null,
          parseHTML: (el) => el.style.letterSpacing || null,
          renderHTML: (a) => (a.letterSpacing ? { style: `letter-spacing:${a.letterSpacing}` } : {}),
        },
        textTransform: {
          default: null,
          parseHTML: (el) => el.style.textTransform || null,
          renderHTML: (a) => (a.textTransform ? { style: `text-transform:${a.textTransform}` } : {}),
        },
        fontVariant: {
          default: null,
          parseHTML: (el) => el.style.fontVariant || el.style.fontVariantCaps || null,
          renderHTML: (a) => (a.fontVariant ? { style: `font-variant:${a.fontVariant}` } : {}),
        },
        textEffect: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-effect'),
          renderHTML: (a) => (a.textEffect ? { 'data-effect': a.textEffect, class: 'fx-' + a.textEffect } : {}),
        },
        underlineStyle: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-underline'),
          renderHTML: (a) => (a.underlineStyle ? { 'data-underline': a.underlineStyle, style: `text-decoration-line:underline;text-decoration-style:${a.underlineStyle === 'thick' ? 'solid' : a.underlineStyle};${a.underlineStyle === 'thick' ? 'text-decoration-thickness:2.5px;' : ''}` } : {}),
        },
        doubleStrike: {
          default: null,
          parseHTML: (el) => (el.getAttribute('data-dstrike') ? true : null),
          renderHTML: (a) => (a.doubleStrike ? { 'data-dstrike': '1', style: 'text-decoration-line:line-through;text-decoration-style:double' } : {}),
        },
        hidden: {
          default: null,
          parseHTML: (el) => (el.getAttribute('data-hidden') ? true : null),
          renderHTML: (a) => (a.hidden ? { 'data-hidden': '1', class: 'hidden-text' } : {}),
        },
      },
    }];
  },
});

/* ---------- Παράγραφος: σκίαση, περιγράμματα, αρχίγραμμα, εσοχή πρώτης γραμμής, δεξιά εσοχή, λεζάντα ---------- */
export const ParagraphExtra = Extension.create({
  name: 'paragraphExtra',
  addGlobalAttributes() {
    return [{
      types: ['paragraph', 'heading'],
      attributes: {
        shading: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-shading'),
          renderHTML: (a) => (a.shading ? { 'data-shading': a.shading, style: `background-color:${a.shading};padding:2pt 4pt` } : {}),
        },
        border: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-border'),
          renderHTML: (a) => (a.border ? { 'data-border': a.border, class: 'pb-' + a.border } : {}),
        },
        dropCap: {
          default: false,
          parseHTML: (el) => el.hasAttribute('data-dropcap'),
          renderHTML: (a) => (a.dropCap ? { 'data-dropcap': '', class: 'drop-cap' } : {}),
        },
        firstLine: {
          default: null,
          parseHTML: (el) => (el.style.textIndent ? parseFloat(el.style.textIndent) : null),
          renderHTML: (a) => (a.firstLine ? { style: `text-indent:${a.firstLine}pt` } : {}),
        },
        indentRight: {
          default: null,
          parseHTML: (el) => (el.style.marginRight ? parseFloat(el.style.marginRight) : null),
          renderHTML: (a) => (a.indentRight ? { style: `margin-right:${a.indentRight}pt` } : {}),
        },
        caption: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-caption'),
          renderHTML: (a) => (a.caption ? { 'data-caption': a.caption, class: 'caption caption-' + a.caption } : {}),
        },
        pstyle: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-pstyle'),
          renderHTML: (a) => (a.pstyle ? { 'data-pstyle': a.pstyle, class: 'ps-' + a.pstyle } : {}),
        },
      },
    }, {
      types: ['orderedList'],
      attributes: {
        numStyle: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-num') || (['a', 'A', 'i', 'I'].includes(el.getAttribute('type')) ? el.getAttribute('type') : null),
          renderHTML: (a) => (a.numStyle ? { 'data-num': a.numStyle } : {}),
        },
      },
    }, {
      types: ['bulletList'],
      attributes: {
        listStyle: {
          default: null,
          parseHTML: (el) => el.getAttribute('data-list-style'),
          renderHTML: (a) => (a.listStyle ? { 'data-list-style': a.listStyle } : {}),
        },
      },
    }];
  },
});

/* ---------- Εξίσωση (LaTeX → MathML, εμφάνιση με τις μαθηματικές γραμματοσειρές του συστήματος) ---------- */
let temml = null;
async function loadTemml() { if (!temml) temml = (await import('temml')).default; return temml; }
export const Equation = Node.create({
  name: 'equation',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() { return { latex: { default: 'x^2', parseHTML: (el) => el.getAttribute('data-latex') || '' } }; },
  parseHTML() { return [{ tag: 'span[data-latex]', priority: 1000 }]; },
  renderHTML({ HTMLAttributes }) { return ['span', { 'data-latex': HTMLAttributes.latex, class: 'equation' }, HTMLAttributes.latex]; },
  addNodeView() {
    return ({ node, editor, getPos }) => {
      const dom = document.createElement('span');
      dom.className = 'equation';
      dom.contentEditable = 'false';
      dom.title = 'Διπλό κλικ για επεξεργασία';
      const render = (latex) => {
        loadTemml().then((t) => {
          try { dom.innerHTML = t.renderToString(latex, { displayMode: false, throwOnError: false }); } catch { dom.textContent = latex; }
        });
      };
      render(node.attrs.latex);
      dom.addEventListener('dblclick', () => editor.emit('editEquation', { pos: getPos(), latex: node.attrs.latex }));
      return {
        dom,
        update(n) { if (n.type.name !== 'equation') return false; render(n.attrs.latex); return true; },
        ignoreMutation: () => true,
      };
    };
  },
});
export function latexToText(latex) {
  // απλή γραμμική μορφή για εξαγωγή
  return String(latex).replace(/\\frac\{([^}]*)\}\{([^}]*)\}/g, '($1)/($2)').replace(/\\sqrt\{([^}]*)\}/g, '√($1)')
    .replace(/\^\{([^}]*)\}/g, '^($1)').replace(/_\{([^}]*)\}/g, '_($1)').replace(/\\(alpha|beta|gamma|delta|pi|sigma|theta|lambda|mu|omega|Omega|Delta|Sigma)/g, (m, g) => ({ alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', pi: 'π', sigma: 'σ', theta: 'θ', lambda: 'λ', mu: 'μ', omega: 'ω', Omega: 'Ω', Delta: 'Δ', Sigma: 'Σ' }[g]))
    .replace(/\\(cdot|times)/g, '·').replace(/\\pm/g, '±').replace(/\\infty/g, '∞').replace(/\\leq/g, '≤').replace(/\\geq/g, '≥').replace(/\\neq/g, '≠').replace(/\\sum/g, '∑').replace(/\\int/g, '∫').replace(/[{}\\]/g, '');
}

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

/* ---------- Αλλαγή στήλης ---------- */
export const ColumnBreak = Node.create({
  name: 'columnBreak',
  group: 'block',
  atom: true,
  parseHTML() { return [{ tag: 'div[data-column-break]' }]; },
  renderHTML() { return ['div', { 'data-column-break': '', class: 'column-break' }]; },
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

/* ---------- Παραπομπή & βιβλιογραφία ---------- */
export const Citation = Node.create({
  name: 'citation',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      author: { default: '', parseHTML: (el) => el.getAttribute('data-author') || '' },
      year: { default: '', parseHTML: (el) => el.getAttribute('data-year') || '' },
      title: { default: '', parseHTML: (el) => el.getAttribute('data-title') || '' },
      publisher: { default: '', parseHTML: (el) => el.getAttribute('data-publisher') || '' },
    };
  },
  parseHTML() { return [{ tag: 'span[data-citation]' }]; },
  renderHTML({ HTMLAttributes: a }) {
    return ['span', { 'data-citation': '', 'data-author': a.author, 'data-year': a.year, 'data-title': a.title, 'data-publisher': a.publisher, class: 'citation' }, citationText(a)];
  },
});
export const citationText = (a) => `(${(a.author || '').split(/[,;]/)[0].trim().split(' ').pop() || 'Άγνωστος'}, ${a.year || 'χ.χ.'})`;
export const bibEntry = (a) => `${a.author || 'Άγνωστος'} (${a.year || 'χ.χ.'}). ${a.title ? a.title + '.' : ''} ${a.publisher || ''}`.trim();
export function collectSources(doc) {
  const seen = new Map();
  doc.descendants((n) => {
    if (n.type.name !== 'citation') return;
    const k = `${n.attrs.author}|${n.attrs.year}|${n.attrs.title}`;
    if (!seen.has(k)) seen.set(k, n.attrs);
  });
  return [...seen.values()].sort((a, b) => (a.author || '').localeCompare(b.author || '', 'el'));
}

function autoListNode(name, tag, title, build) {
  return Node.create({
    name,
    group: 'block',
    atom: true,
    selectable: true,
    parseHTML() { return [{ tag: `div[${tag}]` }]; },
    renderHTML() { return ['div', { [tag]: '', class: 'auto-list' }]; },
    addNodeView() {
      return ({ editor }) => {
        const dom = document.createElement('div');
        dom.className = 'auto-list';
        dom.setAttribute(tag, '');
        dom.contentEditable = 'false';
        const render = () => { dom.innerHTML = `<div class="toc-title">${title}</div>` + build(editor.state.doc); };
        render();
        const u = () => render();
        editor.on('update', u);
        return { dom, destroy: () => editor.off('update', u), ignoreMutation: () => true };
      };
    },
  });
}
export const Bibliography = autoListNode('bibliography', 'data-bibliography', 'Βιβλιογραφία', (doc) => {
  const s = collectSources(doc);
  return s.length ? s.map((a) => `<p class="bib">${esc(bibEntry(a))}</p>`).join('') : '<div class="toc-empty">Οι πηγές που αναφέρεις με «Εισαγωγή παραπομπής» θα εμφανίζονται εδώ.</div>';
});
export function listCaptions(doc, kind) {
  const out = []; let n = 0;
  doc.descendants((node) => {
    if (node.type.name === 'paragraph' && node.attrs.caption === kind) { n++; out.push({ n, text: node.textContent }); }
  });
  return out;
}
export const CAPTION_LABEL = { figure: 'Εικόνα', table: 'Πίνακας', equation: 'Εξίσωση' };
export const TableOfFigures = autoListNode('tableOfFigures', 'data-tof', 'Πίνακας εικόνων', (doc) => {
  const c = listCaptions(doc, 'figure');
  return c.length ? c.map((x) => `<p class="bib">Εικόνα ${x.n}: ${esc(x.text)}</p>`).join('') : '<div class="toc-empty">Πρόσθεσε λεζάντες σε εικόνες για να εμφανιστούν εδώ.</div>';
});

/* ---------- Εικόνα με αλλαγή μεγέθους, στοίχιση, περίγραμμα ---------- */
export function imageExtension(Image) {
  return Image.extend({
    addAttributes() {
      return {
        ...this.parent?.(),
        align: { default: null, parseHTML: (el) => el.getAttribute('data-align'), renderHTML: (a) => (a.align ? { 'data-align': a.align } : {}) },
        frame: { default: null, parseHTML: (el) => el.getAttribute('data-frame'), renderHTML: (a) => (a.frame ? { 'data-frame': a.frame } : {}) },
      };
    },
  }).configure({ allowBase64: true, inline: false, resize: { enabled: true, minWidth: 30, minHeight: 30, alwaysPreserveAspectRatio: true } });
}

/* ---------- Σύγκριση εγγράφων (διαφορές λέξεων) ---------- */
export function diffWords(a, b) {
  const A = a.split(/(\s+)/).filter((x) => x !== ''); const B = b.split(/(\s+)/).filter((x) => x !== '');
  const n = A.length; const m = B.length;
  if (n * m > 4e6) return [{ t: 'del', s: a }, { t: 'ins', s: b }];
  const dp = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = A[i] === B[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
  const out = []; let i = 0; let j = 0;
  const push = (t, s) => { const l = out[out.length - 1]; if (l && l.t === t) l.s += s; else out.push({ t, s }); };
  while (i < n && j < m) {
    if (A[i] === B[j]) { push('eq', A[i]); i++; j++; } else if (dp[i + 1][j] >= dp[i][j + 1]) push('del', A[i++]); else push('ins', B[j++]);
  }
  while (i < n) push('del', A[i++]);
  while (j < m) push('ins', B[j++]);
  return out;
}

/* ---------- Γραφήματα & σχήματα ως εικόνες SVG ---------- */
export function chartSvg(type, labels, values, title) {
  const W = 560; const H = 340; const pad = 46;
  const colors = ['#5b45e0', '#f59e0b', '#10b981', '#ef4444', '#3b82f6', '#ec4899', '#14b8a6', '#8b5cf6'];
  const max = Math.max(1, ...values);
  let body = '';
  if (type === 'pie') {
    const total = values.reduce((a, b) => a + b, 0) || 1; let ang = -Math.PI / 2; const cx = 190; const cy = 185; const r = 120;
    values.forEach((v, i) => {
      const a2 = ang + (v / total) * Math.PI * 2;
      const large = a2 - ang > Math.PI ? 1 : 0;
      body += `<path d="M${cx},${cy} L${cx + r * Math.cos(ang)},${cy + r * Math.sin(ang)} A${r},${r} 0 ${large} 1 ${cx + r * Math.cos(a2)},${cy + r * Math.sin(a2)} Z" fill="${colors[i % 8]}" stroke="#fff" stroke-width="2"/>`;
      body += `<rect x="350" y="${80 + i * 24}" width="14" height="14" rx="3" fill="${colors[i % 8]}"/><text x="372" y="${92 + i * 24}" font-size="13">${esc(labels[i])} (${Math.round((v / total) * 100)}%)</text>`;
      ang = a2;
    });
  } else {
    const bw = (W - pad * 2) / values.length;
    for (let k = 0; k <= 4; k++) { const y = H - pad - ((H - pad * 2) * k) / 4; body += `<line x1="${pad}" x2="${W - 10}" y1="${y}" y2="${y}" stroke="#e5e7eb"/><text x="${pad - 6}" y="${y + 4}" font-size="11" text-anchor="end" fill="#6b7280">${Math.round((max * k) / 4)}</text>`; }
    if (type === 'line') {
      const pts = values.map((v, i) => `${pad + bw * i + bw / 2},${H - pad - ((H - pad * 2) * v) / max}`);
      body += `<polyline points="${pts.join(' ')}" fill="none" stroke="${colors[0]}" stroke-width="3" stroke-linejoin="round"/>` + pts.map((p) => `<circle cx="${p.split(',')[0]}" cy="${p.split(',')[1]}" r="4.5" fill="${colors[0]}"/>`).join('');
    } else {
      values.forEach((v, i) => { const h = ((H - pad * 2) * v) / max; body += `<rect x="${pad + bw * i + bw * 0.18}" y="${H - pad - h}" width="${bw * 0.64}" height="${h}" rx="4" fill="${colors[i % 8]}"/>`; });
    }
    labels.forEach((l, i) => { body += `<text x="${pad + bw * i + bw / 2}" y="${H - pad + 18}" font-size="12" text-anchor="middle" fill="#374151">${esc(l)}</text>`; });
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Segoe UI, Arial, sans-serif"><rect width="100%" height="100%" fill="#fff"/><text x="${W / 2}" y="26" font-size="16" font-weight="600" text-anchor="middle" fill="#111827">${esc(title || '')}</text>${body}</svg>`;
}
export const SHAPES = {
  rect: (c) => `<rect x="6" y="6" width="188" height="108" rx="4" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  rounded: (c) => `<rect x="6" y="6" width="188" height="108" rx="22" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  ellipse: (c) => `<ellipse cx="100" cy="60" rx="94" ry="54" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  triangle: (c) => `<polygon points="100,6 194,114 6,114" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  arrow: (c) => `<polygon points="6,40 130,40 130,10 194,60 130,110 130,80 6,80" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  star: (c) => `<polygon points="100,6 124,44 168,48 134,76 146,114 100,94 54,114 66,76 32,48 76,44" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  callout: (c) => `<path d="M10 8 H190 V86 H70 L40 114 L46 86 H10 Z" fill="${c}" stroke="#1f2937" stroke-width="2"/>`,
  line: () => '<line x1="6" y1="60" x2="194" y2="60" stroke="#1f2937" stroke-width="3"/>',
};
export const shapeSvg = (kind, color) => `<svg xmlns="http://www.w3.org/2000/svg" width="200" height="120" viewBox="0 0 200 120">${SHAPES[kind](color)}</svg>`;
export const svgToDataUrl = (svg) => 'data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(svg)));
