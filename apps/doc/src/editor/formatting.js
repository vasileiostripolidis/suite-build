// Μορφοποίηση παραγράφου & χαρακτήρων, πίνακες, αλλαγή πεζών/κεφαλαίων.
import { Extension } from '@tiptap/core';

// Διάταξη σελίδας ως χαρακτηριστικό του εγγράφου: έτσι οι αλλαγές περιθωρίων/μεγέθους/προσανατολισμού
// μπαίνουν στο ιστορικό αναίρεσης (Ctrl+Z / Ctrl+Y) όπως στο Word.
export const PageLayoutAttr = Extension.create({
  name: 'pageLayoutAttr',
  addGlobalAttributes() { return [{ types: ['doc'], attributes: { pageLayout: { default: null, rendered: false } } }]; },
});

// Στυλ πίνακα και σκίαση κελιών
export const TableExtra = Extension.create({
  name: 'tableExtra',
  addGlobalAttributes() {
    return [
      { types: ['table'], attributes: { tstyle: { default: null, parseHTML: (el) => el.getAttribute('data-tstyle'), renderHTML: (a) => (a.tstyle ? { 'data-tstyle': a.tstyle } : {}) }, tso: { default: null, parseHTML: (el) => { const v = el.getAttribute('data-tso'); if (!v) return null; const o = {}; v.split(' ').forEach((k) => { o[k] = true; }); return o; }, renderHTML: (a) => { const k = a.tso ? Object.keys(a.tso).filter((x) => a.tso[x]) : []; return k.length ? { 'data-tso': k.join(' ') } : {}; } } } },
      { types: ['table'], attributes: {
        talign: { default: null, parseHTML: (el) => el.getAttribute('data-talign'), renderHTML: (a) => (a.talign ? { 'data-talign': a.talign } : {}) },
        tindent: { default: null, parseHTML: (el) => (el.getAttribute('data-tindent') ? +el.getAttribute('data-tindent') : null), renderHTML: (a) => (a.tindent ? { 'data-tindent': a.tindent, style: `margin-left:${a.tindent}pt !important` } : {}) },
        twidth: { default: null, parseHTML: (el) => (el.getAttribute('data-twidth') ? +el.getAttribute('data-twidth') : null), renderHTML: (a) => (a.twidth ? { 'data-twidth': a.twidth, style: `width:${a.twidth}% !important` } : {}) },
        tlayout: { default: null, parseHTML: (el) => el.getAttribute('data-tlayout'), renderHTML: (a) => (a.tlayout ? { 'data-tlayout': a.tlayout } : {}) },
        tborder: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-tborder')); } catch { return null; } }, renderHTML: (a) => (a.tborder ? { 'data-tborder': JSON.stringify(a.tborder), style: `--tb-style:${a.tborder.style || 'solid'};--tb-width:${a.tborder.width || 1}px;--tb-color:${a.tborder.color || '#000'}` } : {}) },
        cellPad: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-cellpad')); } catch { return null; } }, renderHTML: (a) => (a.cellPad ? { 'data-cellpad': JSON.stringify(a.cellPad), style: `--cp-t:${a.cellPad.t ?? 2}pt;--cp-b:${a.cellPad.b ?? 2}pt;--cp-l:${a.cellPad.l ?? 5}pt;--cp-r:${a.cellPad.r ?? 5}pt` } : {}) },
        twrap: { default: null, parseHTML: (el) => el.getAttribute('data-twrap'), renderHTML: (a) => (a.twrap ? { 'data-twrap': a.twrap } : {}) },
        ttitle: { default: null, parseHTML: (el) => el.getAttribute('data-ttitle') || el.getAttribute('title'), renderHTML: (a) => (a.ttitle ? { 'data-ttitle': a.ttitle, title: a.ttitle } : {}) },
        tdesc: { default: null, parseHTML: (el) => el.getAttribute('data-tdesc'), renderHTML: (a) => (a.tdesc ? { 'data-tdesc': a.tdesc, 'aria-description': a.tdesc } : {}) },
      } },
      { types: ['tableRow'], attributes: {
        rheight: { default: null, parseHTML: (el) => (el.getAttribute('data-rh') ? +el.getAttribute('data-rh') : null), renderHTML: (a) => (a.rheight ? { 'data-rh': a.rheight, 'data-hrule': a.hrule || 'atLeast', style: `height:${a.rheight}pt` } : {}) },
        hrule: { default: null, parseHTML: (el) => el.getAttribute('data-hrule'), renderHTML: () => ({}) },
        cantSplit: { default: false, parseHTML: (el) => el.hasAttribute('data-cant-split'), renderHTML: (a) => (a.cantSplit ? { 'data-cant-split': '' } : {}) },
        repeat: { default: false, parseHTML: (el) => el.hasAttribute('data-repeat'), renderHTML: (a) => (a.repeat ? { 'data-repeat': '' } : {}) },
      } },
      { types: ['tableCell', 'tableHeader'], attributes: {
        valign: { default: null, parseHTML: (el) => el.getAttribute('data-valign'), renderHTML: (a) => (a.valign ? { 'data-valign': a.valign, style: `vertical-align:${a.valign}` } : {}) },
        textDir: { default: null, parseHTML: (el) => el.getAttribute('data-tdir'), renderHTML: (a) => (a.textDir ? { 'data-tdir': a.textDir } : {}) },
        cborders: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-cb')); } catch { return null; } }, renderHTML: (a) => (a.cborders ? { 'data-cb': JSON.stringify(a.cborders), style: Object.entries(a.cborders).map(([k, v]) => `border-${{ t: 'top', b: 'bottom', l: 'left', r: 'right' }[k]}:${v === 'none' ? 'none' : v} !important`).join(';') } : {}) },
      } },
      { types: ['tableCell', 'tableHeader'], attributes: { background: { default: null, parseHTML: (el) => el.getAttribute('data-bg') || el.style.backgroundColor || null, renderHTML: (a) => (a.background ? { 'data-bg': a.background, style: `background-color:${a.background}` } : {}) } } },
    ];
  },
});

export const ParagraphFormat = Extension.create({
  name: 'paragraphFormat',
  addGlobalAttributes() {
    return [{
      types: ['paragraph', 'heading'],
      attributes: {
        lineHeight: {
          default: null,
          parseHTML: (el) => { const v = el.style.lineHeight || ''; if (!v) return null; const m = v.match(/^calc\(\s*([\d.]+)\s*\*/); return m ? m[1] : v; },
          // όπως στο Word: τα «πολλαπλά» διάστιχα πολλαπλασιάζουν το φυσικό ύψος γραμμής της γραμματοσειράς (--lhr), όχι το μέγεθός της
          renderHTML: (a) => (a.lineHeight ? { style: `line-height:${/^[\d.]+$/.test(String(a.lineHeight)) ? `calc(${a.lineHeight} * var(--lhr, 1))` : a.lineHeight}` } : {}),
        },
        indent: {
          default: 0,
          parseHTML: (el) => { const m = parseFloat(el.style.marginLeft); return m ? Math.round((m / 36) * 1000) / 1000 : 0; },
          renderHTML: (a) => (a.indent ? { style: `margin-left:${a.indent * 36}pt` } : {}),
        },
        // μέγεθος του σημαδιού παραγράφου (όπως στο Word ορίζει το ελάχιστο ύψος γραμμής)
        markSize: {
          default: null,
          parseHTML: (el) => (el.style.fontSize && /pt$/.test(el.style.fontSize) ? parseFloat(el.style.fontSize) : null),
          renderHTML: (a) => (a.markSize ? { style: `font-size:${a.markSize}pt` } : {}),
        },
        spaceBefore: {
          default: null,
          parseHTML: (el) => (el.style.marginTop ? parseFloat(el.style.marginTop) : null),
          renderHTML: (a) => (a.spaceBefore != null ? { style: `margin-top:${a.spaceBefore}pt` } : {}),
        },
        spaceAfter: {
          default: null,
          parseHTML: (el) => (el.style.marginBottom ? parseFloat(el.style.marginBottom) : null),
          renderHTML: (a) => (a.spaceAfter != null ? { style: `margin-bottom:${a.spaceAfter}pt` } : {}),
        },
        titleStyle: {
          default: false,
          parseHTML: (el) => el.classList.contains('doc-title-style'),
          renderHTML: (a) => (a.titleStyle ? { class: 'doc-title-style' } : {}),
        },
      },
    }];
  },
  addCommands() {
    const types = ['paragraph', 'heading'];
    return {
      setLineHeight: (lh) => ({ commands }) => types.map((t) => commands.updateAttributes(t, { lineHeight: lh })).some(Boolean),
      setParagraphSpacing: (attrs) => ({ commands }) => types.map((t) => commands.updateAttributes(t, attrs)).some(Boolean),
      changeIndent: (delta) => ({ state, tr, dispatch }) => {
        const { from, to } = state.selection;
        let changed = false;
        state.doc.nodesBetween(from, to, (node, pos) => {
          if (types.includes(node.type.name)) {
            const v = Math.max(0, Math.min(10, (node.attrs.indent || 0) + delta));
            if (v !== node.attrs.indent) { tr.setNodeMarkup(pos, undefined, { ...node.attrs, indent: v }); changed = true; }
          }
        });
        if (changed && dispatch) dispatch(tr);
        return changed;
      },
    };
  },
});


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
          renderHTML: (a) => (a.underlineStyle ? { 'data-underline': a.underlineStyle, style: `text-decoration-line:underline;text-decoration-style:${['thick', 'words', 'dotDash', 'dotDotDash', 'longDash'].includes(a.underlineStyle) ? ({ dotDash: 'dashed', dotDotDash: 'dotted', longDash: 'dashed' }[a.underlineStyle] || 'solid') : a.underlineStyle};${a.underlineStyle === 'thick' ? 'text-decoration-thickness:2.5px;' : ''}` } : {}),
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

export function changeCase(editor, mode) {
  const { state } = editor;
  const { from, to, empty } = state.selection;
  if (empty) return;
  const tr = state.tr;
  let atSentenceStart = true;
  state.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText) return;
    const s = Math.max(from, pos); const e = Math.min(to, pos + node.nodeSize);
    const txt = node.text.slice(s - pos, e - pos);
    let out = txt;
    if (mode === 'upper') out = txt.toLocaleUpperCase('el-GR');
    else if (mode === 'lower') out = txt.toLocaleLowerCase('el-GR');
    else if (mode === 'title') out = txt.toLocaleLowerCase('el-GR').replace(/(^|[\s(«"'])(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase('el-GR'));
    else if (mode === 'sentence') {
      out = '';
      for (const ch of txt.toLocaleLowerCase('el-GR')) {
        if (atSentenceStart && /\p{L}/u.test(ch)) { out += ch.toLocaleUpperCase('el-GR'); atSentenceStart = false; } else out += ch;
        if (/[.!;?]/.test(ch)) atSentenceStart = true;
      }
    }
    if (out !== txt) tr.replaceWith(tr.mapping.map(s), tr.mapping.map(e), state.schema.text(out, node.marks));
  });
  editor.view.dispatch(tr);
}
