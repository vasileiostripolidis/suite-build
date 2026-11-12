// Επιπλέον ιδιότητες μορφοποίησης όπως στο Word: κατεύθυνση RTL, κατανεμημένη στοίχιση, έλεγχος σελιδοποίησης,
// στηλοθέτες, περίγραμμα/σκίαση χαρακτήρων, στυλ χαρακτήρα, ασιατική διάταξη, φωνητικός οδηγός, ορισμός κουκκίδων/αρίθμησης.
import { Extension, Node, mergeAttributes } from '@tiptap/core';

const attr = (name, opts = {}) => ({
  default: opts.default ?? null,
  parseHTML: opts.parse || ((el) => { const v = el.getAttribute('data-' + name); return v == null ? (opts.default ?? null) : (opts.bool ? true : opts.json ? JSON.parse(v) : v); }),
  renderHTML: opts.render || ((a) => (a[opts.key || name] == null || a[opts.key || name] === false || a[opts.key || name] === (opts.default ?? null) ? {} : { ['data-' + name]: opts.json ? JSON.stringify(a[opts.key || name]) : opts.bool ? '' : a[opts.key || name] })),
});

export const ExtraFormat = Extension.create({
  name: 'extraFormat',
  addGlobalAttributes() {
    return [{
      types: ['paragraph', 'heading'],
      attributes: {
        dir: { default: null, parseHTML: (el) => el.getAttribute('dir'), renderHTML: (a) => (a.dir ? { dir: a.dir } : {}) },
        distributed: attr('distributed', { bool: true, default: false }),
        keepNext: attr('keep-next', { bool: true, default: false, key: 'keepNext', parse: (el) => el.hasAttribute('data-keep-next') }),
        keepLines: attr('keep-lines', { bool: true, default: false, key: 'keepLines', parse: (el) => el.hasAttribute('data-keep-lines') }),
        noWidow: attr('no-widow', { bool: true, default: false, key: 'noWidow', parse: (el) => el.hasAttribute('data-no-widow') }),
        pageBreakBefore: attr('break-before', { bool: true, default: false, key: 'pageBreakBefore', parse: (el) => el.hasAttribute('data-break-before') }),
        // διαχωριστικό στυλ (Ctrl+Alt+Enter): η παράγραφος συνεχίζει στην ίδια γραμμή με την επόμενη
        runIn: attr('run-in', { bool: true, default: false, key: 'runIn', parse: (el) => el.hasAttribute('data-run-in') }),
        tabs: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-tabs')); } catch { return null; } }, renderHTML: (a) => (a.tabs?.length ? { 'data-tabs': JSON.stringify(a.tabs) } : {}) },
      },
    }, {
      types: ['textStyle'],
      attributes: {
        charBorder: { default: null, parseHTML: (el) => (el.hasAttribute('data-cborder') ? true : null), renderHTML: (a) => (a.charBorder ? { 'data-cborder': '', class: 'char-border' } : {}) },
        charShading: { default: null, parseHTML: (el) => (el.hasAttribute('data-cshade') ? true : null), renderHTML: (a) => (a.charShading ? { 'data-cshade': '', class: 'char-shade' } : {}) },
        cstyle: { default: null, parseHTML: (el) => el.getAttribute('data-cstyle'), renderHTML: (a) => (a.cstyle ? { 'data-cstyle': a.cstyle } : {}) },
        enclose: { default: null, parseHTML: (el) => el.getAttribute('data-enclose'), renderHTML: (a) => (a.enclose ? { 'data-enclose': a.enclose, class: 'enclose-' + a.enclose } : {}) },
        twoLines: { default: null, parseHTML: (el) => (el.hasAttribute('data-two-lines') ? true : null), renderHTML: (a) => (a.twoLines ? { 'data-two-lines': '', class: 'two-lines' } : {}) },
        combine: { default: null, parseHTML: (el) => (el.hasAttribute('data-combine') ? true : null), renderHTML: (a) => (a.combine ? { 'data-combine': '', class: 'combine-chars' } : {}) },
        fitWidth: { default: null, parseHTML: (el) => el.getAttribute('data-fit'), renderHTML: (a) => (a.fitWidth ? { 'data-fit': a.fitWidth, style: `display:inline-block;width:${a.fitWidth}em;text-align:justify;text-align-last:justify;white-space:nowrap` } : {}) },
      },
    }, {
      types: ['bulletList'],
      attributes: {
        bullet: { default: null, parseHTML: (el) => el.getAttribute('data-bullet'), renderHTML: (a) => (a.bullet ? { 'data-bullet': a.bullet, style: `--bullet:"${String(a.bullet).replace(/"/g, '\\"')}"` } : {}) },
        bulletImg: { default: null, parseHTML: (el) => el.getAttribute('data-bullet-img'), renderHTML: (a) => (a.bulletImg ? { 'data-bullet-img': a.bulletImg, style: `list-style-image:url("${a.bulletImg}")` } : {}) },
        bulletColor: { default: null, parseHTML: (el) => el.getAttribute('data-bullet-color'), renderHTML: (a) => (a.bulletColor ? { 'data-bullet-color': a.bulletColor, style: `--bullet-color:${a.bulletColor}` } : {}) },
      },
    }, {
      types: ['orderedList'],
      attributes: {
        numFmt: { default: null, parseHTML: (el) => el.getAttribute('data-numfmt'), renderHTML: (a) => (a.numFmt ? { 'data-numfmt': a.numFmt } : {}) },
        numPre: { default: '', parseHTML: (el) => el.getAttribute('data-pre') || '', renderHTML: (a) => (a.numPre ? { 'data-pre': a.numPre, style: `--num-pre:"${a.numPre.replace(/"/g, '\\"')}"` } : {}) },
        numPost: { default: null, parseHTML: (el) => el.getAttribute('data-post'), renderHTML: (a) => (a.numPost != null ? { 'data-post': a.numPost, style: `--num-post:"${a.numPost.replace(/"/g, '\\"')}"` } : {}) },
        multilevel: { default: null, parseHTML: (el) => el.getAttribute('data-ml'), renderHTML: (a) => (a.multilevel ? { 'data-ml': a.multilevel } : {}) },
      },
    }, {
      types: ['bulletList', 'orderedList'],
      attributes: {
        numPos: { default: null, parseHTML: (el) => (el.getAttribute('data-numpos') ? +el.getAttribute('data-numpos') : null), renderHTML: (a) => (a.numPos != null ? { 'data-numpos': a.numPos, style: `--num-pos:${a.numPos}pt` } : {}) },
        textIndent: { default: null, parseHTML: (el) => (el.getAttribute('data-tindent') ? +el.getAttribute('data-tindent') : null), renderHTML: (a) => (a.textIndent != null ? { 'data-tindent': a.textIndent, style: `padding-left:${a.textIndent}pt` } : {}) },
        follow: { default: null, parseHTML: (el) => el.getAttribute('data-follow'), renderHTML: (a) => (a.follow ? { 'data-follow': a.follow } : {}) },
      },
    }];
  },
});

/* ---------- Φωνητικός οδηγός (ruby) ---------- */
export const Ruby = Node.create({
  name: 'ruby',
  group: 'inline',
  inline: true,
  atom: true,
  addAttributes() { return { base: { default: '' }, text: { default: '' }, align: { default: 'center' } }; },
  parseHTML() { return [{ tag: 'ruby', getAttrs: (el) => ({ base: [...el.childNodes].filter((n) => n.nodeName !== 'RT' && n.nodeName !== 'RP').map((n) => n.textContent).join(''), text: el.querySelector('rt')?.textContent || '' }) }]; },
  renderHTML({ node, HTMLAttributes }) { return ['ruby', mergeAttributes(HTMLAttributes, { 'data-ruby': '' }), node.attrs.base, ['rt', {}, node.attrs.text]]; },
  renderText({ node }) { return node.attrs.base; },
});

