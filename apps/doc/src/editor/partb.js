// Μέρος Β: επιπλέον ιδιότητες παραγράφου (επίπεδο διάρθρωσης, συμπτυγμένο από προεπιλογή, κατοπτρικές εσοχές, κανόνας διάστιχου,
// «χωρίς διάστημα μεταξύ ίδιου στυλ», χωρίς συλλαβισμό, απόκρυψη αριθμού γραμμής) και χαρακτήρα (χρώμα υπογράμμισης, διαβάθμιση,
// κλίμακα, θέση, kerning, OpenType, περίγραμμα/σκιά/λάμψη/αντανάκλαση κειμένου).
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

const attr = (name, parse, render) => ({ default: null, parseHTML: parse, renderHTML: render });
export const PartBAttrs = Extension.create({
  name: 'partBAttrs',
  addGlobalAttributes() {
    return [
      { types: ['link'], attributes: { title: attr('title', (el) => el.getAttribute('title'), (a) => (a.title ? { title: a.title } : {})) } },
      { types: ['paragraph', 'heading'], attributes: {
        outlineLvl: attr('outlineLvl', (el) => (el.getAttribute('data-outline') ? +el.getAttribute('data-outline') : null), (a) => (a.outlineLvl ? { 'data-outline': a.outlineLvl } : {})),
        collapsedDefault: attr('collapsedDefault', (el) => (el.hasAttribute('data-collapsed') ? true : null), (a) => (a.collapsedDefault ? { 'data-collapsed': '' } : {})),
        mirrorIndents: attr('mirrorIndents', (el) => (el.hasAttribute('data-mirror') ? true : null), (a) => (a.mirrorIndents ? { 'data-mirror': '' } : {})),
        lineRule: attr('lineRule', (el) => el.getAttribute('data-line-rule'), (a) => (a.lineRule ? { 'data-line-rule': a.lineRule, ...(a.lineRule === 'atLeast' && a.lineHeight ? { style: `min-height:${a.lineHeight}` } : {}) } : {})),
        contextual: attr('contextual', (el) => (el.hasAttribute('data-contextual') ? true : null), (a) => (a.contextual ? { 'data-contextual': '' } : {})),
        noHyphen: attr('noHyphen', (el) => (el.hasAttribute('data-nohyphen') ? true : null), (a) => (a.noHyphen ? { 'data-nohyphen': '', style: 'hyphens:manual' } : {})),
        noLineNum: attr('noLineNum', (el) => (el.hasAttribute('data-nolinenum') ? true : null), (a) => (a.noLineNum ? { 'data-nolinenum': '' } : {})),
        dropCapCfg: attr('dropCapCfg', (el) => { try { return JSON.parse(el.getAttribute('data-dc')); } catch { return null; } }, (a) => (a.dropCapCfg ? { 'data-dc': JSON.stringify(a.dropCapCfg), class: a.dropCapCfg.pos === 'margin' ? 'dc-margin' : '', style: `--dc-lines:${a.dropCapCfg.lines || 3};--dc-dist:${(a.dropCapCfg.dist || 0) * 37.8}px;${a.dropCapCfg.font ? `--dc-font:'${a.dropCapCfg.font}';` : ''}` } : {})),
        pBorder: attr('pBorder', (el) => { try { return JSON.parse(el.getAttribute('data-pborder')); } catch { return null; } }, (a) => {
          if (!a.pBorder) return {}; const b = a.pBorder; const line = (k) => (b[k] ? `${b.width || 1}px ${b.style || 'solid'} ${b.color || '#000'}` : 'none');
          return { 'data-pborder': JSON.stringify(b), style: `border-top:${line('top')};border-bottom:${line('bottom')};border-left:${line('left')};border-right:${line('right')};padding:${b.pad ?? 2}px ${b.pad ?? 4}px;${b.shade ? `background:${b.shade};` : ''}` };
        }),
      } },
      { types: ['columns'], attributes: {
        colGap: attr('colGap', (el) => (el.getAttribute('data-gap') ? +el.getAttribute('data-gap') : null), (a) => (a.colGap != null ? { 'data-gap': a.colGap, style: `column-gap:${a.colGap}cm` } : {})),
        colRule: attr('colRule', (el) => (el.hasAttribute('data-rule') ? true : null), (a) => (a.colRule ? { 'data-rule': '', style: 'column-rule:1px solid #999' } : {})),
        colWidths: attr('colWidths', (el) => { try { return JSON.parse(el.getAttribute('data-widths')); } catch { return null; } }, (a) => (a.colWidths ? { 'data-widths': JSON.stringify(a.colWidths) } : {})),
      } },
      { types: ['textBox'], attributes: {
        textDir: attr('textDir', (el) => el.getAttribute('data-tdir'), (a) => (a.textDir ? { 'data-tdir': a.textDir, style: `writing-mode:${a.textDir}` } : {})),
        vAlign: attr('vAlign', (el) => el.getAttribute('data-valign'), (a) => (a.vAlign ? { 'data-valign': a.vAlign, style: `display:flex;flex-direction:column;justify-content:${a.vAlign}` } : {})),
        padX: attr('padX', (el) => (el.getAttribute('data-px') ? +el.getAttribute('data-px') : null), (a) => (a.padX != null ? { 'data-px': a.padX, style: `padding-left:${a.padX}pt;padding-right:${a.padX}pt` } : {})),
        padY: attr('padY', (el) => (el.getAttribute('data-py') ? +el.getAttribute('data-py') : null), (a) => (a.padY != null ? { 'data-py': a.padY, style: `padding-top:${a.padY}pt;padding-bottom:${a.padY}pt` } : {})),
        boxW: attr('boxW', (el) => (el.getAttribute('data-bw') ? +el.getAttribute('data-bw') : null), (a) => (a.boxW ? { 'data-bw': a.boxW, style: `width:${a.boxW}cm;max-width:100%` } : {})),
        boxH: attr('boxH', (el) => (el.getAttribute('data-bh') ? +el.getAttribute('data-bh') : null), (a) => (a.boxH ? { 'data-bh': a.boxH, style: `${a.autofit === false ? 'height' : 'min-height'}:${a.boxH}cm;overflow:hidden` } : {})),
        autofit: { default: true, parseHTML: (el) => el.getAttribute('data-autofit') !== '0', renderHTML: (a) => (a.autofit === false ? { 'data-autofit': '0' } : {}) },
        float: attr('float', (el) => el.getAttribute('data-float'), (a) => (a.float ? { 'data-float': a.float, style: `float:${a.float};margin:${a.float === 'left' ? '0 12pt 6pt 0' : '0 0 6pt 12pt'}` } : {})),
      } },
      { types: ['textStyle'], attributes: {
        underlineColor: attr('underlineColor', (el) => el.getAttribute('data-ul-color'), (a) => (a.underlineColor ? { 'data-ul-color': a.underlineColor, style: `text-decoration-color:${a.underlineColor}` } : {})),
        gradient: attr('gradient', (el) => el.getAttribute('data-gradient'), (a) => (a.gradient ? { 'data-gradient': a.gradient, style: `background-image:linear-gradient(90deg,${a.gradient});-webkit-background-clip:text;background-clip:text;color:transparent` } : {})),
        charScale: attr('charScale', (el) => (el.getAttribute('data-scale') ? +el.getAttribute('data-scale') : null), (a) => (a.charScale && a.charScale !== 100 ? { 'data-scale': a.charScale, style: `display:inline-block;transform:scaleX(${a.charScale / 100});transform-origin:left` } : {})),
        position: attr('position', (el) => (el.getAttribute('data-pos') ? +el.getAttribute('data-pos') : null), (a) => (a.position ? { 'data-pos': a.position, style: `position:relative;top:${-a.position}pt` } : {})),
        kerning: attr('kerning', (el) => (el.hasAttribute('data-kern') ? true : null), (a) => (a.kerning ? { 'data-kern': '', style: 'font-kerning:normal' } : {})),
        ligatures: attr('ligatures', (el) => el.getAttribute('data-liga'), (a) => (a.ligatures ? { 'data-liga': a.ligatures, style: `font-variant-ligatures:${{ none: 'none', standard: 'common-ligatures', contextual: 'common-ligatures contextual', historical: 'historical-ligatures', all: 'common-ligatures discretionary-ligatures historical-ligatures contextual' }[a.ligatures] || 'normal'}` } : {})),
        numForm: attr('numForm', (el) => el.getAttribute('data-numform'), (a) => (a.numForm ? { 'data-numform': a.numForm, style: `font-variant-numeric:${a.numForm}` } : {})),
        stylisticSet: attr('stylisticSet', (el) => el.getAttribute('data-ss'), (a) => (a.stylisticSet ? { 'data-ss': a.stylisticSet, style: `font-feature-settings:"ss${String(a.stylisticSet).padStart(2, '0')}" 1` } : {})),
        textOutline: attr('textOutline', (el) => el.getAttribute('data-outline-text'), (a) => (a.textOutline ? { 'data-outline-text': a.textOutline, style: `-webkit-text-stroke:${a.textOutline}` } : {})),
        textShadow: attr('textShadow', (el) => el.getAttribute('data-tshadow'), (a) => (a.textShadow ? { 'data-tshadow': a.textShadow, style: `text-shadow:${a.textShadow}` } : {})),
        editable: attr('editable', (el) => (el.hasAttribute('data-editable') ? true : null), (a) => (a.editable ? { 'data-editable': '', contenteditable: 'true' } : {})),
        reflection: attr('reflection', (el) => (el.hasAttribute('data-reflect') ? true : null), (a) => (a.reflection ? { 'data-reflect': '', style: '-webkit-box-reflect:below -4px linear-gradient(transparent 40%, rgba(255,255,255,.45))' } : {})),
      } },
    ];
  },
  addProseMirrorPlugins() {
    // «Χωρίς διάστημα μεταξύ παραγράφων ίδιου στυλ»
    return [new Plugin({
      key: new PluginKey('contextualSpacing'),
      props: {
        decorations(st) {
          const decos = []; let prev = null; let prevPos = 0;
          st.doc.forEach((n, pos) => {
            if (prev && n.type === prev.type && (n.attrs.cstyle || null) === (prev.attrs.cstyle || null) && (n.type.name !== 'heading' || n.attrs.level === prev.attrs.level)) {
              if (n.attrs.contextual) decos.push(Decoration.node(pos, pos + n.nodeSize, { style: 'margin-top:0' }));
              if (prev.attrs.contextual) decos.push(Decoration.node(prevPos, prevPos + prev.nodeSize, { style: 'margin-bottom:0' }));
            }
            prev = n; prevPos = pos;
          });
          return decos.length ? DecorationSet.create(st.doc, decos) : null;
        },
      },
    })];
  },
});
