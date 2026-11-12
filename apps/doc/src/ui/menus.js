// Αναπτυσσόμενα μενού της κορδέλας και χειριστές data-*.
import { $, $$, ch, commands, escHtml, handlers, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, selectTab, setDirty, toast, toggleMenu } from '../app/ui.js';
import { shapeSvg } from '../graphics/svg.js';
import { applyDesign } from './design.js';
import { exportAs } from './file.js';
import { colors, useColor } from './home.js';
import { insertCover, insertIcon, insertSvgImage, renderQuickParts } from './insert.js';
import { renderMergeFieldMenu } from './mailings.js';
import { changeLayout, pageDims } from './page.js';
import { renderCitationMenu } from './references.js';
import { setMode } from './review.js';



/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  /* ---------- Μενού κορδέλας ---------- */
  Object.assign(commands, {
    ulMenu: () => toggleMenu('#ulMenu'), findMenu: () => toggleMenu('#findMenu'), homeDeleteMenu: () => toggleMenu('#homeDeleteMenu'), selectMenu: () => toggleMenu('#selectMenu'), stylesMoreMenu: () => toggleMenu('#stylesMoreMenu'), fxMenu: () => toggleMenu('#fxMenu'), bulletMenu: () => toggleMenu('#bulletMenu'),
    numberMenu: () => toggleMenu('#numberMenu'), shadeMenu: () => toggleMenu('#shadeMenu'), borderMenu: () => toggleMenu('#borderMenu'),
    coverMenu: () => toggleMenu('#coverMenu'), shapesMenu: () => toggleMenu('#shapesMenu'), iconsMenu: () => toggleMenu('#iconsMenu'),
    textBoxMenu: () => toggleMenu('#textBoxMenu'), wordArtMenu: () => toggleMenu('#wordArtMenu'), equationMenu: () => toggleMenu('#equationMenu'),
    themeFontsMenu: () => toggleMenu('#themeFontsMenu'), paraSpacingMenu: () => toggleMenu('#paraSpacingMenu'), watermarkMenu: () => toggleMenu('#watermarkMenu'),
    pageColorMenu: () => toggleMenu('#pageColorMenu'), pageBorderMenu: () => toggleMenu('#pageBorderMenu'), marginsMenu: () => toggleMenu('#marginsMenu'),
    orientMenu: () => toggleMenu('#orientMenu'), sizeMenuPage: () => toggleMenu('#sizeMenuPage'), breaksMenu: () => toggleMenu('#breaksMenu'),
    langMenu: () => toggleMenu('#langMenu'), modeMenu: () => toggleMenu('#modeMenu'), cellShadeMenu: () => toggleMenu('#cellShadeMenu'),
    applyShading: () => useColor('shade', colors.shade),
    langMenuStatus: () => { selectTab('review'); setTimeout(() => toggleMenu('#langMenu'), 0); },
  });
  Object.assign(handlers, {
    ul: (v) => { if (v === 'solid') ch().setMark('textStyle', { underlineStyle: null }).setUnderline().run(); else ch().unsetUnderline().setMark('textStyle', { underlineStyle: v }).run(); },
    fx: (v) => ch().setMark('textStyle', { textEffect: v || null }).run(),
    bullet: (v) => {
      if (v === 'none') { if (editor.isActive('bulletList')) ch().toggleBulletList().run(); return; }
      if (!editor.isActive('bulletList')) ch().toggleBulletList().run();
      ch().updateAttributes('bulletList', { listStyle: v === 'disc' ? null : v, bullet: null, bulletImg: null }).run();
    },
    number: (v) => {
      if (v === 'none') { if (editor.isActive('orderedList')) ch().toggleOrderedList().run(); return; }
      if (!editor.isActive('orderedList')) ch().toggleOrderedList().run();
      ch().updateAttributes('orderedList', { numStyle: v === '1' ? null : v, numFmt: null, multilevel: null, numPre: null, numPost: null }).run();
    },
    border: (v) => ch().setParagraphSpacing({ border: v || null }).run(),
    cover: (v) => insertCover(v),
    textbox: (v) => {
      const [style, align] = v.startsWith('sidebar') ? ['accent', v.split('-')[1]] : [v, 'full'];
      const { empty } = editor.state.selection;
      if (!empty) ch().wrapIn('textBox', { style, align }).run();
      else ch().insertContent({ type: 'textBox', attrs: { style, align }, content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Γράψε εδώ το κείμενο του πλαισίου.' }] }] }).run();
    },
    wordart: async (v) => {
      const r = await dialog('Καλλιτεχνικό κείμενο', '<label>Κείμενο</label><input type="text" id="waText" value="Το κείμενό σου εδώ">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εισαγωγή', value: 'ok', primary: true }]);
      const t = $('#waText')?.value.trim();
      if (r !== 'ok' || !t) return;
      ch().insertContent({ type: 'paragraph', attrs: { textAlign: 'center' }, content: [{ type: 'text', text: t, marks: [{ type: 'textStyle', attrs: { fontSize: '36pt', fontFamily: 'Georgia', textEffect: v } }, { type: 'bold' }] }] }).run();
    },
    eq: (v) => ch().insertContent({ type: 'equation', attrs: { latex: v } }).run(),
    tfont: (v) => { const [b, h] = v.split('|'); state.page.design.bodyFont = b; state.page.design.headFont = h; applyDesign(); setDirty(true); },
    pspace: (v) => { state.page.design.pspace = v; applyDesign(); setDirty(true); },
    wm: async (v) => {
      if (v === 'custom') {
        const r = await dialog('Προσαρμοσμένο υδατογράφημα', `<label>Κείμενο</label><input type="text" id="wmText" value="${escHtml(state.page.design.wm || 'ΕΜΠΙΣΤΕΥΤΙΚΟ')}">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
        if (r !== 'ok') return; v = $('#wmText').value.trim();
      }
      state.page.design.wm = v; applyDesign(); setDirty(true);
    },
    pborder: (v) => { state.page.design.pageBorder = v; applyDesign(); setDirty(true); },
    margins: (v) => changeLayout({ margins: v }),
    orient: (v) => changeLayout({ orientation: v }),
    psize: (v) => changeLayout({ size: v }),
    mode: (v) => setMode(v),
    lang: (v) => { state.lang = v; editor.view.dom.setAttribute('lang', v); $('#stLang').textContent = { el: 'Ελληνικά', en: 'English', de: 'Deutsch', fr: 'Français', es: 'Español', it: 'Italiano' }[v]; toast('Η γλώσσα επιμέλειας άλλαξε. Ο ορθογραφικός έλεγχος χρησιμοποιεί τα λεξικά των Windows.'); },
    frameSet: (v) => ch().updateAttributes('image', { frame: v || null }).run(),
    imgSize: (v) => {
      const d = pageDims(); const w = Math.round(((d.w - d.ml - d.mr) * +v) / 100);
      const n = editor.state.selection.node; if (!n) return;
      const ratio = n.attrs.height && n.attrs.width ? n.attrs.height / n.attrs.width : null;
      ch().updateAttributes('image', { width: w, height: ratio ? Math.round(w * ratio) : null }).run();
    },
    export: (v) => exportAs(v),
    shape: (v) => insertSvgImage(shapeSvg(v, colors.shapeColor || '#c7d2fe'), 200),
    icon: (v) => insertIcon(v),
    tstyle: (v) => ch().updateAttributes('table', { tstyle: v === 'grid' ? null : v }).run(),
  });
  document.addEventListener('click', (e) => {
    const el = e.target.closest('[data-ul],[data-fx],[data-bullet],[data-number],[data-border],[data-cover],[data-textbox],[data-wordart],[data-eq],[data-tfont],[data-pspace],[data-wm],[data-pborder],[data-margins],[data-orient],[data-psize],[data-mode],[data-lang],[data-frame-set],[data-img-size],[data-export],[data-shape],[data-icon],[data-tstyle]');
    if (!el || el.closest('.ProseMirror')) return;
    for (const [k, fn] of Object.entries(handlers)) {
      const attr = 'data-' + k.replace(/[A-Z]/g, (m) => '-' + m.toLowerCase());
      if (el.hasAttribute(attr)) { e.preventDefault(); closeMenus(); fn(el.getAttribute(attr)); return; }
    }
  });
  $$('.menu button, .btn[data-frame-set], .btn[data-img-size], .tstyle').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));
  Object.assign(commands, {
    quickPartsMenu: () => { renderQuickParts(); toggleMenu('#quickPartsMenu'); },
    docThemesMenu: () => toggleMenu('#docThemesMenu'), colorsMenu: () => toggleMenu('#colorsMenu'),
    tocMenu: () => toggleMenu('#tocMenu'), fnNavMenu: () => toggleMenu('#fnNavMenu'), bibMenu: () => toggleMenu('#bibMenu'),
    citationMenu: () => { renderCitationMenu(); toggleMenu('#citationMenu'); },
    mergeStartMenu: () => toggleMenu('#mergeStartMenu'), recipientsMenu: () => toggleMenu('#recipientsMenu'),
    mergeFieldMenu: () => { renderMergeFieldMenu(); toggleMenu('#mergeFieldMenu'); }, finishMenu: () => toggleMenu('#finishMenu'),
    translateMenu: () => toggleMenu('#translateMenu'), markupMenu: () => toggleMenu('#markupMenu'), compareMenu: () => toggleMenu('#compareMenu'),
    immersiveMenu: () => toggleMenu('#immersiveMenu'), imagesMenu: () => toggleMenu('#imagesMenu'), effectsMenu: () => toggleMenu('#effectsMenu'), headerMenu: () => toggleMenu('#headerMenu'), footerMenu: () => toggleMenu('#footerMenu'), styleSetMenu: () => toggleMenu('#styleSetMenu'), screenshotMenu: () => toggleMenu('#screenshotMenu'), objectMenu: () => toggleMenu('#objectMenu'),
  });
}
