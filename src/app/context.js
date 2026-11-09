// Κοινή κατάσταση, σταθερές και βοηθητικά της εφαρμογής.
export const $ = (s) => document.querySelector(s);
export const $$ = (s) => Array.from(document.querySelectorAll(s));
export { esc as escHtml, debounce } from '../editor/util.js';
export const cmToPt = (cm) => cm * 28.3465;
export const ptToCm = (pt) => pt / 28.3465;

/** Ρυθμίσεις που επιβάλλει ο διαχειριστής (πολιτικές): κλειδί → τιμή. Δεν αλλάζουν από τον χρήστη. */
export const policyLock = {};
export const store = {
  get(k, d) { if (Object.prototype.hasOwnProperty.call(policyLock, k)) return policyLock[k]; try { const v = localStorage.getItem('grafida.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { if (Object.prototype.hasOwnProperty.call(policyLock, k)) return; try { localStorage.setItem('grafida.' + k, JSON.stringify(v)); } catch { /* γεμάτη μνήμη */ } },
  raw(k, d) { try { const v = localStorage.getItem('grafida.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } },
};

// Μεγέθη σελίδας: [πλάτος px, ύψος px (96dpi), πλάτος twips, ύψος twips]
export const PAGE_SIZES = {
  A4: [794, 1123, 11906, 16838], Letter: [816, 1056, 12240, 15840], Legal: [816, 1344, 12240, 20160], A5: [559, 794, 8391, 11906],
  A3: [1123, 1587, 16838, 23811], B5: [665, 945, 9978, 14173], Executive: [696, 1008, 10440, 15120], DL: [831, 416, 12474, 6237],
};
// Προκαθορισμένα περιθώρια όπως στο Word (px στα 96 dpi): Κανονικά, Στενά, Μέτρια, Φαρδιά
export const MARGINS = { normal: 96, narrow: 48, moderate: { t: 96, b: 96, l: 72, r: 72 }, wide: { t: 96, b: 96, l: 192, r: 192 } };
export const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Cambria', 'Georgia', 'Segoe UI', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Garamond', 'Book Antiqua', 'Palatino Linotype', 'Century Gothic', 'Courier New', 'Consolas', 'Comic Sans MS', 'Impact', 'Candara', 'Constantia', 'Corbel', 'Aptos'];
export const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

export function defaultPage() {
  const font = store.get('defaultFont', 'Calibri');
  const page = {
    size: 'A4', orientation: 'portrait', margins: 'normal', custom: null,
    header: { left: '', right: '' }, footer: { left: '', right: '' },
    design: {
      theme: 'grafida', wm: '', pageColor: '', pageBorder: '', bodyFont: font === 'Calibri' ? '' : font, headFont: '',
      lineNumbers: false, hyphen: false, styleSet: '', citeStyle: 'apa', bodySize: +store.get('defaultSize', 11) || 11,
    },
    props: { title: '', subject: '', author: '', keywords: '', description: '' },
  };
  const ps = store.get('defaultPageSetup', null); if (ps) for (const [k, v] of Object.entries(ps)) if (v != null) page[k] = v;
  page.styles = JSON.parse(JSON.stringify(store.get('defaultStyles', {}) || {}));
  const saved = store.get('defaultDesign', null);
  if (saved) page.design = { ...page.design, ...saved };
  return page;
}

export const state = {
  path: null, name: 'Χωρίς τίτλο', dirty: false, zoom: 100, page: defaultPage(),
  painter: null, activeComment: null, commentsClosedByUser: false, lang: 'el', mode: 'edit',
};

// Ο επεξεργαστής δημιουργείται στο main.js (live binding για όλα τα modules)
export let editor = null;
export function setEditor(e) { editor = e; }
export const ch = () => editor.chain().focus();

// Εντολές κουμπιών (data-cmd) και χειριστές μενού (data-*)
export const commands = {};
export const handlers = {};
