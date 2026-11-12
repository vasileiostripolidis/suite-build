// Κοινή κατάσταση της διεπαφής.
export const S = {
  books: [], // ανοιχτά σημειωματάρια: { nb, path, dirty }
  book: null, // τρέχον (στοιχείο του books)
  sec: null, // τρέχουσα ενότητα (αντικείμενο)
  page: null, // τρέχουσα σελίδα (αντικείμενο)
  tool: 'type', // 'type' | 'pen' | 'hl' | 'eraser'
  pen: { color: '#1f1f1f', size: 2 }, hl: { color: '#ffe14d', size: 14 },
  zoom: 1, pageSel: [], // επιλεγμένες σελίδες (id) στη λίστα, με Ctrl/Shift
  search: null, // { q, results } όταν φαίνονται αποτελέσματα αναζήτησης
};
export const $ = (s, el = document) => el.querySelector(s);
export const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const listeners = new Map();
/** Γεγονότα: 'books' (λίστα σημειωματαρίων), 'sections', 'pages', 'page' (νέα τρέχουσα σελίδα), 'changed', 'tool'. */
export function on(ev, fn) { if (!listeners.has(ev)) listeners.set(ev, new Set()); listeners.get(ev).add(fn); }
export function emit(ev, data) { for (const fn of listeners.get(ev) || []) fn(data); }
export const commands = {};
export function toast(msg, ms = 3200) { const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg; $('#toasts').appendChild(t); setTimeout(() => t.remove(), ms); }
export const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
