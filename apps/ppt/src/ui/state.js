// Κοινή κατάσταση της διεπαφής.
export const S = {
  pres: null, // η παρουσίαση
  hist: null, // αναίρεση/επανάληψη
  cur: 0, // τρέχουσα διαφάνεια
  sel: [], // επιλεγμένα σχήματα (id)
  zoom: 1, fit: true, view: 'normal', // 'normal' | 'sorter' | 'reading'
  editing: null, // { id } σχήμα με ενεργή επεξεργασία κειμένου
  file: null, dirty: false, showNotes: true, grid: false, guides: true, ruler: false,
  clip: null, // εσωτερικό πρόχειρο σχημάτων
};
export const $ = (s, el = document) => el.querySelector(s);
export const $$ = (s, el = document) => [...el.querySelectorAll(s)];
export const slide = () => S.pres.slides[S.cur];
export const selected = () => { const sl = slide(); return sl ? sl.shapes.filter((s) => S.sel.includes(s.id)) : []; };
const listeners = new Map();
/** Γεγονότα της διεπαφής: 'changed' (περιεχόμενο), 'slide' (τρέχουσα διαφάνεια), 'selection', 'pres' (νέα παρουσίαση). */
export function on(ev, fn) { if (!listeners.has(ev)) listeners.set(ev, new Set()); listeners.get(ev).add(fn); }
export function emit(ev, data) { for (const fn of listeners.get(ev) || []) fn(data); }
export const commands = {};
export function toast(msg, ms = 3200) { const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg; $('#toasts').appendChild(t); setTimeout(() => t.remove(), ms); }
export const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
