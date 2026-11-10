// Κοινή κατάσταση της διεπαφής.
export const S = {
  wb: null, doc: null, si: 0,
  zoom: 1, showGrid: true, showHead: true, showFormulas: false,
  sel: { r: 0, c: 0, ar: 0, ac: 0, ranges: [{ r1: 0, c1: 0, r2: 0, c2: 0 }] },
  /** Κατάσταση ανά φύλλο (επιλογή, κύλιση) για επιστροφή στο ίδιο σημείο. */
  perSheet: new Map(),
  copy: null, // { si, r1,c1,r2,c2, cut, id }
  editing: null, // { r, c, origin: 'cell'|'fx', point: {...} }
  highlights: [], // [{ si, r1,c1,r2,c2, color }]
  mode: 'ready',
};
export const $ = (s, el = document) => el.querySelector(s);
export const $$ = (s, el = document) => [...el.querySelectorAll(s)];
export const sheet = () => S.wb.sheets[S.si];
export const lastRange = () => S.sel.ranges[S.sel.ranges.length - 1];
const listeners = new Map();
/** Απλό σύστημα γεγονότων της διεπαφής ('render', 'selection', 'sheets', 'mode'). */
export function on(ev, fn) { if (!listeners.has(ev)) listeners.set(ev, new Set()); listeners.get(ev).add(fn); }
export function emit(ev, data) { for (const fn of listeners.get(ev) || []) fn(data); }
export const commands = {};
export function toast(msg, ms = 3200) { const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg; $('#toasts').appendChild(t); setTimeout(() => t.remove(), ms); }
