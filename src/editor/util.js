// Βοηθητικές συναρτήσεις για τις επεκτάσεις του επεξεργαστή.
export const uid = () => Math.random().toString(36).slice(2, 10);
export const nowIso = () => new Date().toISOString().replace(/\.\d+Z$/, 'Z');
export const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export function debounce(fn, ms) { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; }
