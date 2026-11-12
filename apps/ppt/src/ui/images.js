// Εικόνες της παρουσίασης: αποκωδικοποίηση μία φορά, περικοπή, καμβάδες για PDF.
import { S, emit } from './state.js';

const imgs = new Map(); // mediaId → HTMLImageElement (φορτωμένη) | Promise
const cropped = new Map(); // mediaId|crop → canvas
const urlOf = (m) => `data:${m.mime};base64,${m.data}`;

function load(id) {
  const m = S.pres?.media?.[id]; if (!m) return null;
  if (imgs.has(id)) return imgs.get(id);
  const im = new Image(); const p = new Promise((res) => { im.onload = () => { imgs.set(id, im); res(im); emit('imageLoaded', id); }; im.onerror = () => { imgs.set(id, null); res(null); }; });
  imgs.set(id, p); im.src = urlOf(m); return p;
}
const ready = (x) => (x && !(x instanceof Promise) ? x : null);

/** Συνάρτηση για το drawSlide: επιστρέφει την εικόνα αν είναι έτοιμη (αλλιώς ξεκινά τη φόρτωση). */
export function imageGetter(asCanvas = false) {
  return (id, crop) => {
    const im = ready(load(id)); if (!im) return null;
    if (!crop && !asCanvas) return im;
    const key = `${id}|${crop ? [crop.l, crop.t, crop.r, crop.b].join(',') : ''}|${asCanvas ? 1 : 0}`;
    if (!cropped.has(key)) {
      const c = crop || { l: 0, t: 0, r: 0, b: 0 }; const sw = Math.max(1, im.naturalWidth * (1 - c.l - c.r)); const sh = Math.max(1, im.naturalHeight * (1 - c.t - c.b));
      const k = Math.min(1, 2400 / Math.max(sw, sh)); const cv = document.createElement('canvas'); cv.width = Math.round(sw * k); cv.height = Math.round(sh * k);
      cv.getContext('2d').drawImage(im, im.naturalWidth * c.l, im.naturalHeight * c.t, sw, sh, 0, 0, cv.width, cv.height); cropped.set(key, cv);
    }
    return cropped.get(key);
  };
}
/** Φορτώνει όλες τις εικόνες (πριν από εκτύπωση/PDF). */
export async function preloadAll() { await Promise.all(Object.keys(S.pres.media || {}).map((id) => load(id))); }
export function clearImages() { imgs.clear(); cropped.clear(); }
/** Μέγεθος εικόνας σε pixel. */
export async function imageSize(id) { const im = await load(id); return im ? { w: im.naturalWidth, h: im.naturalHeight } : { w: 400, h: 300 }; }

/** Αρχείο εικόνας → μέσο της παρουσίας (μετατροπή σε PNG για μορφές που δεν ανοίγει το PowerPoint). */
export async function addImageFile(fileOrBlob) {
  let mime = fileOrBlob.type || 'image/png';
  let buf = new Uint8Array(await fileOrBlob.arrayBuffer());
  if (!/^image\/(png|jpeg|gif|bmp)$/.test(mime)) {
    const url = URL.createObjectURL(fileOrBlob); const im = new Image(); await new Promise((r, j) => { im.onload = r; im.onerror = j; im.src = url; });
    const cv = document.createElement('canvas'); cv.width = im.naturalWidth || 400; cv.height = im.naturalHeight || 300; cv.getContext('2d').drawImage(im, 0, 0, cv.width, cv.height); URL.revokeObjectURL(url);
    const blob = await new Promise((r) => cv.toBlob(r, 'image/png')); buf = new Uint8Array(await blob.arrayBuffer()); mime = 'image/png';
  }
  let s = ''; for (let i = 0; i < buf.length; i += 0x8000) s += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
  const id = `m${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`;
  S.pres.media[id] = { mime, data: btoa(s) };
  const size = await imageSize(id); return { id, ...size };
}
