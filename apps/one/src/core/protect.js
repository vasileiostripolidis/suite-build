// Προστασία ενότητας με κωδικό: οι σελίδες της αποθηκεύονται κρυπτογραφημένες (AES-GCM 256, κλειδί από PBKDF2-SHA256).
// Στη μνήμη, μια ξεκλείδωτη ενότητα κρατά το κλειδί σε μη αποθηκευόμενη ιδιότητα (_key)· κλειδωμένη δεν έχει σελίδες.
const ITER = 310000;
const b64 = (u8) => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
async function derive(password, salt) {
  const base = await crypto.subtle.importKey('raw', new TextEncoder().encode(password), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations: ITER }, base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}
const hide = (o, k, v) => Object.defineProperty(o, k, { value: v, writable: true, configurable: true, enumerable: false });
export const isProtected = (sec) => !!sec?.prot;
export const isLocked = (sec) => !!sec?.prot && !sec._key;
async function seal(sec) { const iv = crypto.getRandomValues(new Uint8Array(12)); const data = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, sec._key, new TextEncoder().encode(JSON.stringify(sec.pages)))); return { salt: sec.prot.salt, iv: b64(iv), data: b64(data) }; }
/** Ορισμός κωδικού (νέος ή αλλαγή): η ενότητα μένει ξεκλείδωτη. */
export async function setPassword(sec, password) {
  const salt = crypto.getRandomValues(new Uint8Array(16)); hide(sec, '_key', await derive(password, salt)); sec.prot = { salt: b64(salt) }; sec.prot = await seal(sec);
}
/** Ξεκλείδωμα: false αν ο κωδικός είναι λάθος. */
export async function unlock(sec, password) {
  try { const key = await derive(password, unb64(sec.prot.salt)); const plain = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(sec.prot.iv) }, key, unb64(sec.prot.data)); sec.pages = JSON.parse(new TextDecoder().decode(plain)); hide(sec, '_key', key); return true; } catch { return false; }
}
/** Κλείδωμα: κρυπτογράφηση της τρέχουσας κατάστασης και αφαίρεση των σελίδων από τη μνήμη. */
export async function lock(sec) { if (!sec._key) return; sec.prot = await seal(sec); sec.pages = []; hide(sec, '_key', null); }
export function removePassword(sec) { delete sec.prot; hide(sec, '_key', null); }
/** Αντίγραφο του σημειωματαρίου για αποθήκευση: οι προστατευμένες ενότητες γράφονται μόνο κρυπτογραφημένες. */
export async function forStorage(nb) {
  const sections = await Promise.all(nb.sections.map(async (s) => (s.prot ? { ...s, pages: [], prot: s._key ? await seal(s) : s.prot } : s)));
  const trash = await Promise.all((nb.trash || []).map(async (t) => (t.kind === 'section' && t.item.prot ? { ...t, item: { ...t.item, pages: [], prot: t.item._key ? await seal(t.item) : t.item.prot } } : t)));
  return { ...nb, sections, trash };
}
