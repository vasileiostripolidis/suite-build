// Προστασία φύλλου και βιβλίου: κωδικοί όπως στο Excel (SHA-512 με αλάτι και 100.000 επαναλήψεις·
// ανάγνωση και του παλιού 16-bit κατακερματισμού) και κανόνες για το τι επιτρέπεται.
// Μοντέλο: sheet.props.protection = { on, pw: {alg, hash, salt, spin} | {legacy}, allow: {...} }
//          wb.props.protection    = { structure, windows, pw }
import { sha512, utf16le, concat, le32, randomBytes, b64 } from './crypto.js';

/** Τι επιτρέπεται στους χρήστες με το φύλλο προστατευμένο (προεπιλογές του Excel). */
export const ALLOW = [
  ['selectLocked', 'Επιλογή κλειδωμένων κελιών', true], ['selectUnlocked', 'Επιλογή ξεκλείδωτων κελιών', true],
  ['formatCells', 'Μορφοποίηση κελιών', false], ['formatColumns', 'Μορφοποίηση στηλών', false], ['formatRows', 'Μορφοποίηση γραμμών', false],
  ['insertColumns', 'Εισαγωγή στηλών', false], ['insertRows', 'Εισαγωγή γραμμών', false], ['insertHyperlinks', 'Εισαγωγή υπερ-συνδέσεων', false],
  ['deleteColumns', 'Διαγραφή στηλών', false], ['deleteRows', 'Διαγραφή γραμμών', false], ['sort', 'Ταξινόμηση', false], ['autoFilter', 'Χρήση αυτόματου φίλτρου', false],
  ['pivotTables', 'Χρήση συγκεντρωτικών πινάκων', false], ['objects', 'Επεξεργασία αντικειμένων', false], ['scenarios', 'Επεξεργασία σεναρίων', false],
];
export const defaultAllow = () => Object.fromEntries(ALLOW.map(([k, , v]) => [k, v]));

/** Κατακερματισμός κωδικού για την προστασία (ECMA-376: H = SHA512(H ‖ i)). */
export function hashPassword(pw, { salt = randomBytes(16), spin = 100000 } = {}) {
  let h = sha512(concat(salt, utf16le(pw))); const buf = new Uint8Array(68);
  for (let i = 0; i < spin; i++) { buf.set(h, 0); buf.set(le32(i), 64); h = sha512(buf); }
  return { alg: 'SHA-512', hash: b64.enc(h), salt: b64.enc(salt), spin };
}
/** Ο παλιός κατακερματισμός 16 bit του Excel (κεφαλαία δεκαεξαδικά). */
export function legacyHash(pw) {
  const ch = [...pw].map((c) => c.charCodeAt(0) & 0xff).slice(0, 15); let h = 0;
  for (let i = ch.length - 1; i >= 0; i--) { h = ((h >> 14) & 1) | ((h << 1) & 0x7fff); h ^= ch[i]; }
  h = ((h >> 14) & 1) | ((h << 1) & 0x7fff); h ^= ch.length; h ^= 0xce4b;
  return h.toString(16).toUpperCase().padStart(4, '0');
}
export function checkPassword(pw, rec) {
  if (!rec) return true;
  if (rec.legacy) return legacyHash(pw) === String(rec.legacy).toUpperCase().padStart(4, '0');
  if (rec.hash) { if (!/sha-?512/i.test(rec.alg || 'SHA-512')) return false; return hashPassword(pw, { salt: b64.dec(rec.salt), spin: +rec.spin || 100000 }).hash === rec.hash; }
  return true;
}
/** Από τις ιδιότητες του xlsx (sheetProtection/workbookProtection, πρόθεμα για το βιβλίο) */
export function pwFromAttrs(a, prefix = '') {
  const hv = a[prefix ? prefix + 'HashValue' : 'hashValue']; if (hv) return { alg: a[prefix ? prefix + 'AlgorithmName' : 'algorithmName'] || 'SHA-512', hash: hv, salt: a[prefix ? prefix + 'SaltValue' : 'saltValue'], spin: +a[prefix ? prefix + 'SpinCount' : 'spinCount'] || 100000 };
  const lp = a[prefix ? prefix + 'Password' : 'password']; if (lp) return { legacy: lp };
  return null;
}
export function pwAttrs(pw, prefix = '') { if (!pw) return {}; if (pw.legacy) return { [prefix ? prefix + 'Password' : 'password']: pw.legacy }; const k = (n) => (prefix ? prefix + n[0].toUpperCase() + n.slice(1) : n); return { [k('algorithmName')]: pw.alg, [k('hashValue')]: pw.hash, [k('saltValue')]: pw.salt, [k('spinCount')]: pw.spin }; }

/** Επιτρέπεται η ενέργεια στο φύλλο; (για μη προστατευμένα φύλλα: πάντα) */
export function allowed(sh, action) { const p = sh?.props?.protection; if (!p?.on) return true; const a = { ...defaultAllow(), ...(p.allow || {}) }; return !!a[action]; }
export function cellLocked(wb, sh, r, c) { const p = sh?.props?.protection; if (!p?.on) return false; const cell = sh.cells.get(r * 16384 + c); const s = cell?.s ?? sh.rows.get(r)?.s ?? sh.cols.get(c)?.s ?? 0; return wb.styles[s]?.locked !== false; }
