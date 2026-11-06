// Κρυπτογράφηση εγγράφων Office (ECMA-376 Agile Encryption, AES-256-CBC, SHA-512) — άνοιγμα και αποθήκευση .docx με κωδικό,
// συμβατά με Word/LibreOffice. Το κρυπτογραφημένο αρχείο είναι Compound File (CFB) με EncryptionInfo + EncryptedPackage + DataSpaces.
import CFB from 'cfb';

const enc = new TextEncoder();
const u16 = (s) => { const b = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); b[i * 2] = c & 255; b[i * 2 + 1] = c >> 8; } return b; };
const cat = (...a) => { const n = a.reduce((x, y) => x + y.length, 0); const o = new Uint8Array(n); let k = 0; for (const x of a) { o.set(x, k); k += x.length; } return o; };
const le32 = (n) => new Uint8Array([n & 255, (n >> 8) & 255, (n >> 16) & 255, (n >>> 24) & 255]);
const sha512 = async (b) => new Uint8Array(await crypto.subtle.digest('SHA-512', b));
const b64 = (u) => { let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode(...u.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
const fit = (b, n, pad = 0x36) => { if (b.length >= n) return b.slice(0, n); const o = new Uint8Array(n).fill(pad); o.set(b); return o; };
const BK = { verIn: [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79], verHash: [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e], key: [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6], hmacKey: [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6], hmacVal: [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33] };

async function aesKey(raw) { return crypto.subtle.importKey('raw', raw, { name: 'AES-CBC' }, false, ['encrypt', 'decrypt']); }
/** AES-CBC χωρίς padding (WebCrypto προσθέτει/απαιτεί PKCS#7· το παρακάμπτουμε). Το μήκος πρέπει να είναι πολλαπλάσιο του 16. */
async function encNoPad(raw, iv, data) { const k = await aesKey(raw); const out = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-CBC', iv }, k, data)); return out.slice(0, data.length); }
async function decNoPad(raw, iv, data) {
  const k = await aesKey(raw); const last = data.slice(data.length - 16);
  const pad = new Uint8Array(16).fill(16); const extra = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-CBC', iv: last }, k, pad)).slice(0, 16);
  return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-CBC', iv }, k, cat(data, extra)));
}
async function iterHash(salt, password, spin) {
  let h = await sha512(cat(salt, u16(password)));
  for (let i = 0; i < spin; i++) h = await sha512(cat(le32(i), h));
  return h;
}
const keyFor = async (h, block, bits) => fit(await sha512(cat(h, new Uint8Array(block))), bits / 8);
const pad16 = (b) => (b.length % 16 ? cat(b, new Uint8Array(16 - (b.length % 16))) : b);

export function isEncrypted(buf) { const u = new Uint8Array(buf.slice ? buf.slice(0, 8) : buf); return u[0] === 0xd0 && u[1] === 0xcf && u[2] === 0x11 && u[3] === 0xe0; }
function readStream(cfb, name) { const e = CFB.find(cfb, name); return e ? new Uint8Array(e.content) : null; }
export function hasEncryptionInfo(buf) { try { const c = CFB.read(new Uint8Array(buf), { type: 'array' }); return !!readStream(c, 'EncryptionInfo') && !!readStream(c, 'EncryptedPackage'); } catch { return false; } }

export async function decryptDocx(buf, password) {
  const cfb = CFB.read(new Uint8Array(buf), { type: 'array' });
  const info = readStream(cfb, 'EncryptionInfo'); const pkg = readStream(cfb, 'EncryptedPackage'); if (!info || !pkg) throw new Error('Το αρχείο δεν είναι κρυπτογραφημένο έγγραφο Office.');
  const vMaj = info[0] | (info[1] << 8); const vMin = info[2] | (info[3] << 8);
  if (!(vMaj === 4 && vMin === 4)) throw new Error('Υποστηρίζεται μόνο η σύγχρονη κρυπτογράφηση του Office (Agile, Office 2010 και νεότερα).');
  const x = new DOMParser().parseFromString(new TextDecoder().decode(info.slice(8)), 'application/xml');
  const kd = x.getElementsByTagName('keyData')[0]; const pe = [...x.getElementsByTagNameNS('*', 'encryptedKey')].find((e) => e.getAttribute('spinCount'));
  if (!kd || !pe) throw new Error('Άγνωστη μορφή κρυπτογράφησης.');
  const A = (e, n) => e.getAttribute(n);
  if (!/SHA512/i.test(A(pe, 'hashAlgorithm')) || !/AES/i.test(A(pe, 'cipherAlgorithm'))) throw new Error('Υποστηρίζεται κρυπτογράφηση AES με SHA-512.');
  const bits = +A(pe, 'keyBits'); const pSalt = unb64(A(pe, 'saltValue')); const h = await iterHash(pSalt, password, +A(pe, 'spinCount'));
  // επαλήθευση κωδικού
  const vIn = await decNoPad(await keyFor(h, BK.verIn, bits), pSalt, unb64(A(pe, 'encryptedVerifierHashInput')));
  const vHash = await decNoPad(await keyFor(h, BK.verHash, bits), pSalt, unb64(A(pe, 'encryptedVerifierHashValue')));
  const calc = await sha512(vIn.slice(0, +A(pe, 'saltSize') || 16));
  if (!calc.every((b, i) => b === vHash[i])) { const e = new Error('Λάθος κωδικός πρόσβασης.'); e.wrongPassword = true; throw e; }
  const secret = (await decNoPad(await keyFor(h, BK.key, bits), pSalt, unb64(A(pe, 'encryptedKeyValue')))).slice(0, bits / 8);
  const kSalt = unb64(A(kd, 'saltValue')); const bs = +A(kd, 'blockSize') || 16;
  const size = pkg[0] | (pkg[1] << 8) | (pkg[2] << 16) | (pkg[3] << 24); const body = pkg.slice(8); const out = new Uint8Array(body.length); let k = 0;
  for (let i = 0, off = 0; off < body.length; i++, off += 4096) {
    const seg = pad16(body.slice(off, Math.min(off + 4096, body.length))); const iv = fit(await sha512(cat(kSalt, le32(i))), bs);
    const p = await decNoPad(secret, iv, seg); out.set(p.slice(0, Math.min(p.length, out.length - k)), k); k += p.length;
  }
  return out.slice(0, size).buffer;
}

/* ---------- DataSpaces (σταθερές δομές MS-OFFCRYPTO 2.1.x) ---------- */
const DS = {
  Version: '3c0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e004400610074006100530070006100630065007300010000000100000001000000',
  DataSpaceMap: '08000000010000006800000001000000000000002000000045006e0063007200790070007400650064005000610063006b00610067006500320000005300740072006f006e00670045006e006300720079007000740069006f006e004400610074006100530070006100630065000000',
  StrongEncryptionDataSpace: '0800000001000000320000005300740072006f006e00670045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d000000',
  Primary: '58000000010000004c0000007b00460046003900410033004600300033002d0035003600450046002d0034003600310033002d0042004400440035002d003500410034003100430031004400300037003200340036007d004e0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e0045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d00000001000000010000000100000000000000000000000000000004000000',
};
const hex = (h) => Uint8Array.from(h.match(/../g), (x) => parseInt(x, 16));
function dataSpaces() { return { version: hex(DS.Version), map: hex(DS.DataSpaceMap), dsInfo: hex(DS.StrongEncryptionDataSpace), primary: hex(DS.Primary) }; }
export async function encryptDocx(bytes, password, spin = 100000) {
  const R = (n) => crypto.getRandomValues(new Uint8Array(n)); const bits = 256; const bs = 16;
  const kSalt = R(16); const pSalt = R(16); const secret = R(32); const vIn = R(16); const hmacKey = R(64);
  const data = new Uint8Array(bytes); const segs = [];
  for (let i = 0, off = 0; off < data.length; i++, off += 4096) { const seg = pad16(data.slice(off, Math.min(off + 4096, data.length))); const iv = fit(await sha512(cat(kSalt, le32(i))), bs); segs.push(await encNoPad(secret, iv, seg)); }
  const size = new Uint8Array(8); new DataView(size.buffer).setUint32(0, data.length, true);
  const pkg = cat(size, ...segs);
  const h = await iterHash(pSalt, password, spin);
  const eVIn = await encNoPad(await keyFor(h, BK.verIn, bits), pSalt, vIn);
  const eVHash = await encNoPad(await keyFor(h, BK.verHash, bits), pSalt, await sha512(vIn));
  const eKey = await encNoPad(await keyFor(h, BK.key, bits), pSalt, secret);
  const ivHk = fit(await sha512(cat(kSalt, new Uint8Array(BK.hmacKey))), bs); const eHmacKey = await encNoPad(secret, ivHk, hmacKey);
  const hk = await crypto.subtle.importKey('raw', hmacKey, { name: 'HMAC', hash: 'SHA-512' }, false, ['sign']); const hv = new Uint8Array(await crypto.subtle.sign('HMAC', hk, pkg));
  const ivHv = fit(await sha512(cat(kSalt, new Uint8Array(BK.hmacVal))), bs); const eHmacVal = await encNoPad(secret, ivHv, hv);
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"><keyData saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${b64(kSalt)}"/><dataIntegrity encryptedHmacKey="${b64(eHmacKey)}" encryptedHmacValue="${b64(eHmacVal)}"/><keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="${spin}" saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${b64(pSalt)}" encryptedVerifierHashInput="${b64(eVIn)}" encryptedVerifierHashValue="${b64(eVHash)}" encryptedKeyValue="${b64(eKey)}"/></keyEncryptor></keyEncryptors></encryption>`;
  const info = cat(new Uint8Array([4, 0, 4, 0, 0x40, 0, 0, 0]), enc.encode(xml));
  const cfb = CFB.utils.cfb_new(); const ds = dataSpaces();
  CFB.utils.cfb_add(cfb, '/EncryptionInfo', info);
  CFB.utils.cfb_add(cfb, '/EncryptedPackage', pkg);
  CFB.utils.cfb_add(cfb, '/\u0006DataSpaces/Version', ds.version);
  CFB.utils.cfb_add(cfb, '/\u0006DataSpaces/DataSpaceMap', ds.map);
  CFB.utils.cfb_add(cfb, '/\u0006DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace', ds.dsInfo);
  CFB.utils.cfb_add(cfb, '/\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary', ds.primary);
  try { CFB.utils.cfb_del(cfb, '/\u0001Sh33tJ5'); } catch { /* */ }
  return new Uint8Array(CFB.write(cfb, { type: 'array', fileType: 'cfb' }));
}

/* ---------- κωδικός τροποποίησης (w:writeProtection) ---------- */
async function iterHashAppend(salt, password, spin) { let h = await sha512(cat(salt, u16(password))); for (let i = 0; i < spin; i++) h = await sha512(cat(h, le32(i))); return h; }
export async function writeProtectionHash(password, spin = 100000) {
  const salt = crypto.getRandomValues(new Uint8Array(16)); const h = await iterHashAppend(salt, password, spin);
  return { salt: b64(salt), hash: b64(h), spin };
}
export async function checkWriteProtection(password, { salt, hash, spin }) { const h = await iterHashAppend(unb64(salt), password, +spin); return b64(h) === hash; }
