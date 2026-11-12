// Αρχεία με κωδικό πρόσβασης [MS-OFFCRYPTO]: ECMA-376 Agile (Excel 2010+, AES-256/SHA-512) για άνοιγμα και αποθήκευση,
// και Standard (Excel 2007, AES-128/SHA-1) μόνο για άνοιγμα.
import { readCFB } from './xls.js';
import { writeCfb } from './cfb.js';
import { sha1, sha512, hmacSha512, AES, utf16le, concat, le32, randomBytes, b64 } from '../core/crypto.js';
import { parseXML, kid, find } from './xml.js';

const hexb = (h) => Uint8Array.from(h.match(/../g).map((x) => parseInt(x, 16)));
const BK = { verIn: hexb('fea7d2763b4b9e79'), verVal: hexb('d7aa0f6d3061344e'), key: hexb('146e0be7abacd0d6'), hmacKey: hexb('5fb2ad010cb9e1f6'), hmacVal: hexb('a0677f02b22c8433') };
const fit = (b, n, pad = 0x36) => { if (b.length >= n) return b.slice(0, n); const o = new Uint8Array(n).fill(pad); o.set(b); return o; };
export class PasswordError extends Error { constructor(msg) { super(msg); this.password = true; } }

/** Είναι αρχείο Office με κρυπτογράφηση; */
export function isEncrypted(bytes) {
  if (!(bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0)) return false;
  try { const c = readCFB(bytes); return !!c.stream('EncryptionInfo') && !!c.stream('EncryptedPackage'); } catch { return false; }
}
/** Επαναλαμβανόμενος κατακερματισμός του κωδικού (H_n). */
function iterHash(hash, salt, password, spin) {
  let h = hash(concat(salt, utf16le(password))); const buf = new Uint8Array(4 + h.length);
  for (let i = 0; i < spin; i++) { buf[0] = i & 255; buf[1] = (i >>> 8) & 255; buf[2] = (i >>> 16) & 255; buf[3] = i >>> 24; buf.set(h, 4); h = hash(buf); }
  return h;
}
/** Αποκρυπτογράφηση → τα bytes του .xlsx (zip). Ρίχνει PasswordError για λάθος κωδικό. */
export function decryptOffice(bytes, password) {
  const c = readCFB(bytes); const info = c.stream('EncryptionInfo'); const pkg = c.stream('EncryptedPackage');
  if (!info || !pkg) throw new Error('Το αρχείο δεν είναι κρυπτογραφημένο έγγραφο του Office.');
  const dv = new DataView(info.buffer, info.byteOffset, info.byteLength); const vMaj = dv.getUint16(0, true); const vMin = dv.getUint16(2, true);
  const size = new DataView(pkg.buffer, pkg.byteOffset, 8).getUint32(0, true) + new DataView(pkg.buffer, pkg.byteOffset, 8).getUint32(4, true) * 0x100000000;
  if (vMaj === 4 && vMin === 4) return agileDecrypt(info.subarray(8), pkg, size, password);
  if ((vMaj === 3 || vMaj === 4) && vMin === 2) return standardDecrypt(info, pkg, size, password);
  throw new Error('Μη υποστηριζόμενη μέθοδος κρυπτογράφησης (πολύ παλιά ή RC4).');
}
function agileDecrypt(xmlBytes, pkg, size, password) {
  const x = parseXML(new TextDecoder().decode(xmlBytes));
  const kd = find(x, 'keyData'); const ek = find(x, 'encryptedKey'); if (!kd || !ek) throw new Error('Μη έγκυρα στοιχεία κρυπτογράφησης.');
  const H = (a) => (/SHA-?1$/i.test(a) ? sha1 : sha512);
  const hk = H(ek.a.hashAlgorithm); const keyLen = +ek.a.keyBits / 8; const salt = b64.dec(ek.a.saltValue);
  const hn = iterHash(hk, salt, password, +ek.a.spinCount || 100000);
  const keyFor = (block) => fit(hk(concat(hn, block)), keyLen);
  const dec = (key, data) => new AES(key).cbcDecrypt(data, fit(salt, 16));
  const verIn = dec(keyFor(BK.verIn), b64.dec(ek.a.encryptedVerifierHashInput)).slice(0, +ek.a.saltSize || 16);
  const verVal = dec(keyFor(BK.verVal), b64.dec(ek.a.encryptedVerifierHashValue)).slice(0, +ek.a.hashSize || 64);
  const expect = hk(verIn);
  if (!expect.every((b, i) => b === verVal[i])) throw new PasswordError('Ο κωδικός πρόσβασης δεν είναι σωστός.');
  const secret = dec(keyFor(BK.key), b64.dec(ek.a.encryptedKeyValue)).slice(0, keyLen);
  const hd = H(kd.a.hashAlgorithm); const ksalt = b64.dec(kd.a.saltValue); const bs = +kd.a.blockSize || 16; const aes = new AES(secret);
  const out = new Uint8Array(Math.ceil((pkg.length - 8) / 16) * 16);
  for (let i = 0, off = 8; off < pkg.length; i++, off += 4096) { const seg = pkg.subarray(off, Math.min(pkg.length, off + 4096)); const iv = fit(hd(concat(ksalt, le32(i))), bs); out.set(aes.cbcDecrypt(seg.subarray(0, seg.length - (seg.length % 16)), iv), off - 8); }
  return out.subarray(0, size);
}
function standardDecrypt(info, pkg, size, password) {
  const dv = new DataView(info.buffer, info.byteOffset, info.byteLength); const hdrSize = dv.getUint32(8, true);
  const keyBits = dv.getUint32(12 + 16, true); const v = 12 + hdrSize; // EncryptionVerifier
  const saltSize = dv.getUint32(v, true); const salt = info.subarray(v + 4, v + 4 + saltSize);
  const encVer = info.subarray(v + 20, v + 36); const verHashSize = dv.getUint32(v + 36, true); const encVerHash = info.subarray(v + 40, v + 72);
  const hn = iterHash(sha1, salt, password, 50000); const hf = sha1(concat(hn, le32(0)));
  const x1 = new Uint8Array(64).fill(0x36); const x2 = new Uint8Array(64).fill(0x5c); for (let i = 0; i < 20; i++) { x1[i] ^= hf[i]; x2[i] ^= hf[i]; }
  const key = concat(sha1(x1), sha1(x2)).slice(0, (keyBits || 128) / 8); const aes = new AES(key);
  const ver = aes.ecbDecrypt(encVer); const vh = aes.ecbDecrypt(encVerHash).slice(0, verHashSize); const exp = sha1(ver);
  if (!exp.every((b, i) => b === vh[i])) throw new PasswordError('Ο κωδικός πρόσβασης δεν είναι σωστός.');
  const body = pkg.subarray(8); return aes.ecbDecrypt(body.subarray(0, body.length - (body.length % 16))).subarray(0, size);
}

/* ---------- κρυπτογράφηση (Agile, AES-256, SHA-512, 100.000 επαναλήψεις) ---------- */
const DS = {
  Version: '3c0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e004400610074006100530070006100630065007300010000000100000001000000',
  DataSpaceMap: '08000000010000006800000001000000000000002000000045006e0063007200790070007400650064005000610063006b00610067006500320000005300740072006f006e00670045006e006300720079007000740069006f006e004400610074006100530070006100630065000000',
  StrongEncryptionDataSpace: '0800000001000000320000005300740072006f006e00670045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d000000',
  Primary: '58000000010000004c0000007b00460046003900410033004600300033002d0035003600450046002d0034003600310033002d0042004400440035002d003500410034003100430031004400300037003200340036007d004e0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e0045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d00000001000000010000000100000000000000000000000000000004000000',
};
export function encryptOffice(zip, password, { spin = 100000 } = {}) {
  const secret = randomBytes(32); const kdSalt = randomBytes(16); const keSalt = randomBytes(16); const verIn = randomBytes(16);
  const hn = iterHash(sha512, keSalt, password, spin); const keyFor = (b) => fit(sha512(concat(hn, b)), 32);
  const encK = (key, data) => new AES(key).cbcEncrypt(data, keSalt);
  const encVerIn = encK(keyFor(BK.verIn), verIn); const encVerVal = encK(keyFor(BK.verVal), sha512(verIn)); const encKey = encK(keyFor(BK.key), secret);
  // πακέτο σε τμήματα των 4096 bytes
  const aes = new AES(secret); const head = new Uint8Array(8); const hv = new DataView(head.buffer); hv.setUint32(0, zip.length % 0x100000000, true); hv.setUint32(4, Math.floor(zip.length / 0x100000000), true);
  const parts = [head];
  for (let i = 0, off = 0; off < zip.length; i++, off += 4096) parts.push(aes.cbcEncrypt(zip.subarray(off, Math.min(zip.length, off + 4096)), fit(sha512(concat(kdSalt, le32(i))), 16)));
  const pkg = concat(...parts);
  // ακεραιότητα δεδομένων (HMAC-SHA512 του κρυπτογραφημένου πακέτου)
  const hmacKey = randomBytes(64);
  const encHmacKey = aes.cbcEncrypt(hmacKey, fit(sha512(concat(kdSalt, BK.hmacKey)), 16));
  const encHmacVal = aes.cbcEncrypt(hmacSha512(hmacKey, pkg), fit(sha512(concat(kdSalt, BK.hmacVal)), 16));
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"><keyData saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${b64.enc(kdSalt)}"/><dataIntegrity encryptedHmacKey="${b64.enc(encHmacKey)}" encryptedHmacValue="${b64.enc(encHmacVal)}"/><keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="${spin}" saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${b64.enc(keSalt)}" encryptedVerifierHashInput="${b64.enc(encVerIn)}" encryptedVerifierHashValue="${b64.enc(encVerVal)}" encryptedKeyValue="${b64.enc(encKey)}"/></keyEncryptor></keyEncryptors></encryption>`;
  const info = concat(Uint8Array.of(4, 0, 4, 0, 0x40, 0, 0, 0), new TextEncoder().encode(xml));
  return writeCfb([
    { name: '\u0006DataSpaces', storage: [{ name: 'Version', data: hexb(DS.Version) }, { name: 'DataSpaceMap', data: hexb(DS.DataSpaceMap) }, { name: 'DataSpaceInfo', storage: [{ name: 'StrongEncryptionDataSpace', data: hexb(DS.StrongEncryptionDataSpace) }] }, { name: 'TransformInfo', storage: [{ name: 'StrongEncryptionTransform', storage: [{ name: '\u0006Primary', data: hexb(DS.Primary) }] }] }] },
    { name: 'EncryptionInfo', data: info }, { name: 'EncryptedPackage', data: pkg },
  ], { tooBig: 'Το αρχείο είναι πολύ μεγάλο για κρυπτογράφηση (όριο περίπου 7 MB).' });
}
void kid;
