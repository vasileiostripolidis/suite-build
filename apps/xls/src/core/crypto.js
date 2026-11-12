// Κρυπτογραφικά βασικά χωρίς εξωτερικές βιβλιοθήκες και σύγχρονα (χρειάζονται σε επαναλήψεις 100.000 φορών):
// SHA-1, SHA-512, HMAC-SHA512, AES-128/256 (ECB, CBC χωρίς συμπλήρωμα). Για αρχεία με κωδικό και προστασία φύλλων.

export const utf16le = (s) => { const b = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); b[i * 2] = c & 255; b[i * 2 + 1] = c >> 8; } return b; };
export const concat = (...a) => { const n = a.reduce((s, x) => s + x.length, 0); const o = new Uint8Array(n); let p = 0; for (const x of a) { o.set(x, p); p += x.length; } return o; };
export const le32 = (n) => Uint8Array.of(n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255);
export function randomBytes(n) { const b = new Uint8Array(n); (globalThis.crypto || require('crypto').webcrypto).getRandomValues(b); return b; }
export const b64 = { enc: (b) => { let s = ''; for (const x of b) s += String.fromCharCode(x); return btoa(s); }, dec: (s) => Uint8Array.from(atob(String(s).trim()), (c) => c.charCodeAt(0)) };

/* ---------- SHA-1 ---------- */
export function sha1(msg) {
  const ml = msg.length; const n = ((ml + 9 + 63) >> 6) << 6; const m = new Uint8Array(n); m.set(msg); m[ml] = 0x80; const dv = new DataView(m.buffer); dv.setUint32(n - 4, ml * 8); dv.setUint32(n - 8, Math.floor(ml / 0x20000000));
  let a0 = 0x67452301; let b0 = 0xefcdab89; let c0 = 0x98badcfe; let d0 = 0x10325476; let e0 = 0xc3d2e1f0; const w = new Uint32Array(80);
  for (let o = 0; o < n; o += 64) {
    for (let i = 0; i < 16; i++) w[i] = dv.getUint32(o + i * 4); for (let i = 16; i < 80; i++) { const x = w[i - 3] ^ w[i - 8] ^ w[i - 14] ^ w[i - 16]; w[i] = (x << 1) | (x >>> 31); }
    let a = a0; let b = b0; let c = c0; let d = d0; let e = e0;
    for (let i = 0; i < 80; i++) { const f = i < 20 ? (b & c) | (~b & d) : i < 40 ? b ^ c ^ d : i < 60 ? (b & c) | (b & d) | (c & d) : b ^ c ^ d; const k = i < 20 ? 0x5a827999 : i < 40 ? 0x6ed9eba1 : i < 60 ? 0x8f1bbcdc : 0xca62c1d6; const t = (((a << 5) | (a >>> 27)) + f + e + k + w[i]) >>> 0; e = d; d = c; c = (b << 30) | (b >>> 2); b = a; a = t; }
    a0 = (a0 + a) >>> 0; b0 = (b0 + b) >>> 0; c0 = (c0 + c) >>> 0; d0 = (d0 + d) >>> 0; e0 = (e0 + e) >>> 0;
  }
  const out = new Uint8Array(20); const ov = new DataView(out.buffer); [a0, b0, c0, d0, e0].forEach((v, i) => ov.setUint32(i * 4, v)); return out;
}

/* ---------- SHA-512 (με ζεύγη 32-bit) ---------- */
const K512 = [0x428a2f98, 0xd728ae22, 0x71374491, 0x23ef65cd, 0xb5c0fbcf, 0xec4d3b2f, 0xe9b5dba5, 0x8189dbbc, 0x3956c25b, 0xf348b538, 0x59f111f1, 0xb605d019, 0x923f82a4, 0xaf194f9b, 0xab1c5ed5, 0xda6d8118, 0xd807aa98, 0xa3030242, 0x12835b01, 0x45706fbe, 0x243185be, 0x4ee4b28c, 0x550c7dc3, 0xd5ffb4e2, 0x72be5d74, 0xf27b896f, 0x80deb1fe, 0x3b1696b1, 0x9bdc06a7, 0x25c71235, 0xc19bf174, 0xcf692694, 0xe49b69c1, 0x9ef14ad2, 0xefbe4786, 0x384f25e3, 0x0fc19dc6, 0x8b8cd5b5, 0x240ca1cc, 0x77ac9c65, 0x2de92c6f, 0x592b0275, 0x4a7484aa, 0x6ea6e483, 0x5cb0a9dc, 0xbd41fbd4, 0x76f988da, 0x831153b5, 0x983e5152, 0xee66dfab, 0xa831c66d, 0x2db43210, 0xb00327c8, 0x98fb213f, 0xbf597fc7, 0xbeef0ee4, 0xc6e00bf3, 0x3da88fc2, 0xd5a79147, 0x930aa725, 0x06ca6351, 0xe003826f, 0x14292967, 0x0a0e6e70, 0x27b70a85, 0x46d22ffc, 0x2e1b2138, 0x5c26c926, 0x4d2c6dfc, 0x5ac42aed, 0x53380d13, 0x9d95b3df, 0x650a7354, 0x8baf63de, 0x766a0abb, 0x3c77b2a8, 0x81c2c92e, 0x47edaee6, 0x92722c85, 0x1482353b, 0xa2bfe8a1, 0x4cf10364, 0xa81a664b, 0xbc423001, 0xc24b8b70, 0xd0f89791, 0xc76c51a3, 0x0654be30, 0xd192e819, 0xd6ef5218, 0xd6990624, 0x5565a910, 0xf40e3585, 0x5771202a, 0x106aa070, 0x32bbd1b8, 0x19a4c116, 0xb8d2d0c8, 0x1e376c08, 0x5141ab53, 0x2748774c, 0xdf8eeb99, 0x34b0bcb5, 0xe19b48a8, 0x391c0cb3, 0xc5c95a63, 0x4ed8aa4a, 0xe3418acb, 0x5b9cca4f, 0x7763e373, 0x682e6ff3, 0xd6b2b8a3, 0x748f82ee, 0x5defb2fc, 0x78a5636f, 0x43172f60, 0x84c87814, 0xa1f0ab72, 0x8cc70208, 0x1a6439ec, 0x90befffa, 0x23631e28, 0xa4506ceb, 0xde82bde9, 0xbef9a3f7, 0xb2c67915, 0xc67178f2, 0xe372532b, 0xca273ece, 0xea26619c, 0xd186b8c7, 0x21c0c207, 0xeada7dd6, 0xcde0eb1e, 0xf57d4f7f, 0xee6ed178, 0x06f067aa, 0x72176fba, 0x0a637dc5, 0xa2c898a6, 0x113f9804, 0xbef90dae, 0x1b710b35, 0x131c471b, 0x28db77f5, 0x23047d84, 0x32caab7b, 0x40c72493, 0x3c9ebe0a, 0x15c9bebc, 0x431d67c4, 0x9c100d4c, 0x4cc5d4be, 0xcb3e42b6, 0x597f299c, 0xfc657e2a, 0x5fcb6fab, 0x3ad6faec, 0x6c44198c, 0x4a475817];
const W = new Int32Array(160);
export function sha512(msg) {
  const ml = msg.length; const n = ((ml + 17 + 127) >> 7) << 7; const m = new Uint8Array(n); m.set(msg); m[ml] = 0x80; const dv = new DataView(m.buffer); dv.setUint32(n - 4, (ml * 8) >>> 0); dv.setUint32(n - 8, Math.floor(ml / 0x20000000));
  const H = new Int32Array([0x6a09e667, 0xf3bcc908, 0xbb67ae85, 0x84caa73b, 0x3c6ef372, 0xfe94f82b, 0xa54ff53a, 0x5f1d36f1, 0x510e527f, 0xade682d1, 0x9b05688c, 0x2b3e6c1f, 0x1f83d9ab, 0xfb41bd6b, 0x5be0cd19, 0x137e2179]);
  for (let o = 0; o < n; o += 128) {
    for (let i = 0; i < 32; i++) W[i] = dv.getInt32(o + i * 4);
    for (let i = 16; i < 80; i++) {
      // σ0(w[i-15]), σ1(w[i-2])
      let xh = W[(i - 15) * 2]; let xl = W[(i - 15) * 2 + 1];
      const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7); const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));
      xh = W[(i - 2) * 2]; xl = W[(i - 2) * 2 + 1];
      const s1h = ((xh >>> 19) | (xl << 13)) ^ ((xl >>> 29) | (xh << 3)) ^ (xh >>> 6); const s1l = ((xl >>> 19) | (xh << 13)) ^ ((xh >>> 29) | (xl << 3)) ^ ((xl >>> 6) | (xh << 26));
      let l = (s0l >>> 0) + (s1l >>> 0) + (W[(i - 7) * 2 + 1] >>> 0) + (W[(i - 16) * 2 + 1] >>> 0); const h = s0h + s1h + W[(i - 7) * 2] + W[(i - 16) * 2] + Math.floor(l / 0x100000000);
      W[i * 2] = h; W[i * 2 + 1] = l;
    }
    let ah = H[0]; let al = H[1]; let bh = H[2]; let bl = H[3]; let ch = H[4]; let cl = H[5]; let dh = H[6]; let dl = H[7]; let eh = H[8]; let el = H[9]; let fh = H[10]; let fl = H[11]; let gh = H[12]; let gl = H[13]; let hh = H[14]; let hl = H[15];
    for (let i = 0; i < 80; i++) {
      const S1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23)); const S1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
      const chh = (eh & fh) ^ (~eh & gh); const chl = (el & fl) ^ (~el & gl);
      let t1l = (hl >>> 0) + (S1l >>> 0) + (chl >>> 0) + K512[i * 2 + 1] + (W[i * 2 + 1] >>> 0); const t1h = hh + S1h + chh + K512[i * 2] + W[i * 2] + Math.floor(t1l / 0x100000000); t1l >>>= 0;
      const S0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25)); const S0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
      const mjh = (ah & bh) ^ (ah & ch) ^ (bh & ch); const mjl = (al & bl) ^ (al & cl) ^ (bl & cl);
      let t2l = (S0l >>> 0) + (mjl >>> 0); const t2h = S0h + mjh + Math.floor(t2l / 0x100000000); t2l >>>= 0;
      hh = gh; hl = gl; gh = fh; gl = fl; fh = eh; fl = el;
      let x = (dl >>> 0) + t1l; eh = (dh + t1h + Math.floor(x / 0x100000000)) | 0; el = x | 0;
      dh = ch; dl = cl; ch = bh; cl = bl; bh = ah; bl = al;
      x = t1l + t2l; ah = (t1h + t2h + Math.floor(x / 0x100000000)) | 0; al = x | 0;
    }
    const add = (i, h, l) => { const x = (H[i + 1] >>> 0) + (l >>> 0); H[i] = (H[i] + h + Math.floor(x / 0x100000000)) | 0; H[i + 1] = x | 0; };
    add(0, ah, al); add(2, bh, bl); add(4, ch, cl); add(6, dh, dl); add(8, eh, el); add(10, fh, fl); add(12, gh, gl); add(14, hh, hl);
  }
  const out = new Uint8Array(64); const ov = new DataView(out.buffer); for (let i = 0; i < 16; i++) ov.setInt32(i * 4, H[i]); return out;
}
export function hmacSha512(key, msg) {
  let k = key.length > 128 ? sha512(key) : key; const kp = new Uint8Array(128); kp.set(k);
  const ip = kp.map((x) => x ^ 0x36); const op = kp.map((x) => x ^ 0x5c);
  return sha512(concat(op, sha512(concat(ip, msg))));
}

/* ---------- AES ---------- */
const SBOX = new Uint8Array(256); const INV = new Uint8Array(256);
(() => { let p = 1; let q = 1; do { p = p ^ ((p << 1) & 0xff) ^ (p & 0x80 ? 0x1b : 0); q ^= q << 1; q ^= q << 2; q ^= q << 4; q &= 0xff; if (q & 0x80) q ^= 0x09; const x = q ^ ((q << 1) | (q >> 7)) ^ ((q << 2) | (q >> 6)) ^ ((q << 3) | (q >> 5)) ^ ((q << 4) | (q >> 4)); SBOX[p] = (x ^ 0x63) & 0xff; } while (p !== 1); SBOX[0] = 0x63; for (let i = 0; i < 256; i++) INV[SBOX[i]] = i; })();
const xt = (a) => ((a << 1) ^ (a & 0x80 ? 0x1b : 0)) & 0xff;
const mul = (a, b) => { let r = 0; while (b) { if (b & 1) r ^= a; a = xt(a); b >>= 1; } return r; };
function expandKey(key) {
  const nk = key.length / 4; const nr = nk + 6; const w = new Uint8Array(16 * (nr + 1)); w.set(key); let rc = 1;
  for (let i = nk; i < 4 * (nr + 1); i++) {
    let t = w.slice((i - 1) * 4, i * 4);
    if (i % nk === 0) { t = Uint8Array.of(SBOX[t[1]] ^ rc, SBOX[t[2]], SBOX[t[3]], SBOX[t[0]]); rc = xt(rc); } else if (nk > 6 && i % nk === 4) t = t.map((x) => SBOX[x]);
    for (let j = 0; j < 4; j++) w[i * 4 + j] = w[(i - nk) * 4 + j] ^ t[j];
  }
  return { w, nr };
}
export class AES {
  constructor(key) { const { w, nr } = expandKey(key); this.w = w; this.nr = nr; }
  encryptBlock(b) {
    const s = b.slice(0, 16); const w = this.w; for (let i = 0; i < 16; i++) s[i] ^= w[i];
    for (let r = 1; r <= this.nr; r++) {
      for (let i = 0; i < 16; i++) s[i] = SBOX[s[i]];
      const t = s.slice(); for (let c = 0; c < 4; c++) for (let rr = 0; rr < 4; rr++) s[c * 4 + rr] = t[((c + rr) % 4) * 4 + rr];
      if (r < this.nr) for (let c = 0; c < 4; c++) { const a0 = s[c * 4]; const a1 = s[c * 4 + 1]; const a2 = s[c * 4 + 2]; const a3 = s[c * 4 + 3]; s[c * 4] = xt(a0) ^ xt(a1) ^ a1 ^ a2 ^ a3; s[c * 4 + 1] = a0 ^ xt(a1) ^ xt(a2) ^ a2 ^ a3; s[c * 4 + 2] = a0 ^ a1 ^ xt(a2) ^ xt(a3) ^ a3; s[c * 4 + 3] = xt(a0) ^ a0 ^ a1 ^ a2 ^ xt(a3); }
      for (let i = 0; i < 16; i++) s[i] ^= w[r * 16 + i];
    }
    return s;
  }
  decryptBlock(b) {
    const s = b.slice(0, 16); const w = this.w; for (let i = 0; i < 16; i++) s[i] ^= w[this.nr * 16 + i];
    for (let r = this.nr - 1; r >= 0; r--) {
      const t = s.slice(); for (let c = 0; c < 4; c++) for (let rr = 0; rr < 4; rr++) s[((c + rr) % 4) * 4 + rr] = t[c * 4 + rr];
      for (let i = 0; i < 16; i++) s[i] = INV[s[i]];
      for (let i = 0; i < 16; i++) s[i] ^= w[r * 16 + i];
      if (r > 0) for (let c = 0; c < 4; c++) { const a0 = s[c * 4]; const a1 = s[c * 4 + 1]; const a2 = s[c * 4 + 2]; const a3 = s[c * 4 + 3]; s[c * 4] = mul(a0, 14) ^ mul(a1, 11) ^ mul(a2, 13) ^ mul(a3, 9); s[c * 4 + 1] = mul(a0, 9) ^ mul(a1, 14) ^ mul(a2, 11) ^ mul(a3, 13); s[c * 4 + 2] = mul(a0, 13) ^ mul(a1, 9) ^ mul(a2, 14) ^ mul(a3, 11); s[c * 4 + 3] = mul(a0, 11) ^ mul(a1, 13) ^ mul(a2, 9) ^ mul(a3, 14); }
    }
    return s;
  }
  ecbDecrypt(data) { const out = new Uint8Array(data.length); for (let i = 0; i + 16 <= data.length; i += 16) out.set(this.decryptBlock(data.subarray(i, i + 16)), i); return out; }
  cbcDecrypt(data, iv) { const out = new Uint8Array(data.length); let prev = iv; for (let i = 0; i + 16 <= data.length; i += 16) { const c = data.subarray(i, i + 16); const p = this.decryptBlock(c); for (let j = 0; j < 16; j++) p[j] ^= prev[j]; out.set(p, i); prev = c; } return out; }
  cbcEncrypt(data, iv) { const n = Math.ceil(data.length / 16) * 16 || 16; const src = new Uint8Array(n); src.set(data); const out = new Uint8Array(n); let prev = iv; for (let i = 0; i < n; i += 16) { const b = src.slice(i, i + 16); for (let j = 0; j < 16; j++) b[j] ^= prev[j]; prev = this.encryptBlock(b); out.set(prev, i); } return out; }
}
