// Γραμμωτοί κώδικες σε SVG: QR (qrcode-generator, MIT), CODE128, CODE39, EAN13, EAN8, UPCA, ITF14 (δική μας υλοποίηση).
import qrcode from 'qrcode-generator';

const svgBars = (bits, { h = 50, mod = 2, text = '', quiet = 10 } = {}) => {
  const w = (bits.length + quiet * 2) * mod; let x = quiet * mod; let rects = '';
  for (let i = 0; i < bits.length;) { if (bits[i] === '1') { let j = i; while (bits[j] === '1') j++; rects += `<rect x="${x + (i - 0) * 0}" y="0" width="${(j - i) * mod}" height="${h}"/>`; x += (j - i) * mod; i = j; } else { x += mod; i++; } }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h + (text ? 16 : 0)}" viewBox="0 0 ${w} ${h + (text ? 16 : 0)}"><rect width="100%" height="100%" fill="#fff"/><g fill="#000">${rects}</g>${text ? `<text x="${w / 2}" y="${h + 13}" font-family="Consolas,monospace" font-size="12" text-anchor="middle">${text.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</text>` : ''}</svg>`;
};

/* ---------- CODE128 (σύνολο B, με αυτόματη χρήση C για ζεύγη ψηφίων) ---------- */
const C128 = ['212222', '222122', '222221', '121223', '121322', '131222', '122213', '122312', '132212', '221213', '221312', '231212', '112232', '122132', '122231', '113222', '123122', '123221', '223211', '221132', '221231', '213212', '223112', '312131', '311222', '321122', '321221', '312212', '322112', '322211', '212123', '212321', '232121', '111323', '131123', '131321', '112313', '132113', '132311', '211313', '231113', '231311', '112133', '112331', '132131', '113123', '113321', '133121', '313121', '211331', '231131', '213113', '213311', '213131', '311123', '311321', '331121', '312113', '312311', '332111', '314111', '221411', '431111', '111224', '111422', '121124', '121421', '141122', '141221', '112214', '112412', '122114', '122411', '142112', '142211', '241211', '221114', '413111', '241112', '134111', '111242', '121142', '121241', '114212', '124112', '124211', '411212', '421112', '421211', '212141', '214121', '412121', '111143', '111341', '131141', '114113', '114311', '411113', '411311', '113141', '114131', '311141', '411131', '211412', '211214', '211232', '2331112'];
const widthsToBits = (w) => w.split('').map((n, i) => (i % 2 ? '0' : '1').repeat(+n)).join('');
export function code128(data) {
  const codes = []; let set = /^\d{4,}/.test(data) ? 'C' : 'B'; codes.push(set === 'C' ? 105 : 104);
  let i = 0;
  while (i < data.length) {
    const digits = data.slice(i).match(/^\d+/)?.[0] || '';
    if (set === 'B' && digits.length >= 6 && digits.length % 2 === 0) { codes.push(99); set = 'C'; }
    if (set === 'C') { if (/^\d\d/.test(data.slice(i))) { codes.push(+data.slice(i, i + 2)); i += 2; continue; } codes.push(100); set = 'B'; }
    const c = data.charCodeAt(i) - 32; codes.push(c >= 0 && c < 96 ? c : 0); i++;
  }
  const sum = codes.reduce((a, c, k) => a + c * (k || 1), 0) % 103; codes.push(sum, 106);
  return codes.map((c) => widthsToBits(C128[c])).join('');
}
/* ---------- CODE39 ---------- */
const C39 = { 0: '000110100', 1: '100100001', 2: '001100001', 3: '101100000', 4: '000110001', 5: '100110000', 6: '001110000', 7: '000100101', 8: '100100100', 9: '001100100', A: '100001001', B: '001001001', C: '101001000', D: '000011001', E: '100011000', F: '001011000', G: '000001101', H: '100001100', I: '001001100', J: '000011100', K: '100000011', L: '001000011', M: '101000010', N: '000010011', O: '100010010', P: '001010010', Q: '000000111', R: '100000110', S: '001000110', T: '000010110', U: '110000001', V: '011000001', W: '111000000', X: '010010001', Y: '110010000', Z: '011010000', '-': '010000101', '.': '110000100', ' ': '011000100', $: '010101000', '/': '010100010', '+': '010001010', '%': '000101010', '*': '010010100' };
export function code39(data) {
  return ('*' + data.toUpperCase().replace(/[^0-9A-Z\-. $/+%]/g, '') + '*').split('').map((ch) => C39[ch].split('').map((b, i) => (i % 2 ? '0' : '1').repeat(b === '1' ? 3 : 1)).join('') + '0').join('');
}
/* ---------- EAN/UPC ---------- */
const L = ['0001101', '0011001', '0010011', '0111101', '0100011', '0110001', '0101111', '0111011', '0110111', '0001011'];
const G = L.map((c) => c.split('').reverse().map((b) => (b === '1' ? '0' : '1')).join('')).map((c) => c.split('').reverse().join('')).map((c) => c);
const Gc = L.map((c) => c.split('').map((b) => (b === '1' ? '0' : '1')).reverse().join(''));
const R = L.map((c) => c.split('').map((b) => (b === '1' ? '0' : '1')).join(''));
const PAR = ['LLLLLL', 'LLGLGG', 'LLGGLG', 'LLGGGL', 'LGLLGG', 'LGGLLG', 'LGGGLL', 'LGLGLG', 'LGLGGL', 'LGGLGL'];
const check = (d) => { const s = d.split('').reverse().reduce((a, c, i) => a + +c * (i % 2 ? 1 : 3), 0); return String((10 - (s % 10)) % 10); };
export function ean13(data) {
  let d = data.replace(/\D/g, '').slice(0, 12).padStart(12, '0'); d += check(d);
  const p = PAR[+d[0]]; let bits = '101';
  for (let i = 1; i <= 6; i++) bits += p[i - 1] === 'L' ? L[+d[i]] : Gc[+d[i]];
  bits += '01010'; for (let i = 7; i <= 12; i++) bits += R[+d[i]];
  return { bits: bits + '101', text: d };
}
export function ean8(data) {
  let d = data.replace(/\D/g, '').slice(0, 7).padStart(7, '0'); d += check(d);
  let bits = '101'; for (let i = 0; i < 4; i++) bits += L[+d[i]]; bits += '01010'; for (let i = 4; i < 8; i++) bits += R[+d[i]];
  return { bits: bits + '101', text: d };
}
export function itf(data) {
  let d = data.replace(/\D/g, ''); if (d.length % 2) d = '0' + d;
  const P = ['00110', '10001', '01001', '11000', '00101', '10100', '01100', '00011', '10010', '01010'];
  let bits = '1010';
  for (let i = 0; i < d.length; i += 2) { const a = P[+d[i]]; const b = P[+d[i + 1]]; for (let k = 0; k < 5; k++) bits += '1'.repeat(a[k] === '1' ? 3 : 1) + '0'.repeat(b[k] === '1' ? 3 : 1); }
  return { bits: bits + '11101', text: d };
}
export function qrSvg(data, { size = 120, ec = 'M' } = {}) {
  const q = qrcode(0, ec); q.addData(unescape(encodeURIComponent(data))); q.make();
  const n = q.getModuleCount(); const m = size / (n + 8); let path = '';
  for (let r = 0; r < n; r++) for (let c = 0; c < n; c++) if (q.isDark(r, c)) path += `M${((c + 4) * m).toFixed(2)} ${((r + 4) * m).toFixed(2)}h${m.toFixed(2)}v${m.toFixed(2)}h-${m.toFixed(2)}z`;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 ${size} ${size}"><rect width="100%" height="100%" fill="#fff"/><path d="${path}" fill="#000"/></svg>`;
}
/** type: QR, CODE128, CODE39, EAN13, EAN8, JAN13, JAN8, UPCA, ITF14, NW7 → SVG ή null */
export function barcodeSvg(type, data, { height = 50, text = true } = {}) {
  const t = String(type || 'QR').toUpperCase();
  try {
    if (t === 'QR') return qrSvg(data, { size: Math.max(60, height * 2) });
    if (t === 'CODE128') return svgBars(code128(data), { h: height, text: text ? data : '' });
    if (t === 'CODE39' || t === 'NW7') return svgBars(code39(data), { h: height, mod: 1.5, text: text ? data.toUpperCase() : '' });
    if (t === 'EAN13' || t === 'JAN13') { const e = ean13(data); return svgBars(e.bits, { h: height, text: text ? e.text : '' }); }
    if (t === 'UPCA') { const e = ean13('0' + data.replace(/\D/g, '').slice(0, 11)); return svgBars(e.bits, { h: height, text: text ? e.text.slice(1) : '' }); }
    if (t === 'EAN8' || t === 'JAN8') { const e = ean8(data); return svgBars(e.bits, { h: height, text: text ? e.text : '' }); }
    if (t === 'ITF14' || t === 'POSTNET') { const e = itf(data); return svgBars(e.bits, { h: height, text: text ? e.text : '' }); }
  } catch { return null; }
  return null;
}
void G;
