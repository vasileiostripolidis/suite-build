// Επιπλέον μορφές αρχείων: άνοιγμα Flat OPC XML, Word 2003 XML, MHT/MHTML, RTF, ODT, Strict Open XML, απλό κείμενο με
// κωδικοποιήσεις (UTF-8/16, Windows-1253/1252, ISO-8859-7, MS-DOS 737/437), ανάκτηση κειμένου από οποιοδήποτε αρχείο,
// αποθήκευση Word 2003 XML / Strict / κειμένου με κωδικοποίηση, μικρογραφία μέσα στο .docx, ενσωμάτωση γραμματοσειρών.
import JSZip from 'jszip';

const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const parseXml = (t) => new DOMParser().parseFromString(t, 'application/xml');

/* =================== κωδικοποιήσεις =================== */
const CP737 = 'ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩαβγδεζηθικλμνξοπρσςτυφχψ░▒▓│┤╡╢╖╕╣║╗╝╜╛┐└┴┬├─┼╞╟╚╔╩╦╠═╬╧╨╤╥╙╘╒╓╫╪┘┌█▄▌▐▀ωάέήϊίόύϋώΆΈΉΊΌΎΏ±≥≤ΪΫ÷≈°∙·√ⁿ²■\u00a0';
const CP437 = 'ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜ¢£¥₧ƒáíóúñÑªº¿⌐¬½¼¡«»░▒▓│┤╡╢╖╕╣║╗╝╜╛┐└┴┬├─┼╞╟╚╔╩╦╠═╬╧╨╤╥╙╘╒╓╫╪┘┌█▄▌▐▀αßΓπΣσµτΦΘΩδ∞φε∩≡±≥≤⌠⌡÷≈°∙·√ⁿ²■\u00a0';
export const ENCODINGS = { 'utf-8': 'Unicode (UTF-8)', 'utf-16le': 'Unicode (UTF-16 LE)', 'utf-16be': 'Unicode (UTF-16 BE)', 'windows-1253': 'Ελληνικά (Windows-1253)', 'iso-8859-7': 'Ελληνικά (ISO-8859-7)', cp737: 'Ελληνικά (MS-DOS 737)', 'windows-1252': 'Δυτικοευρωπαϊκά (Windows-1252)', cp437: 'MS-DOS (437)', 'windows-1251': 'Κυριλλικά (Windows-1251)' };
export function decodeText(buf, enc) {
  const u = new Uint8Array(buf);
  if (enc === 'cp737' || enc === 'cp437') { const T = enc === 'cp737' ? CP737 : CP437; let s = ''; for (const b of u) s += b < 128 ? String.fromCharCode(b) : T[b - 128]; return s; }
  let start = 0; if (enc === 'utf-8' && u[0] === 0xef && u[1] === 0xbb && u[2] === 0xbf) start = 3; if (enc.startsWith('utf-16') && ((u[0] === 0xff && u[1] === 0xfe) || (u[0] === 0xfe && u[1] === 0xff))) start = 2;
  return new TextDecoder(enc).decode(u.subarray(start));
}
export function detectEncoding(buf) {
  const u = new Uint8Array(buf.slice(0, 4));
  if (u[0] === 0xff && u[1] === 0xfe) return 'utf-16le'; if (u[0] === 0xfe && u[1] === 0xff) return 'utf-16be'; if (u[0] === 0xef && u[1] === 0xbb && u[2] === 0xbf) return 'utf-8';
  try { new TextDecoder('utf-8', { fatal: true }).decode(buf); return 'utf-8'; } catch { /* όχι UTF-8 */ }
  const b = new Uint8Array(buf); let hi = 0; let greek = 0; let box = 0; for (const x of b) { if (x > 127) { hi++; if (x >= 0xc1 && x <= 0xfe) greek++; if (x >= 0xb0 && x <= 0xdf) box++; } }
  return hi && box / hi > 0.6 ? 'cp737' : greek / (hi || 1) > 0.5 ? 'windows-1253' : 'windows-1252';
}
/** Κωδικοποίηση κειμένου σε μονοψήφιες κωδικοσελίδες (για αποθήκευση). */
export function encodeText(text, enc, { bom = false, eol = 'crlf' } = {}) {
  const t = text.replace(/\r?\n/g, eol === 'lf' ? '\n' : eol === 'cr' ? '\r' : '\r\n');
  if (enc === 'utf-8') { const b = new TextEncoder().encode(t); return bom ? new Uint8Array([0xef, 0xbb, 0xbf, ...b]) : b; }
  if (enc === 'utf-16le' || enc === 'utf-16be') { const out = new Uint8Array(2 + t.length * 2); out[0] = enc === 'utf-16le' ? 0xff : 0xfe; out[1] = enc === 'utf-16le' ? 0xfe : 0xff; for (let i = 0; i < t.length; i++) { const c = t.charCodeAt(i); out[2 + i * 2 + (enc === 'utf-16le' ? 0 : 1)] = c & 255; out[2 + i * 2 + (enc === 'utf-16le' ? 1 : 0)] = c >> 8; } return out; }
  const map = new Map(); if (enc === 'cp737' || enc === 'cp437') { const T = enc === 'cp737' ? CP737 : CP437; [...T].forEach((c, i) => map.set(c, 128 + i)); }
  else { const dec = new TextDecoder(enc); for (let i = 128; i < 256; i++) { const c = dec.decode(new Uint8Array([i])); if (c !== '\ufffd') map.set(c, i); } }
  const out = new Uint8Array(t.length); let k = 0;
  for (const ch of t) { const c = ch.codePointAt(0); out[k++] = c < 128 ? c : map.get(ch) ?? map.get(ch.normalize('NFC')) ?? 0x3f; }
  return out.subarray(0, k);
}

/* =================== ανάκτηση κειμένου =================== */
export function recoverText(buf) {
  const u = new Uint8Array(buf); const out = [];
  // UTF-16LE τμήματα
  let cur = ''; for (let i = 0; i + 1 < u.length; i += 2) { const c = u[i] | (u[i + 1] << 8); if ((c >= 32 && c < 0x0530 && c !== 0x7f) || (c >= 0x1f00 && c < 0x2070) || c === 0x20ac || c === 10 || c === 13 || c === 9) cur += String.fromCharCode(c); else { if (cur.replace(/\s/g, '').length >= 6) out.push(cur); cur = ''; } } if (cur.replace(/\s/g, '').length >= 6) out.push(cur);
  // 8-bit τμήματα (Windows-1253)
  const dec = new TextDecoder('windows-1253'); let s = 0;
  for (let i = 0; i <= u.length; i++) { const b = u[i]; const ok = i < u.length && (b >= 32 || b === 10 || b === 13 || b === 9) && b !== 127; if (!ok) { if (i - s >= 6) { const t = dec.decode(u.subarray(s, i)); if (/[\p{L}]{3}/u.test(t) && (t.match(/[\p{L}\s.,]/gu) || []).length / t.length > 0.75) out.push(t); } s = i + 1; } }
  const good = (t) => { const ok = (t.match(/[\p{Script=Latin}\p{Script=Greek}\p{Script=Cyrillic}\s\d.,;:!?'"()«»\-–]/gu) || []).length; return ok / t.length > 0.85 && /[\p{L}]{3}/u.test(t); };
  const seen = new Set(); return out.map((t) => t.trim()).filter((t) => t && good(t) && !seen.has(t) && seen.add(t)).join('\n');
}

/* =================== MHT / MHTML =================== */
function qpDecode(s) { return s.replace(/=\r?\n/g, '').replace(/=([0-9A-F]{2})/gi, (m, h) => String.fromCharCode(parseInt(h, 16))); }
export function mhtToHtml(buf) {
  const raw = new TextDecoder('latin1').decode(buf);
  const bm = raw.match(/boundary="?([^";\r\n]+)"?/i); if (!bm) return null;
  const parts = raw.split('--' + bm[1]).slice(1).filter((p) => !p.startsWith('--'));
  const res = {}; let html = null; let htmlCharset = 'utf-8';
  for (const p of parts) {
    const i = p.search(/\r?\n\r?\n/); if (i < 0) continue; const head = p.slice(0, i); const body = p.slice(i).replace(/^\r?\n\r?\n/, '').replace(/\r?\n$/, '');
    const type = (head.match(/Content-Type:\s*([^;\r\n]+)/i) || [])[1]?.trim().toLowerCase() || ''; const enc = (head.match(/Content-Transfer-Encoding:\s*([^\r\n]+)/i) || [])[1]?.trim().toLowerCase() || '';
    const loc = (head.match(/Content-Location:\s*([^\r\n]+)/i) || [])[1]?.trim(); const cid = (head.match(/Content-ID:\s*<?([^>\r\n]+)>?/i) || [])[1]?.trim(); const cs = (head.match(/charset="?([^";\r\n]+)/i) || [])[1];
    let bytes;
    if (enc === 'base64') { const b = atob(body.replace(/\s/g, '')); bytes = Uint8Array.from(b, (c) => c.charCodeAt(0)); }
    else { const t = enc === 'quoted-printable' ? qpDecode(body) : body; bytes = Uint8Array.from(t, (c) => c.charCodeAt(0) & 255); }
    if (type === 'text/html' && html == null) { htmlCharset = cs || 'utf-8'; try { html = new TextDecoder(htmlCharset).decode(bytes); } catch { html = new TextDecoder('utf-8').decode(bytes); } }
    else if (type.startsWith('image/')) { let bin = ''; for (let k = 0; k < bytes.length; k += 0x8000) bin += String.fromCharCode(...bytes.subarray(k, k + 0x8000)); const url = `data:${type};base64,${btoa(bin)}`; if (loc) { res[loc] = url; res[loc.split('/').pop()] = url; } if (cid) res['cid:' + cid] = url; }
  }
  if (html == null) return null;
  return html.replace(/(src|href)=(["'])([^"']+)\2/gi, (m, a, q, u) => (res[u] || res[u.split('/').pop()] ? `${a}=${q}${res[u] || res[u.split('/').pop()]}${q}` : m));
}

/* =================== Flat OPC (.xml) και Word 2003 XML =================== */
export async function flatOpcToDocx(text) {
  const d = parseXml(text); const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
  const parts = d.getElementsByTagNameNS(PKG, 'part'); if (!parts.length) return null;
  const zip = new JSZip(); const types = new Map();
  for (const p of parts) {
    const name = p.getAttributeNS(PKG, 'name') || p.getAttribute('pkg:name'); const ct = p.getAttributeNS(PKG, 'contentType') || p.getAttribute('pkg:contentType'); const path = name.replace(/^\//, '');
    const xd = p.getElementsByTagNameNS(PKG, 'xmlData')[0]; const bd = p.getElementsByTagNameNS(PKG, 'binaryData')[0];
    if (xd) { const el = [...xd.childNodes].find((n) => n.nodeType === 1); zip.file(path, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(el)); }
    else if (bd) zip.file(path, bd.textContent.replace(/\s/g, ''), { base64: true });
    types.set(name, ct);
  }
  if (!zip.file('[Content_Types].xml')) {
    const ov = [...types].filter(([n]) => !/\.rels$/.test(n)).map(([n, ct]) => `<Override PartName="${esc(n)}" ContentType="${esc(ct)}"/>`).join('');
    zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${ov}</Types>`);
  }
  return (await zip.generateAsync({ type: 'uint8array' })).buffer;
}
const W03 = 'http://schemas.microsoft.com/office/word/2003/wordml';
export function word2003ToHtml(text) {
  const d = parseXml(text); const body = d.getElementsByTagNameNS(W03, 'body')[0]; if (!body) return null;
  const att = (el, n) => el?.getAttributeNS(W03, n) ?? el?.getAttribute('w:' + n);
  const k = (el, n) => [...(el?.childNodes || [])].find((c) => c.localName === n);
  const binData = {}; for (const b of d.getElementsByTagNameNS(W03, 'binData')) binData[att(b, 'name')] = b.textContent.replace(/\s/g, '');
  const run = (r) => {
    const pr = k(r, 'rPr'); let t = ''; for (const c of r.childNodes) { if (c.localName === 't') t += esc(c.textContent); if (c.localName === 'tab') t += '\t'; if (c.localName === 'br') t += '<br>'; if (c.localName === 'pict') { const im = c.getElementsByTagNameNS('urn:schemas-microsoft-com:vml', 'imagedata')[0]; const src = im && binData[im.getAttribute('src')]; if (src) t += `<img src="data:image/${/\.jpe?g$/i.test(im.getAttribute('src')) ? 'jpeg' : 'png'};base64,${src}">`; } }
    if (!pr || !t) return t; const st = []; const sz = att(k(pr, 'sz'), 'val'); if (sz) st.push(`font-size:${+sz / 2}pt`); const col = att(k(pr, 'color'), 'val'); if (col && col !== 'auto') st.push(`color:#${col}`); const fn = att(k(pr, 'rFonts'), 'ascii'); if (fn) st.push(`font-family:${fn}`);
    if (st.length) t = `<span style="${st.join(';')}">${t}</span>`; if (k(pr, 'b') && att(k(pr, 'b'), 'val') !== 'off') t = `<strong>${t}</strong>`; if (k(pr, 'i') && att(k(pr, 'i'), 'val') !== 'off') t = `<em>${t}</em>`; if (k(pr, 'u') && att(k(pr, 'u'), 'val') !== 'none') t = `<u>${t}</u>`; if (k(pr, 'strike')) t = `<s>${t}</s>`;
    return t;
  };
  const inl = (p) => [...p.childNodes].map((c) => (c.localName === 'r' ? run(c) : c.localName === 'hlink' ? `<a href="${esc(att(c, 'dest') || '')}">${[...c.childNodes].filter((x) => x.localName === 'r').map(run).join('')}</a>` : ['fldSimple', 'smartTag', 'ins'].includes(c.localName) ? inl(c) : '')).join('');
  const para = (p) => { const pr = k(p, 'pPr'); const sty = att(k(pr, 'pStyle'), 'val') || ''; const jc = att(k(pr, 'jc'), 'val'); const al = jc && jc !== 'left' ? ` style="text-align:${jc === 'both' ? 'justify' : jc}"` : ''; const h = sty.match(/^(?:Heading|Επικεφαλίδα)\s?(\d)$/i); const tag = h ? 'h' + Math.min(6, +h[1]) : 'p'; return `<${tag}${al}>${inl(p)}</${tag}>`; };
  const blocks = (el) => [...el.childNodes].map((c) => (c.localName === 'p' ? para(c) : c.localName === 'tbl' ? `<table><tbody>${[...c.childNodes].filter((r) => r.localName === 'tr').map((r) => `<tr>${[...r.childNodes].filter((x) => x.localName === 'tc').map((tc) => `<td>${blocks(tc)}</td>`).join('')}</tr>`).join('')}</tbody></table>` : ['sect', 'sub-section'].includes(c.localName) ? blocks(c) : '')).join('');
  return blocks(body);
}
/** Αποθήκευση ως Word 2003 XML (βασική μορφοποίηση, επικεφαλίδες, λίστες ως παράγραφοι, πίνακες, σύνδεσμοι). */
export function jsonToWord2003(doc, props = {}) {
  const rpr = (marks = []) => { const o = []; for (const m of marks) { if (m.type === 'bold') o.push('<w:b/>'); if (m.type === 'italic') o.push('<w:i/>'); if (m.type === 'underline') o.push('<w:u w:val="single"/>'); if (m.type === 'strike') o.push('<w:strike/>'); if (m.type === 'textStyle') { if (m.attrs?.color && /^#/.test(m.attrs.color)) o.push(`<w:color w:val="${m.attrs.color.slice(1)}"/>`); if (m.attrs?.fontSize) o.push(`<w:sz w:val="${Math.round(parseFloat(m.attrs.fontSize) * 2)}"/>`); if (m.attrs?.fontFamily) o.push(`<w:rFonts w:ascii="${esc(m.attrs.fontFamily)}" w:h-ansi="${esc(m.attrs.fontFamily)}"/>`); } } return o.length ? `<w:rPr>${o.join('')}</w:rPr>` : ''; };
  const runs = (n) => (n.content || []).map((c) => { if (c.type === 'text') { const link = c.marks?.find((m) => m.type === 'link'); const r = `<w:r>${rpr(c.marks)}<w:t>${esc(c.text)}</w:t></w:r>`; return link ? `<w:hlink w:dest="${esc(link.attrs.href)}">${r}</w:hlink>` : r; } if (c.type === 'hardBreak') return '<w:r><w:br/></w:r>'; return ''; }).join('');
  const block = (n, list) => {
    if (n.type === 'paragraph' || n.type === 'heading') { const al = n.attrs?.textAlign && n.attrs.textAlign !== 'left' ? `<w:jc w:val="${n.attrs.textAlign === 'justify' ? 'both' : n.attrs.textAlign}"/>` : ''; const st = n.type === 'heading' ? `<w:pStyle w:val="Heading${n.attrs.level}"/>` : list ? '<w:pStyle w:val="ListParagraph"/>' : ''; return `<w:p>${st || al ? `<w:pPr>${st}${al}</w:pPr>` : ''}${list ? `<w:r><w:t>${list} </w:t></w:r>` : ''}${runs(n)}</w:p>`; }
    if (n.type === 'bulletList' || n.type === 'orderedList') return (n.content || []).map((li, i) => (li.content || []).map((c, k) => block(c, k === 0 ? (n.type === 'bulletList' ? '•' : `${i + 1}.`) : '')).join('')).join('');
    if (n.type === 'table') return `<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>${(n.content || []).map((r) => `<w:tr>${(r.content || []).map((c) => `<w:tc>${(c.content || []).map((x) => block(x)).join('') || '<w:p/>'}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
    if (n.type === 'blockquote') return (n.content || []).map((x) => block(x)).join('');
    if (n.content) return (n.content || []).map((x) => block(x)).join('');
    return '';
  };
  const styles = '<w:styles>' + [1, 2, 3, 4, 5, 6].map((l) => `<w:style w:type="paragraph" w:styleId="Heading${l}"><w:name w:val="heading ${l}"/><w:pPr><w:outlineLvl w:val="${l - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${[32, 28, 26, 24, 22, 22][l - 1]}"/></w:rPr></w:style>`).join('') + '</w:styles>';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<?mso-application progid="Word.Document"?>\n<w:wordDocument xmlns:w="${W03}" xmlns:o="urn:schemas-microsoft-com:office:office" xml:space="preserve"><o:DocumentProperties>${props.title ? `<o:Title>${esc(props.title)}</o:Title>` : ''}${props.author ? `<o:Author>${esc(props.author)}</o:Author>` : ''}</o:DocumentProperties>${styles}<w:body>${(doc.content || []).map((n) => block(n)).join('')}<w:sectPr/></w:body></w:wordDocument>`;
}

/* =================== Strict Open XML =================== */
const STRICT = [['http://purl.oclc.org/ooxml/wordprocessingml/main', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'], ['http://purl.oclc.org/ooxml/officeDocument/relationships', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'], ['http://purl.oclc.org/ooxml/drawingml/main', 'http://schemas.openxmlformats.org/drawingml/2006/main'], ['http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'], ['http://purl.oclc.org/ooxml/drawingml/picture', 'http://schemas.openxmlformats.org/drawingml/2006/picture'], ['http://purl.oclc.org/ooxml/officeDocument/math', 'http://schemas.openxmlformats.org/officeDocument/2006/math'], ['http://purl.oclc.org/ooxml/officeDocument/customProperties', 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties'], ['http://purl.oclc.org/ooxml/officeDocument/extendedProperties', 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'], ['http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes', 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'], ['http://purl.oclc.org/ooxml/officeDocument/relationships/', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/']];
async function mapNamespaces(buf, toStrict) {
  const zip = await JSZip.loadAsync(buf); let changed = false;
  for (const name of Object.keys(zip.files)) {
    if (!/\.(xml|rels)$/i.test(name)) continue; let t = await zip.file(name).async('string'); const o = t;
    for (const [s, tr] of STRICT) t = toStrict ? t.split(tr).join(s) : t.split(s).join(tr);
    if (toStrict && name === 'word/document.xml') t = t.replace(/<w:document /, '<w:document w:conformance="strict" ').replace(/w:conformance="strict" ([^>]*)w:conformance="strict"/, 'w:conformance="strict" $1');
    if (!toStrict) t = t.replace(/\sw:conformance="strict"/g, '');
    if (t !== o) { zip.file(name, t); changed = true; }
  }
  return { changed, buf: (await zip.generateAsync({ type: 'uint8array' })).buffer };
}
export async function strictToTransitional(buf) { const zip = await JSZip.loadAsync(buf); const doc = await zip.file('word/document.xml')?.async('string'); if (!doc || !/purl\.oclc\.org\/ooxml/.test(doc)) return null; return (await mapNamespaces(buf, false)).buf; }
export async function transitionalToStrict(bytes) { return new Uint8Array((await mapNamespaces(bytes, true)).buf); }

/* =================== RTF =================== */
export function rtfToHtml(buf) {
  const src = new TextDecoder('latin1').decode(buf); let cp = +(src.match(/\\ansicpg(\d+)/) || [])[1] || 1252;
  let dec; try { dec = new TextDecoder('windows-' + cp); } catch { dec = new TextDecoder('windows-1252'); }
  const fonts = {}; const colors = [null]; const out = []; let para = ''; let inTable = false; let row = []; let cell = ''; const rows = [];
  const stack = []; let st = { b: 0, i: 0, u: 0, s: 0, fs: 24, cf: 0, f: 0, skip: 0, uc: 1, al: '', sup: 0, sub: 0, hl: 0 };
  let pendingBytes = []; let i = 0; let ucSkip = 0;
  const flushBytes = () => { if (pendingBytes.length) { emit(dec.decode(new Uint8Array(pendingBytes))); pendingBytes = []; } };
  const wrap = (t) => { if (!t) return ''; let h = t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); const css = []; if (st.fs && st.fs !== 24) css.push(`font-size:${st.fs / 2}pt`); if (st.cf && colors[st.cf]) css.push(`color:${colors[st.cf]}`); if (fonts[st.f] && !/Times New Roman/i.test(fonts[st.f])) css.push(`font-family:${fonts[st.f]}`); if (css.length) h = `<span style="${css.join(';')}">${h}</span>`; if (st.b) h = `<strong>${h}</strong>`; if (st.i) h = `<em>${h}</em>`; if (st.u) h = `<u>${h}</u>`; if (st.s) h = `<s>${h}</s>`; if (st.sup) h = `<sup>${h}</sup>`; if (st.sub) h = `<sub>${h}</sub>`; return h; };
  function emit(t) { if (st.skip) return; if (inTable) cell += wrap(t); else { if (rows.length) flushRows(); para += wrap(t); } }
  const endPara = () => { flushBytes(); if (inTable) { cell += '<br>'; return; } if (rows.length) flushRows(); out.push(`<p${st.al ? ` style="text-align:${st.al}"` : ''}>${para}</p>`); para = ''; };
  const dests = new Set(['fonttbl', 'colortbl', 'stylesheet', 'info', 'header', 'footer', 'headerl', 'headerr', 'footerl', 'footerr', 'headerf', 'footerf', 'pict', 'fldinst', 'listtable', 'listoverridetable', 'rsidtbl', 'generator', 'xmlnstbl', 'themedata', 'colorschememapping', 'latentstyles', 'datastore', 'mmathPr', 'pgdsctbl', 'object', 'bkmkstart', 'bkmkend', 'field', 'nonshppict', 'shp', 'filetbl', 'listtext', 'pntext', 'pntxtb', 'pntxta', 'fldrslt-x', 'footnote', 'annotation', 'atnid', 'atnauthor', 'wgrffmtfilter', 'xe', 'tc']);
  let group = null; let picHex = ''; let picType = '';
  while (i < src.length) {
    const ch = src[i];
    if (ch === '{') { flushBytes(); stack.push({ ...st, group }); if (group !== 'fonttbl' && group !== 'colortbl') group = null; i++; continue; }
    if (ch === '}') { flushBytes(); if (group === 'fonttbl-entry') { /* */ } if (group === 'pict' && picHex) { const b = picHex.replace(/[^0-9a-f]/gi, ''); let bin = ''; for (let k = 0; k + 1 < b.length; k += 2) bin += String.fromCharCode(parseInt(b.slice(k, k + 2), 16)); if (picType) { const img = `<img src="data:image/${picType};base64,${btoa(bin)}">`; if (inTable) cell += img; else para += img; } picHex = ''; picType = ''; } const prev = stack.pop() || st; group = prev.group; delete prev.group; st = prev; i++; continue; }
    if (ch === '\\') {
      const m = src.slice(i).match(/^\\([a-z]+)(-?\d+)? ?|^\\'([0-9a-f]{2})|^\\([^a-z])/i); if (!m) { i++; continue; }
      i += m[0].length;
      if (m[3]) { if (ucSkip > 0) { ucSkip--; continue; } if (!st.skip) pendingBytes.push(parseInt(m[3], 16)); continue; }
      if (m[4]) { const c = m[4]; if (c === '*') { st.skip = st.skip || 1; continue; } if (c === '~') emit('\u00a0'); else if (c === '-') { /* προαιρετικό ενωτικό */ } else if (c === '_') emit('\u2011'); else if (c === '\n' || c === '\r') endPara(); else if ('\\{}'.includes(c)) emit(c); continue; }
      flushBytes(); const w = m[1]; const n = m[2] != null ? +m[2] : null;
      if (dests.has(w)) { if (w === 'fonttbl') group = 'fonttbl'; else if (w === 'colortbl') group = 'colortbl'; else if (w === 'pict') { group = 'pict'; } else st.skip = 1; continue; }
      if (group === 'pict') { if (w === 'pngblip') picType = 'png'; if (w === 'jpegblip') picType = 'jpeg'; continue; }
      switch (w) {
        case 'par': endPara(); break; case 'line': emit('\n'); if (!inTable) para += '<br>'; break; case 'tab': emit('\t'); break; case 'page': flushBytes(); out.push('<div class="page-break"></div>'); break;
        case 'b': st.b = n === 0 ? 0 : 1; break; case 'i': st.i = n === 0 ? 0 : 1; break; case 'ul': st.u = n === 0 ? 0 : 1; break; case 'ulnone': st.u = 0; break; case 'strike': st.s = n === 0 ? 0 : 1; break;
        case 'super': st.sup = 1; break; case 'sub': st.sub = 1; break; case 'nosupersub': st.sup = 0; st.sub = 0; break;
        case 'fs': st.fs = n; break; case 'cf': st.cf = n; break; case 'f': st.f = n; break; case 'plain': Object.assign(st, { b: 0, i: 0, u: 0, s: 0, fs: 24, cf: 0, sup: 0, sub: 0 }); break;
        case 'qc': st.al = 'center'; break; case 'qr': st.al = 'right'; break; case 'qj': st.al = 'justify'; break; case 'ql': st.al = ''; break; case 'pard': st.al = ''; inTable = false; break;
        case 'u': { const c = n < 0 ? n + 65536 : n; emit(String.fromCharCode(c)); ucSkip = st.uc; break; } case 'uc': st.uc = n; break;
        case 'emdash': emit('—'); break; case 'endash': emit('–'); break; case 'lquote': emit('‘'); break; case 'rquote': emit('’'); break; case 'ldblquote': emit('“'); break; case 'rdblquote': emit('”'); break; case 'bullet': emit('•'); break;
        case 'trowd': inTable = true; break; case 'cell': flushBytes(); row.push(cell); cell = ''; break; case 'row': rows.push(row); row = []; break;
        case 'intbl': inTable = true; break;
        case 'red': if (group === 'colortbl') st._r = n; break; case 'green': if (group === 'colortbl') st._g = n; break; case 'blue': if (group === 'colortbl') st._b = n; break;
        case 'ansicpg': cp = n; try { dec = new TextDecoder('windows-' + n); } catch { /* */ } break;
        default: break;
      }
      continue;
    }
    if (ch === '\r' || ch === '\n') { i++; continue; }
    if (group === 'colortbl') { if (ch === ';') { colors.push(st._r != null ? `rgb(${st._r},${st._g || 0},${st._b || 0})` : null); st._r = null; st._g = null; st._b = null; } i++; continue; }
    if (group === 'fonttbl') { const cands = [';', '{', '}', '\\'].map((c) => src.indexOf(c, i)).filter((x) => x >= 0); const stop = cands.length ? Math.min(...cands) : src.length; const name = src.slice(i, stop).trim(); if (name && !st.skip) fonts[st.f] = (fonts[st.f] && src[i - 1] !== ' ' ? fonts[st.f] : '') + name; i = stop + (src[stop] === ';' ? 1 : 0); continue; }
    if (group === 'pict') { picHex += ch; i++; continue; }
    if (ucSkip > 0) { ucSkip--; i++; continue; }
    if (!st.skip) { flushBytes(); emit(ch); } i++;
  }
  function flushRows() { if (!rows.length) return; if (para) { out.push(`<p>${para}</p>`); para = ''; } out.push(`<table><tbody>${rows.map((r) => `<tr>${r.map((c) => `<td><p>${c.replace(/<br>$/, '')}</p></td>`).join('')}</tr>`).join('')}</tbody></table>`); rows.length = 0; inTable = false; }
  flushBytes(); flushRows(); if (para) out.push(`<p>${para}</p>`);
  return out.join('');
}

/* =================== ODT =================== */
export async function odtToHtml(buf) {
  const zip = await JSZip.loadAsync(buf); const xml = await zip.file('content.xml')?.async('string'); if (!xml) return null;
  const stylesXml = await zip.file('styles.xml')?.async('string');
  const d = parseXml(xml); const auto = {};
  const collect = (doc) => { if (!doc) return; for (const s of doc.getElementsByTagNameNS('*', 'style')) { if (s.namespaceURI !== 'urn:oasis:names:tc:opendocument:xmlns:style:1.0') continue; const name = s.getAttribute('style:name'); const tp = [...s.childNodes].find((c) => c.localName === 'text-properties'); const pp = [...s.childNodes].find((c) => c.localName === 'paragraph-properties'); const css = []; const g = (el, a) => el?.getAttribute(a);
    if (g(tp, 'fo:font-weight') === 'bold') css.push('font-weight:bold'); if (g(tp, 'fo:font-style') === 'italic') css.push('font-style:italic'); if (g(tp, 'style:text-underline-style') && g(tp, 'style:text-underline-style') !== 'none') css.push('text-decoration:underline'); if (g(tp, 'style:text-line-through-style') && g(tp, 'style:text-line-through-style') !== 'none') css.push('text-decoration:line-through');
    if (g(tp, 'fo:color')) css.push('color:' + g(tp, 'fo:color')); if (g(tp, 'fo:font-size') && !/%/.test(g(tp, 'fo:font-size'))) css.push('font-size:' + g(tp, 'fo:font-size')); if (g(tp, 'style:font-name')) css.push(`font-family:${g(tp, 'style:font-name')}`); if (g(tp, 'fo:background-color') && g(tp, 'fo:background-color') !== 'transparent') css.push('background-color:' + g(tp, 'fo:background-color'));
    if (g(pp, 'fo:text-align')) css.push('text-align:' + ({ start: 'left', end: 'right' }[g(pp, 'fo:text-align')] || g(pp, 'fo:text-align')));
    auto[name] = { css: css.join(';'), parent: s.getAttribute('style:parent-style-name') }; } };
  collect(stylesXml && parseXml(stylesXml)); collect(d);
  const cssOf = (name) => { let c = ''; let k = name; let n = 0; while (k && auto[k] && n++ < 5) { c = auto[k].css + (c ? ';' + c : ''); k = auto[k].parent; } return c; };
  const imgs = {}; for (const f of Object.keys(zip.files)) if (/^Pictures\//.test(f)) imgs[f] = `data:image/${/\.png$/i.test(f) ? 'png' : /\.svg$/i.test(f) ? 'svg+xml' : /\.gif$/i.test(f) ? 'gif' : 'jpeg'};base64,${await zip.file(f).async('base64')}`;
  const inline = (el) => [...el.childNodes].map((c) => {
    if (c.nodeType === 3) return esc(c.textContent);
    const ln = c.localName;
    if (ln === 's') return '\u00a0'.repeat(+c.getAttribute('text:c') || 1); if (ln === 'tab') return '\t'; if (ln === 'line-break') return '<br>';
    if (ln === 'span') { const css = cssOf(c.getAttribute('text:style-name')); return css ? `<span style="${css}">${inline(c)}</span>` : inline(c); }
    if (ln === 'a') return `<a href="${esc(c.getAttribute('xlink:href') || '')}">${inline(c)}</a>`;
    if (ln === 'frame') { const im = [...c.childNodes].find((x) => x.localName === 'image'); const href = im?.getAttribute('xlink:href'); return href && imgs[href] ? `<img src="${imgs[href]}">` : ''; }
    if (ln === 'note') { const body = [...c.childNodes].find((x) => x.localName === 'note-body'); return `<sup data-footnote data-text="${esc(body?.textContent || '')}"></sup>`; }
    if (['bookmark', 'bookmark-start', 'bookmark-end', 'soft-page-break', 'sequence-decls'].includes(ln)) return '';
    return inline(c);
  }).join('');
  const block = (el) => [...el.childNodes].map((c) => {
    const ln = c.localName; if (c.nodeType !== 1) return '';
    if (ln === 'p') { const css = cssOf(c.getAttribute('text:style-name')); return `<p${css ? ` style="${css}"` : ''}>${inline(c)}</p>`; }
    if (ln === 'h') { const l = Math.min(6, +c.getAttribute('text:outline-level') || 1); return `<h${l}>${inline(c)}</h${l}>`; }
    if (ln === 'list') { const ordered = /Numbering|^L\d|Num/i.test(c.getAttribute('text:style-name') || '') && !/Bullet/i.test(c.getAttribute('text:style-name') || ''); return `<${ordered ? 'ol' : 'ul'}>${[...c.childNodes].filter((x) => x.localName === 'list-item').map((li) => `<li>${block(li)}</li>`).join('')}</${ordered ? 'ol' : 'ul'}>`; }
    if (ln === 'table') return `<table><tbody>${[...c.getElementsByTagNameNS('*', 'table-row')].map((r) => `<tr>${[...r.childNodes].filter((x) => x.localName === 'table-cell').map((tc) => { const cs = +tc.getAttribute('table:number-columns-spanned') || 1; return `<td${cs > 1 ? ` colspan="${cs}"` : ''}>${block(tc) || '<p></p>'}</td>`; }).join('')}</tr>`).join('')}</tbody></table>`;
    if (['section', 'text', 'index-body', 'table-of-content'].includes(ln)) return block(c);
    return '';
  }).join('');
  const body = d.getElementsByTagNameNS('*', 'text')[0]; return body ? block(body) : null;
}

/* =================== μικρογραφία =================== */
export async function makeThumbnail(title, text) {
  const cv = document.createElement('canvas'); cv.width = 256; cv.height = 362; const x = cv.getContext('2d');
  x.fillStyle = '#fff'; x.fillRect(0, 0, 256, 362); x.strokeStyle = '#ccc'; x.strokeRect(0.5, 0.5, 255, 361);
  x.fillStyle = '#1f3864'; x.font = 'bold 15px Segoe UI, sans-serif'; const wrapText = (t, y, lh, max, font, color) => { x.font = font; x.fillStyle = color; let line = ''; for (const w of t.split(/\s+/)) { if (x.measureText(line + ' ' + w).width > 216 && line) { x.fillText(line, 20, y); y += lh; line = w; if (y > max) return y; } else line = (line + ' ' + w).trim(); } if (line) x.fillText(line, 20, y); return y + lh; };
  let y = wrapText(title || '', 36, 18, 90, 'bold 15px Segoe UI, sans-serif', '#1f3864');
  wrapText(text.replace(/\s+/g, ' ').slice(0, 900), y + 6, 11, 345, '8px Segoe UI, sans-serif', '#444');
  const b = await new Promise((r) => cv.toBlob(r, 'image/jpeg', 0.85)); return new Uint8Array(await b.arrayBuffer());
}
export async function addThumbnail(bytes, jpeg) {
  const zip = await JSZip.loadAsync(bytes); zip.file('docProps/thumbnail.jpeg', jpeg);
  let rels = await zip.file('_rels/.rels').async('string'); if (!rels.includes('thumbnail')) rels = rels.replace('</Relationships>', '<Relationship Id="rIdThumb" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" Target="docProps/thumbnail.jpeg"/></Relationships>'); zip.file('_rels/.rels', rels);
  let ct = await zip.file('[Content_Types].xml').async('string'); if (!/Extension="jpeg"/i.test(ct)) ct = ct.replace('</Types>', '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>'); zip.file('[Content_Types].xml', ct);
  return zip.generateAsync({ type: 'uint8array' });
}

/* =================== ενσωμάτωση γραμματοσειρών =================== */
const FONT_FILES = { Arial: ['arial.ttf', 'arialbd.ttf', 'ariali.ttf', 'arialbi.ttf'], Calibri: ['calibri.ttf', 'calibrib.ttf', 'calibrii.ttf', 'calibriz.ttf'], Cambria: ['cambria.ttc', 'cambriab.ttf', 'cambriai.ttf', 'cambriaz.ttf'], 'Times New Roman': ['times.ttf', 'timesbd.ttf', 'timesi.ttf', 'timesbi.ttf'], Georgia: ['georgia.ttf', 'georgiab.ttf', 'georgiai.ttf', 'georgiaz.ttf'], Verdana: ['verdana.ttf', 'verdanab.ttf', 'verdanai.ttf', 'verdanaz.ttf'], Tahoma: ['tahoma.ttf', 'tahomabd.ttf'], 'Segoe UI': ['segoeui.ttf', 'segoeuib.ttf', 'segoeuii.ttf', 'segoeuiz.ttf'], 'Trebuchet MS': ['trebuc.ttf', 'trebucbd.ttf', 'trebucit.ttf', 'trebucbi.ttf'], 'Courier New': ['cour.ttf', 'courbd.ttf', 'couri.ttf', 'courbi.ttf'], Consolas: ['consola.ttf', 'consolab.ttf', 'consolai.ttf', 'consolaz.ttf'], 'Century Gothic': ['GOTHIC.TTF', 'GOTHICB.TTF', 'GOTHICI.TTF', 'GOTHICBI.TTF'], Garamond: ['GARA.TTF', 'GARABD.TTF', 'GARAIT.TTF'], 'Book Antiqua': ['BKANT.TTF', 'ANTQUAB.TTF', 'ANTQUAI.TTF', 'ANTQUABI.TTF'], 'Palatino Linotype': ['pala.ttf', 'palab.ttf', 'palai.ttf', 'palabi.ttf'], Candara: ['Candara.ttf', 'Candarab.ttf', 'Candarai.ttf', 'Candaraz.ttf'], Constantia: ['constan.ttf', 'constanb.ttf', 'constani.ttf', 'constanz.ttf'], Corbel: ['corbel.ttf', 'corbelb.ttf', 'corbeli.ttf', 'corbelz.ttf'], 'Comic Sans MS': ['comic.ttf', 'comicbd.ttf', 'comici.ttf', 'comicz.ttf'], Impact: ['impact.ttf'], Aptos: ['Aptos.ttf', 'Aptos-Bold.ttf', 'Aptos-Italic.ttf', 'Aptos-BoldItalic.ttf'] };
function guid() { const h = [...crypto.getRandomValues(new Uint8Array(16))].map((b) => b.toString(16).padStart(2, '0')).join('').toUpperCase(); return `{${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20)}}`; }
function obfuscate(font, key) {
  const hex = key.replace(/[{}-]/g, ''); const kb = []; for (let i = 0; i < 16; i++) kb.push(parseInt(hex.slice(i * 2, i * 2 + 2), 16)); kb.reverse();
  const out = new Uint8Array(font); for (let i = 0; i < 32; i++) out[i] ^= kb[i % 16]; return out;
}
/** Ενσωματώνει τις γραμματοσειρές του εγγράφου (Windows) ως word/fonts/fontN.odttf. readFile(path) → ArrayBuffer. */
export async function embedFonts(bytes, families, readFile, fontsDir = 'C:\\Windows\\Fonts\\') {
  const zip = await JSZip.loadAsync(bytes); let ft = await zip.file('word/fontTable.xml')?.async('string');
  if (!ft) ft = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"></w:fonts>';
  if (!/xmlns:r=/.test(ft)) ft = ft.replace('<w:fonts ', '<w:fonts xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
  let rels = (await zip.file('word/_rels/fontTable.xml.rels')?.async('string')) || '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  let n = 0; const done = [];
  for (const fam of families) {
    const files = FONT_FILES[fam] || [fam.replace(/\s+/g, '').toLowerCase() + '.ttf']; const kinds = ['Regular', 'Bold', 'Italic', 'BoldItalic']; let emb = '';
    for (let k = 0; k < Math.min(4, files.length); k++) {
      if (/\.ttc$/i.test(files[k])) continue;
      let data; try { data = await readFile(fontsDir + files[k]); } catch { continue; } if (!data) continue;
      const key = guid(); const id = `rIdFont${++n}`; zip.file(`word/fonts/font${n}.odttf`, obfuscate(data, key));
      rels = rels.replace('</Relationships>', `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font${n}.odttf"/></Relationships>`);
      emb += `<w:embed${kinds[k]} r:id="${id}" w:fontKey="${key}"/>`;
    }
    if (!emb) continue; done.push(fam);
    const re = new RegExp(`(<w:font w:name="${fam.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*>)([\\s\\S]*?)(</w:font>)`);
    if (re.test(ft)) ft = ft.replace(re, (m, a, b, c) => a + b.replace(/<w:embed\w+[^>]*\/>/g, '') + emb + c); else ft = ft.replace('</w:fonts>', `<w:font w:name="${esc(fam)}">${emb}</w:font></w:fonts>`);
  }
  if (!done.length) return { bytes, done };
  zip.file('word/fontTable.xml', ft); zip.file('word/_rels/fontTable.xml.rels', rels);
  let ct = await zip.file('[Content_Types].xml').async('string'); if (!/Extension="odttf"/.test(ct)) ct = ct.replace('</Types>', '<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/></Types>'); zip.file('[Content_Types].xml', ct);
  let settings = await zip.file('word/settings.xml')?.async('string'); if (settings && !/embedTrueTypeFonts/.test(settings)) { settings = settings.replace(/(<w:settings[^>]*>)/, '$1<w:embedTrueTypeFonts/><w:saveSubsetFonts/>'); zip.file('word/settings.xml', settings); }
  return { bytes: await zip.generateAsync({ type: 'uint8array' }), done };
}
