// Καθαρισμός HTML (επικόλληση, άνοιγμα σημειωματαρίων άλλων): κρατά μόνο ασφαλείς ετικέτες, ιδιότητες και στυλ.
// Ό,τι δεν είναι στη λίστα αφαιρείται (το περιεχόμενό του μένει ως κείμενο).
const TAGS = new Set(['P', 'DIV', 'BR', 'SPAN', 'B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'DEL', 'SUB', 'SUP', 'UL', 'OL', 'LI', 'A', 'H1', 'H2', 'H3', 'BLOCKQUOTE', 'PRE', 'CODE', 'TABLE', 'THEAD', 'TBODY', 'TR', 'TD', 'TH', 'IMG', 'HR', 'MARK', 'FONT']);
const DROP = new Set(['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'LINK', 'META', 'TITLE', 'HEAD', 'NOSCRIPT', 'TEMPLATE', 'SVG', 'MATH', 'FORM', 'INPUT', 'BUTTON', 'SELECT', 'TEXTAREA', 'VIDEO', 'AUDIO', 'CANVAS', 'BASE']);
const STYLES = ['color', 'background-color', 'font-size', 'font-family', 'font-weight', 'font-style', 'text-decoration', 'text-decoration-line', 'text-align', 'margin-left', 'padding-left', 'width', 'vertical-align'];
const CLASS_OK = /^(tag-[a-z]+|done|ot|att|att-audio)$/;
const safeUrl = (u) => /^(https?:|mailto:|#)/i.test(String(u).trim());
const safeImg = (u) => /^data:image\/(png|jpe?g|gif|webp|bmp);base64,[a-z0-9+/=\s]+$/i.test(String(u).trim());
const safeCss = (v) => !/url\s*\(|expression|javascript:|[<>]/i.test(v);

function clean(node, doc) {
  for (const ch of [...node.childNodes]) {
    if (ch.nodeType === 3) continue;
    if (ch.nodeType !== 1) { ch.remove(); continue; }
    const tag = ch.tagName.toUpperCase();
    if (DROP.has(tag)) { ch.remove(); continue; }
    clean(ch, doc);
    if (!TAGS.has(tag)) { ch.replaceWith(...ch.childNodes); continue; }
    if (tag === 'IMG' && !safeImg(ch.getAttribute('src') || '')) { ch.remove(); continue; }
    // ιδιότητες
    const keep = {};
    if (tag === 'A') { const h = ch.getAttribute('href'); if (h && safeUrl(h)) keep.href = h; }
    if (tag === 'IMG') { keep.src = ch.getAttribute('src'); for (const a of ['width', 'alt']) if (ch.hasAttribute(a)) keep[a] = String(ch.getAttribute(a)).slice(0, 200); }
    if (tag === 'SPAN' && /^[\w-]{1,40}$/.test(ch.getAttribute('data-att') || '')) { keep['data-att'] = ch.getAttribute('data-att'); keep.contenteditable = 'false'; }
    if (tag === 'FONT') { const c = ch.getAttribute('color'); if (c && /^#?[0-9a-z]+$/i.test(c)) keep.color = c; }
    if (tag === 'TD' || tag === 'TH') { for (const a of ['colspan', 'rowspan']) if (/^\d{1,2}$/.test(ch.getAttribute(a) || '')) keep[a] = ch.getAttribute(a); }
    const cls = (ch.getAttribute('class') || '').split(/\s+/).filter((c) => CLASS_OK.test(c)).join(' ');
    let style = '';
    if (ch.style) for (const p of STYLES) { const v = ch.style.getPropertyValue(p); if (v && safeCss(v)) style += `${p}:${v};`; }
    for (const a of [...ch.attributes]) ch.removeAttribute(a.name);
    for (const [k, v] of Object.entries(keep)) ch.setAttribute(k, v);
    if (cls) ch.setAttribute('class', cls);
    if (style) ch.setAttribute('style', style);
    if (tag === 'A') { ch.setAttribute('rel', 'noopener noreferrer'); }
  }
}
/** Επιστρέφει ασφαλές HTML. */
export function sanitize(html) {
  const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  clean(doc.body, doc);
  return doc.body.innerHTML;
}
