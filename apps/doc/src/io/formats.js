// Επιπλέον μορφές αποθήκευσης (όπως το «Αποθήκευση ως» του Word):
// παραλλαγές .docx (docm/dotx/dotm), XML του Word (Flat OPC), RTF, OpenDocument (.odt), ιστοσελίδα μονού αρχείου (.mht).
import JSZip from 'jszip';

const enc = new TextEncoder();
const xmlEsc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/* ---------------- .docm / .dotx / .dotm ---------------- */
const MAIN_CT = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  docm: 'application/vnd.ms-word.document.macroEnabled.main+xml',
  dotx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
  dotm: 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
};
/** Μετατρέπει ένα .docx σε .docm/.dotx/.dotm (αλλάζει μόνο τον τύπο του κύριου μέρους). */
export async function docxAs(bytes, ext) {
  if (ext === 'docx') return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const ct = await zip.file('[Content_Types].xml').async('string');
  zip.file('[Content_Types].xml', ct.replace(MAIN_CT.docx, MAIN_CT[ext]));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/* ---------------- XML του Word (Flat OPC, ένα αρχείο .xml) ---------------- */
export async function docxToFlatXml(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const ct = new DOMParser().parseFromString(await zip.file('[Content_Types].xml').async('string'), 'application/xml');
  const defaults = {}; const overrides = {};
  ct.querySelectorAll('Default').forEach((d) => { defaults[d.getAttribute('Extension').toLowerCase()] = d.getAttribute('ContentType'); });
  ct.querySelectorAll('Override').forEach((o) => { overrides[o.getAttribute('PartName')] = o.getAttribute('ContentType'); });
  let out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<?mso-application progid="Word.Document"?>\n<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">';
  for (const name of Object.keys(zip.files)) {
    const f = zip.files[name];
    if (f.dir || name === '[Content_Types].xml') continue;
    const part = '/' + name;
    const type = overrides[part] || defaults[name.split('.').pop().toLowerCase()] || 'application/octet-stream';
    if (/xml$/.test(type) || /\.(xml|rels)$/i.test(name)) {
      const xml = (await f.async('string')).replace(/^\uFEFF?<\?xml[^>]*\?>\s*/, '');
      out += `<pkg:part pkg:name="${xmlEsc(part)}" pkg:contentType="${xmlEsc(type)}"><pkg:xmlData>${xml}</pkg:xmlData></pkg:part>`;
    } else {
      const b64 = await f.async('base64');
      out += `<pkg:part pkg:name="${xmlEsc(part)}" pkg:contentType="${xmlEsc(type)}" pkg:compression="store"><pkg:binaryData>${b64.replace(/(.{76})/g, '$1\n')}</pkg:binaryData></pkg:part>`;
    }
  }
  return enc.encode(out + '</pkg:package>');
}

/* ---------------- Βοηθητικά για τα marks του TipTap ---------------- */
const ptOf = (v) => { if (!v) return null; const n = parseFloat(v); return /px/.test(v) ? n * 0.75 : n; };
function hexOf(c) {
  if (!c) return null;
  c = String(c).trim();
  if (/^#[0-9a-f]{3}$/i.test(c)) return c.slice(1).split('').map((x) => x + x).join('').toLowerCase();
  if (/^#[0-9a-f]{6}/i.test(c)) return c.slice(1, 7).toLowerCase();
  const m = c.match(/rgba?\((\d+)[ ,]+(\d+)[ ,]+(\d+)/);
  return m ? [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('') : null;
}
function markInfo(marks = []) {
  const r = {};
  for (const m of marks) {
    const a = m.attrs || {};
    switch (m.type) {
      case 'bold': r.b = true; break;
      case 'italic': r.i = true; break;
      case 'underline': r.u = true; break;
      case 'strike': r.s = true; break;
      case 'subscript': r.sub = true; break;
      case 'superscript': r.sup = true; break;
      case 'code': r.font = 'Consolas'; break;
      case 'highlight': r.hl = hexOf(a.color) || 'fde047'; break;
      case 'link': r.href = a.href; break;
      case 'deletion': r.del = true; break;
      case 'textStyle':
        if (a.fontSize) r.size = ptOf(a.fontSize);
        if (a.fontFamily) r.font = a.fontFamily.split(',')[0].replace(/["']/g, '').trim();
        if (a.color) r.color = hexOf(a.color);
        if (a.backgroundColor) r.hl = hexOf(a.backgroundColor);
        if (a.underlineStyle) r.u = true;
        if (a.doubleStrike) r.s = true;
        if (a.textTransform === 'uppercase') r.caps = true;
        if (a.fontVariant === 'small-caps') r.smallcaps = true;
        if (a.hidden) r.hidden = true;
        break;
      default:
    }
  }
  return r;
}
const HEAD_PT = { 1: 16, 2: 13, 3: 12, 4: 11, 5: 11, 6: 11 };
const dataUrlInfo = (src) => { const m = /^data:image\/(png|jpe?g|gif|svg\+xml|webp|bmp);base64,(.*)$/i.exec(src || ''); return m ? { type: m[1].toLowerCase().replace('jpg', 'jpeg'), b64: m[2] } : null; };
const b64ToBytes = (b64) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));

/** Μετατρέπει SVG/WebP/GIF σε PNG (το RTF/ODT θέλουν PNG ή JPEG). */
async function toRaster(src, w, h) {
  const info = dataUrlInfo(src);
  if (info && (info.type === 'png' || info.type === 'jpeg')) return { ...info, bytes: b64ToBytes(info.b64) };
  try {
    const img = new Image(); img.src = src; await img.decode();
    const cw = Math.round(w || img.naturalWidth || 300); const chh = Math.round(h || (img.naturalHeight * cw) / (img.naturalWidth || cw) || 200);
    const cv = document.createElement('canvas'); cv.width = cw * 2; cv.height = chh * 2;
    cv.getContext('2d').drawImage(img, 0, 0, cv.width, cv.height);
    const url = cv.toDataURL('image/png'); const b64 = url.split(',')[1];
    return { type: 'png', b64, bytes: b64ToBytes(b64) };
  } catch { return null; }
}

/* ---------------- RTF ---------------- */
export async function jsonToRtf(doc, page) {
  const fonts = ['Calibri']; const colors = [];
  const fontIdx = (f) => { let i = fonts.indexOf(f); if (i < 0) { fonts.push(f); i = fonts.length - 1; } return i; };
  const colorIdx = (hex) => { let i = colors.indexOf(hex); if (i < 0) { colors.push(hex); i = colors.length - 1; } return i + 1; };
  const rtfText = (t) => {
    let o = '';
    for (const ch of t) {
      const c = ch.codePointAt(0);
      if (ch === '\\' || ch === '{' || ch === '}') o += '\\' + ch;
      else if (ch === '\t') o += '\\tab ';
      else if (c < 128) o += ch;
      else if (c > 0xffff) { const s = String.fromCodePoint(c); for (const u of [s.charCodeAt(0), s.charCodeAt(1)]) o += `\\u${u > 32767 ? u - 65536 : u}?`; }
      else o += `\\u${c > 32767 ? c - 65536 : c}?`;
    }
    return o;
  };
  const contentW = Math.round((page.contentWidthPx || 600) * 15);
  const run = (text, marks, extra = {}) => {
    const m = { ...extra, ...markInfo(marks) };
    if (m.del) return '';
    let pre = '';
    if (m.b) pre += '\\b'; if (m.i) pre += '\\i'; if (m.u) pre += '\\ul'; if (m.s) pre += '\\strike';
    if (m.sub) pre += '\\sub'; if (m.sup) pre += '\\super'; if (m.caps) pre += '\\caps'; if (m.smallcaps) pre += '\\scaps'; if (m.hidden) pre += '\\v';
    if (m.size) pre += `\\fs${Math.round(m.size * 2)}`;
    if (m.font) pre += `\\f${fontIdx(m.font)}`;
    if (m.color) pre += `\\cf${colorIdx(m.color)}`;
    if (m.hl) pre += `\\chcbpat${colorIdx(m.hl)}\\highlight${colorIdx(m.hl)}`;
    const body = `{${pre}${pre ? ' ' : ''}${rtfText(text)}}`;
    return m.href ? `{\\field{\\*\\fldinst HYPERLINK "${m.href.replace(/[\\"]/g, '')}"}{\\fldrslt ${body}}}` : body;
  };
  const inline = async (nodes = [], extra = {}) => {
    let o = '';
    for (const n of nodes) {
      if (n.type === 'text') o += run(n.text, n.marks, extra);
      else if (n.type === 'hardBreak') o += '\\line ';
      else if (n.type === 'footnote') o += `{\\super\\chftn}{\\footnote\\pard\\plain\\fs20{\\super\\chftn} ${rtfText(n.attrs?.text || '')}}`;
      else if (n.type === 'image') o += await pict(n.attrs);
      else if (n.type === 'mergeField') o += run(`«${n.attrs?.name || ''}»`, n.marks, extra);
      else if (n.content) o += await inline(n.content, extra);
      else if (n.attrs?.latex) o += run(n.attrs.latex, [], { i: true });
    }
    return o;
  };
  const pict = async (a = {}) => {
    const r = await toRaster(a.src, a.width, a.height); if (!r) return '';
    const w = Math.round((a.width || 300) * 15); const h = Math.round((a.height || (a.width || 300) * 0.66) * 15);
    let hex = ''; for (const b of r.bytes) hex += b.toString(16).padStart(2, '0');
    return `{\\pict${r.type === 'png' ? '\\pngblip' : '\\jpegblip'}\\picwgoal${w}\\pichgoal${h} ${hex.replace(/(.{128})/g, '$1\n')}}`;
  };
  const para = (a = {}, inTable = false) => {
    let p = '\\pard\\plain' + (inTable ? '\\intbl' : '');
    p += { center: '\\qc', right: '\\qr', justify: '\\qj' }[a.textAlign] || '\\ql';
    if (a.indent) p += `\\li${Math.round(a.indent * 720)}`;
    if (a.indentRight) p += `\\ri${Math.round(a.indentRight * 20)}`;
    if (a.firstLine) p += `\\fi${Math.round(a.firstLine * 20)}`;
    p += `\\sb${Math.round((a.spaceBefore ?? 0) * 20)}\\sa${Math.round((a.spaceAfter ?? 8) * 20)}`;
    if (a.lineHeight) p += `\\sl${Math.round(parseFloat(a.lineHeight) * 240)}\\slmult1`;
    return p + '\\fs22 ';
  };
  const block = async (n, ctx = {}) => {
    const a = n.attrs || {};
    switch (n.type) {
      case 'paragraph': return para(a, ctx.inTable) + await inline(n.content, a.titleStyle ? { size: 28, color: hexOf(page.theme?.h1) || '1e3a8a' } : {}) + (ctx.inTable ? '' : '\\par\n');
      case 'heading': return para({ ...a, spaceBefore: a.spaceBefore ?? 12, spaceAfter: a.spaceAfter ?? 4 }, ctx.inTable) + `\\outlinelevel${a.level - 1} ` + await inline(n.content, { b: true, size: HEAD_PT[a.level], color: hexOf(page.theme?.[a.level === 1 ? 'h1' : a.level === 2 ? 'h2' : 'h3']) || '1e3a8a' }) + (ctx.inTable ? '' : '\\par\n');
      case 'bulletList': case 'orderedList': case 'taskList': {
        let o = ''; let i = 1; const lvl = (ctx.level || 0) + 1;
        for (const li of n.content || []) {
          const mark = n.type === 'orderedList' ? `${i++}.` : n.type === 'taskList' ? (li.attrs?.checked ? '\u2611' : '\u2610') : '\u2022';
          let first = true;
          for (const c of li.content || []) {
            if (c.type === 'paragraph') { o += para({ ...c.attrs, indent: lvl * 0.5, firstLine: -18, spaceAfter: 2 }) + (first ? rtfText(mark) + '\\tab ' : '\\tab ') + await inline(c.content) + '\\par\n'; first = false; }
            else o += await block(c, { level: lvl });
          }
        }
        return o;
      }
      case 'blockquote': { let o = ''; for (const c of n.content || []) o += await block({ ...c, attrs: { ...c.attrs, indent: 1 } }, ctx); return o; }
      case 'codeBlock': return para(a) + run((n.content || []).map((x) => x.text).join(''), [], { font: 'Consolas', size: 10 }).replace(/\n/g, '\\line ') + '\\par\n';
      case 'horizontalRule': return '\\pard\\brdrb\\brdrs\\brdrw10\\brsp20\\par\n';
      case 'pageBreak': return '\\page\n';
      case 'table': {
        let o = '';
        for (const row of n.content || []) {
          const cells = row.content || []; const cw = Math.round(contentW / Math.max(1, cells.length));
          o += '\\trowd\\trgaph108\\trleft0';
          cells.forEach((c, i) => { const bg = hexOf(c.attrs?.background); o += `${bg ? `\\clcbpat${colorIdx(bg)}` : ''}\\clbrdrt\\brdrs\\brdrw10\\clbrdrl\\brdrs\\brdrw10\\clbrdrb\\brdrs\\brdrw10\\clbrdrr\\brdrs\\brdrw10\\cellx${cw * (i + 1)}`; });
          o += '\n';
          for (const c of cells) {
            const parts = [];
            for (const b of c.content || []) parts.push(await block(b, { inTable: true }));
            o += parts.join('\\par ') + '\\cell\n';
          }
          o += '\\row\n';
        }
        return o + '\\pard\\par\n';
      }
      case 'image': return para({ textAlign: a.align === 'center' ? 'center' : a.align === 'right' ? 'right' : 'left' }) + await pict(a) + '\\par\n';
      default: {
        if (n.content?.some((c) => c.type === 'text')) return para(a) + await inline(n.content) + '\\par\n';
        let o = ''; for (const c of n.content || []) o += await block(c, ctx); return o;
      }
    }
  };
  let body = '';
  for (const n of doc.content || []) body += await block(n);
  const M = page.margins || { t: page.marginTw || 1440, b: page.marginTw || 1440, l: page.marginTw || 1440, r: page.marginTw || 1440 };
  const hf = (kind, ctl) => { const v = page[kind]; if (!v || (!v.left && !v.right)) return ''; const t = (s) => rtfText(s || '').replace(/\{page\}/g, '{\\field{\\*\\fldinst PAGE}}').replace(/\{total\}/g, '{\\field{\\*\\fldinst NUMPAGES}}'); return `{\\${ctl}\\pard\\plain\\fs18\\tqr\\tx${contentW} ${t(v.left)}\\tab ${t(v.right)}\\par}`; };
  const head = `{\\rtf1\\ansi\\ansicpg1253\\deff0\\uc1{\\fonttbl${fonts.map((f, i) => `{\\f${i}\\fnil\\fcharset161 ${rtfText(f)};}`).join('')}}{\\colortbl;${colors.map((c) => `\\red${parseInt(c.slice(0, 2), 16)}\\green${parseInt(c.slice(2, 4), 16)}\\blue${parseInt(c.slice(4, 6), 16)};`).join('')}}`
    + `{\\info{\\title ${rtfText(page.props?.title || '')}}{\\author ${rtfText(page.props?.author || '')}}{\\subject ${rtfText(page.props?.subject || '')}}}`
    + `\\paperw${page.wTw}\\paperh${page.hTw}\\margl${M.l}\\margr${M.r}\\margt${M.t}\\margb${M.b}${page.landscape ? '\\landscape' : ''}\\viewkind4\\f0\\fs22\n`
    + hf('header', 'header') + hf('footer', 'footer');
  return enc.encode(head + body + '}');
}

/* ---------------- OpenDocument Text (.odt) ---------------- */
export async function jsonToOdt(doc, page) {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' });
  const pStyles = new Map(); const tStyles = new Map(); const pics = [];
  const cm = (px) => (px / 37.795).toFixed(3) + 'cm';
  const pStyle = (a = {}, extra = '') => {
    const props = [];
    if (a.textAlign && a.textAlign !== 'left') props.push(`fo:text-align="${a.textAlign === 'justify' ? 'justify' : a.textAlign === 'center' ? 'center' : 'end'}"`);
    if (a.indent) props.push(`fo:margin-left="${(a.indent * 1.27).toFixed(2)}cm"`);
    if (a.indentRight) props.push(`fo:margin-right="${(a.indentRight / 28.35).toFixed(2)}cm"`);
    if (a.firstLine) props.push(`fo:text-indent="${(a.firstLine / 28.35).toFixed(2)}cm"`);
    if (a.spaceBefore != null) props.push(`fo:margin-top="${a.spaceBefore}pt"`);
    if (a.spaceAfter != null) props.push(`fo:margin-bottom="${a.spaceAfter}pt"`);
    if (a.lineHeight) props.push(`fo:line-height="${Math.round(parseFloat(a.lineHeight) * 100)}%"`);
    if (extra) props.push(extra);
    if (!props.length) return null;
    const key = props.join(' ');
    if (!pStyles.has(key)) pStyles.set(key, 'P' + (pStyles.size + 1));
    return pStyles.get(key);
  };
  const tStyle = (marks) => {
    const m = markInfo(marks); const props = [];
    if (m.b) props.push('fo:font-weight="bold"'); if (m.i) props.push('fo:font-style="italic"');
    if (m.u) props.push('style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"');
    if (m.s) props.push('style:text-line-through-style="solid"');
    if (m.sub) props.push('style:text-position="sub 58%"'); if (m.sup) props.push('style:text-position="super 58%"');
    if (m.size) props.push(`fo:font-size="${m.size}pt"`);
    if (m.font) props.push(`style:font-name="${xmlEsc(m.font)}" fo:font-family="${xmlEsc(m.font)}"`);
    if (m.color) props.push(`fo:color="#${m.color}"`);
    if (m.hl) props.push(`fo:background-color="#${m.hl}"`);
    if (m.caps) props.push('fo:text-transform="uppercase"'); if (m.smallcaps) props.push('fo:font-variant="small-caps"');
    if (m.hidden) props.push('text:display="none"');
    if (!props.length) return { m, name: null };
    const key = props.join(' ');
    if (!tStyles.has(key)) tStyles.set(key, 'T' + (tStyles.size + 1));
    return { m, name: tStyles.get(key) };
  };
  const text = (t) => xmlEsc(t).replace(/\t/g, '<text:tab/>').replace(/ {2,}/g, (s) => ' ' + `<text:s text:c="${s.length - 1}"/>`).replace(/^ /, '<text:s/>');
  const inline = async (nodes = []) => {
    let o = '';
    for (const n of nodes) {
      if (n.type === 'text') {
        const { m, name } = tStyle(n.marks); if (m.del) continue;
        let s = text(n.text);
        if (name) s = `<text:span text:style-name="${name}">${s}</text:span>`;
        if (m.href) s = `<text:a xlink:type="simple" xlink:href="${xmlEsc(m.href)}">${s}</text:a>`;
        o += s;
      } else if (n.type === 'hardBreak') o += '<text:line-break/>';
      else if (n.type === 'footnote') o += `<text:note text:note-class="footnote"><text:note-citation/><text:note-body><text:p text:style-name="Footnote">${text(n.attrs?.text || '')}</text:p></text:note-body></text:note>`;
      else if (n.type === 'image') o += await frame(n.attrs);
      else if (n.type === 'mergeField') o += text(`«${n.attrs?.name || ''}»`);
      else if (n.content) o += await inline(n.content);
      else if (n.attrs?.latex) o += text(n.attrs.latex);
    }
    return o;
  };
  const frame = async (a = {}) => {
    const r = await toRaster(a.src, a.width, a.height); if (!r) return '';
    const name = `Pictures/img${pics.length + 1}.${r.type === 'png' ? 'png' : 'jpg'}`;
    pics.push({ name, bytes: r.bytes, type: r.type === 'png' ? 'image/png' : 'image/jpeg' });
    const w = a.width || 300; const h = a.height || w * 0.66;
    return `<draw:frame draw:style-name="fr1" text:anchor-type="as-char" svg:width="${cm(w)}" svg:height="${cm(h)}"><draw:image xlink:href="${name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>${a.alt ? `<svg:desc>${xmlEsc(a.alt)}</svg:desc>` : ''}</draw:frame>`;
  };
  const p = async (n, tag = 'p', extraAttr = '', extraStyle = '') => {
    const st = pStyle(n.attrs, extraStyle);
    const parent = n.type === 'heading' ? `Heading_20_${n.attrs.level}` : n.attrs?.titleStyle ? 'Title' : 'Standard';
    const sname = st || parent;
    if (st) pStyles.set('__parent_' + st, parent);
    return `<text:${tag} text:style-name="${sname}"${extraAttr}>${await inline(n.content)}</text:${tag}>`;
  };
  let pageBreakNext = false;
  const block = async (n) => {
    const a = n.attrs || {};
    const brk = pageBreakNext ? 'fo:break-before="page"' : ''; pageBreakNext = false;
    switch (n.type) {
      case 'paragraph': return p(n, 'p', '', brk);
      case 'heading': return p(n, 'h', ` text:outline-level="${a.level}"`, brk);
      case 'bulletList': case 'orderedList': case 'taskList': {
        let o = `<text:list text:style-name="${n.type === 'orderedList' ? 'LNum' : 'LBul'}">`;
        for (const li of n.content || []) {
          o += '<text:list-item>';
          for (const c of li.content || []) {
            if (c.type === 'paragraph' && n.type === 'taskList') o += `<text:p text:style-name="Standard">${li.attrs?.checked ? '\u2611' : '\u2610'} ${await inline(c.content)}</text:p>`;
            else o += await block(c);
          }
          o += '</text:list-item>';
        }
        return o + '</text:list>';
      }
      case 'blockquote': { let o = ''; for (const c of n.content || []) o += await block({ ...c, attrs: { ...c.attrs, indent: 1 } }); return o; }
      case 'codeBlock': return `<text:p text:style-name="Preformatted_20_Text">${text((n.content || []).map((x) => x.text).join('')).replace(/\n/g, '<text:line-break/>')}</text:p>`;
      case 'horizontalRule': return '<text:p text:style-name="Horizontal_20_Line"/>';
      case 'pageBreak': pageBreakNext = true; return '';
      case 'table': {
        const cols = Math.max(...(n.content || []).map((r) => (r.content || []).length), 1);
        let o = `<table:table table:style-name="Tbl"><table:table-column table:number-columns-repeated="${cols}"/>`;
        for (const row of n.content || []) {
          o += '<table:table-row>';
          for (const c of row.content || []) {
            const bg = hexOf(c.attrs?.background);
            let inner = ''; for (const b of c.content || []) inner += await block(b);
            const span = c.attrs?.colspan > 1 ? c.attrs.colspan : 1;
            o += `<table:table-cell table:style-name="${bg ? 'C_' + bg : 'Cell'}" office:value-type="string"${span > 1 ? ` table:number-columns-spanned="${span}"` : ''}>${inner || '<text:p/>'}</table:table-cell>` + '<table:covered-table-cell/>'.repeat(span - 1);
            if (bg) cellBgs.add(bg);
          }
          o += '</table:table-row>';
        }
        return o + '</table:table>';
      }
      case 'image': return `<text:p text:style-name="${pStyle({ textAlign: a.align === 'center' ? 'center' : a.align === 'right' ? 'right' : 'left' }) || 'Standard'}">${await frame(a)}</text:p>`;
      default: {
        if (n.content?.some((c) => c.type === 'text')) return p(n);
        let o = ''; for (const c of n.content || []) o += await block(c); return o;
      }
    }
  };
  const cellBgs = new Set();
  let body = '';
  for (const n of doc.content || []) body += await block(n);
  const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="1.3"';
  const auto = [...pStyles].filter(([k]) => !k.startsWith('__parent_')).map(([props, name]) => `<style:style style:name="${name}" style:family="paragraph" style:parent-style-name="${pStyles.get('__parent_' + name) || 'Standard'}"><style:paragraph-properties ${props}/></style:style>`).join('')
    + [...tStyles].map(([props, name]) => `<style:style style:name="${name}" style:family="text"><style:text-properties ${props}/></style:style>`).join('')
    + '<style:style style:name="Tbl" style:family="table"><style:table-properties style:width="100%" table:align="margins"/></style:style>'
    + '<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.1cm" fo:border="0.5pt solid #999999"/></style:style>'
    + [...cellBgs].map((c) => `<style:style style:name="C_${c}" style:family="table-cell"><style:table-cell-properties fo:background-color="#${c}" fo:padding="0.1cm" fo:border="0.5pt solid #999999"/></style:style>`).join('')
    + '<style:style style:name="fr1" style:family="graphic"><style:graphic-properties style:vertical-pos="top" style:vertical-rel="baseline"/></style:style>'
    + '<text:list-style style:name="LBul">' + [1, 2, 3, 4, 5].map((l) => `<text:list-level-style-bullet text:level="${l}" text:bullet-char="${'•◦▪•◦'[l - 1]}"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-0.635cm" fo:margin-left="${(l * 1.27).toFixed(2)}cm"/></style:list-level-properties></text:list-level-style-bullet>`).join('') + '</text:list-style>'
    + '<text:list-style style:name="LNum">' + [1, 2, 3, 4, 5].map((l) => `<text:list-level-style-number text:level="${l}" style:num-suffix="." style:num-format="${'1ai1a'[l - 1]}"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-0.635cm" fo:margin-left="${(l * 1.27).toFixed(2)}cm"/></style:list-level-properties></text:list-level-style-number>`).join('') + '</text:list-style>';
  zip.file('content.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles>${auto}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`);
  const tcm = (tw) => ((tw ?? page.marginTw ?? 1440) / 1440 * 2.54).toFixed(2) + 'cm';
  const hfText = (v) => xmlEsc(`${v.left || ''}${v.left && v.right ? '\t' : ''}${v.right || ''}`).replace(/\t/g, '<text:tab/>').replace(/\{page\}/g, '<text:page-number text:select-page="current"/>').replace(/\{total\}/g, '<text:page-count/>');
  const theme = page.theme || {};
  const head = (lvl, size) => `<style:style style:name="Heading_20_${lvl}" style:display-name="Heading ${lvl}" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Standard" style:default-outline-level="${lvl}"><style:paragraph-properties fo:margin-top="${lvl === 1 ? 12 : 8}pt" fo:margin-bottom="4pt" fo:keep-with-next="always"/><style:text-properties fo:font-size="${size}pt" fo:font-weight="bold" fo:color="${theme[lvl === 1 ? 'h1' : lvl === 2 ? 'h2' : 'h3'] || '#1e3a8a'}"/></style:style>`;
  zip.file('styles.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS}><office:font-face-decls/><office:styles>
<style:default-style style:family="paragraph"><style:paragraph-properties fo:margin-bottom="8pt" fo:line-height="115%"/><style:text-properties style:font-name="Calibri" fo:font-family="Calibri" fo:font-size="11pt" fo:language="el" fo:country="GR"/></style:default-style>
<style:style style:name="Standard" style:family="paragraph" style:class="text"/>
${[1, 2, 3, 4, 5, 6].map((l) => head(l, HEAD_PT[l])).join('')}
<style:style style:name="Title" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-bottom="6pt"/><style:text-properties fo:font-size="28pt" fo:color="${theme.h1 || '#1e3a8a'}"/></style:style>
<style:style style:name="Footnote" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-size="10pt"/></style:style>
<style:style style:name="Preformatted_20_Text" style:display-name="Preformatted Text" style:family="paragraph"><style:text-properties style:font-name="Consolas" fo:font-family="Consolas" fo:font-size="10pt"/></style:style>
<style:style style:name="Horizontal_20_Line" style:display-name="Horizontal Line" style:family="paragraph"><style:paragraph-properties fo:border-bottom="0.5pt solid #808080" fo:padding="0cm"/></style:style>
<style:style style:name="Header" style:family="paragraph"><style:paragraph-properties><style:tab-stops><style:tab-stop style:position="${((page.contentWidthPx || 600) / 37.795).toFixed(2)}cm" style:type="right"/></style:tab-stops></style:paragraph-properties><style:text-properties fo:font-size="9pt" fo:color="#777777"/></style:style>
</office:styles><office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="${(page.wTw / 567).toFixed(2)}cm" fo:page-height="${(page.hTw / 567).toFixed(2)}cm" style:print-orientation="${page.landscape ? 'landscape' : 'portrait'}" fo:margin-top="${tcm(page.margins?.t)}" fo:margin-bottom="${tcm(page.margins?.b)}" fo:margin-left="${tcm(page.margins?.l)}" fo:margin-right="${tcm(page.margins?.r)}"/></style:page-layout></office:automatic-styles>
<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1">${page.header && (page.header.left || page.header.right) ? `<style:header><text:p text:style-name="Header">${hfText(page.header)}</text:p></style:header>` : ''}${page.footer && (page.footer.left || page.footer.right) ? `<style:footer><text:p text:style-name="Header">${hfText(page.footer)}</text:p></style:footer>` : ''}</style:master-page></office:master-styles></office:document-styles>`);
  const pr = page.props || {};
  zip.file('meta.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS}><office:meta><meta:generator>DOC</meta:generator><dc:title>${xmlEsc(pr.title)}</dc:title><dc:subject>${xmlEsc(pr.subject)}</dc:subject><dc:creator>${xmlEsc(pr.author)}</dc:creator><dc:description>${xmlEsc(pr.description)}</dc:description><meta:keyword>${xmlEsc(pr.keywords)}</meta:keyword><dc:date>${new Date().toISOString().slice(0, 19)}</dc:date></office:meta></office:document-meta>`);
  for (const pic of pics) zip.file(pic.name, pic.bytes);
  zip.file('META-INF/manifest.xml', `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.text"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>${pics.map((x) => `<manifest:file-entry manifest:full-path="${x.name}" manifest:media-type="${x.type}"/>`).join('')}</manifest:manifest>`);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.oasis.opendocument.text' });
}

/* ---------------- Ιστοσελίδες ---------------- */
const PAGE_CSS = 'body{font-family:Calibri,Arial,sans-serif;font-size:11pt;max-width:800px;margin:40px auto;line-height:1.4;color:#111}table{border-collapse:collapse}td,th{border:1px solid #999;padding:4px 8px}img{max-width:100%}ins{color:#0f7b3f}del{color:#c62828}.comment-mark{background:#fff3c4}';
export function htmlPage(bodyHtml, title, filtered = false) {
  let body = bodyHtml;
  if (filtered) {
    // «φιλτραρισμένη»: χωρίς ειδικά χαρακτηριστικά της εφαρμογής, σχόλια, αλλαγές
    const d = new DOMParser().parseFromString(`<body>${bodyHtml}</body>`, 'text/html');
    d.querySelectorAll('del[data-track], .tc-del').forEach((e) => e.remove());
    d.querySelectorAll('ins[data-track], .tc-ins, .comment-mark').forEach((e) => e.replaceWith(...e.childNodes));
    d.querySelectorAll('*').forEach((e) => [...e.attributes].forEach((a) => { if (/^data-|^class$|^contenteditable$|^title$/.test(a.name)) e.removeAttribute(a.name); }));
    body = d.body.innerHTML;
  }
  return `<!DOCTYPE html>\n<html lang="el"><head><meta charset="utf-8"><meta name="generator" content="DOC"><title>${xmlEsc(title)}</title><style>${PAGE_CSS}</style></head><body>${body}</body></html>`;
}

/** Ιστοσελίδα μονού αρχείου (MHTML): η σελίδα και οι εικόνες σε ένα αρχείο. */
export function htmlToMht(html) {
  const boundary = '----=_NextPart_DOC_' + Math.random().toString(36).slice(2);
  const parts = []; let n = 0;
  const page = html.replace(/src="(data:([^;"]+);base64,([^"]+))"/g, (_, _u, type, b64) => {
    const loc = `file:///C:/doc_files/image${++n}.${(type.split('/')[1] || 'bin').replace('svg+xml', 'svg').replace('jpeg', 'jpg')}`;
    parts.push({ loc, type, b64 });
    return `src="${loc}"`;
  });
  const wrap = (s) => s.replace(/(.{76})/g, '$1\r\n');
  const utf8b64 = (s) => { const b = enc.encode(s); let bin = ''; for (let i = 0; i < b.length; i += 0x8000) bin += String.fromCharCode(...b.subarray(i, i + 0x8000)); return btoa(bin); };
  let out = `MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="${boundary}"; type="text/html"\r\nX-MimeOLE: Produced By DOC\r\n\r\nThis is a multi-part message in MIME format.\r\n\r\n`;
  out += `--${boundary}\r\nContent-Type: text/html; charset="utf-8"\r\nContent-Transfer-Encoding: base64\r\nContent-Location: file:///C:/doc.htm\r\n\r\n${wrap(utf8b64(page))}\r\n\r\n`;
  for (const p of parts) out += `--${boundary}\r\nContent-Type: ${p.type}\r\nContent-Transfer-Encoding: base64\r\nContent-Location: ${p.loc}\r\n\r\n${wrap(p.b64)}\r\n\r\n`;
  return enc.encode(out + `--${boundary}--\r\n`);
}
