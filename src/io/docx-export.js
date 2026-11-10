// Μετατροπή του εγγράφου του επεξεργαστή σε .docx (ECMA-376) με τη βιβλιοθήκη "docx" (MIT).
import {
  Document, Packer, Paragraph, TextRun, ImageRun, ExternalHyperlink, Table, TableRow, TableCell,
  WidthType, AlignmentType, HeadingLevel, LevelFormat, PageBreak, ShadingType, BorderStyle, PageOrientation, LineRuleType,
  InsertedTextRun, DeletedTextRun, CommentRangeStart, CommentRangeEnd, CommentReference, FootnoteReferenceRun,
  Header, Footer, PageNumber, SectionType, TabStopType, UnderlineType, ColumnBreak, Bookmark, InternalHyperlink, LeaderType, SimpleField, TextWrappingType, Column, EndnoteReferenceRun,
} from 'docx';
import { LEGACY_KIND } from '../editor/fieldengine.js';
import { computeGrid } from '../editor/sheet.js';
import { latexToOmml } from './latex-omml.js';
import { ChartRun } from 'docx/charts';
import { citationText, bibEntry, collectSources, CAPTION_LABEL, citeCfg } from '../editor/references.js';

const HEADINGS = [null, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];
const ALIGN = { left: AlignmentType.LEFT, center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED };

function toHex(c) {
  if (!c) return undefined;
  c = c.trim();
  if (c.startsWith('#')) {
    let h = c.slice(1);
    if (h.length === 3) h = h.split('').map((x) => x + x).join('');
    return h.slice(0, 6).toUpperCase();
  }
  const m = c.match(/rgba?\(([^)]+)\)/);
  if (m) return m[1].split(',').slice(0, 3).map((v) => (+v).toString(16).padStart(2, '0')).join('').toUpperCase();
  const named = { red: 'FF0000', blue: '0000FF', green: '008000', yellow: 'FFFF00', black: '000000', white: 'FFFFFF', gray: '808080', orange: 'FFA500', purple: '800080' };
  return named[c.toLowerCase()];
}

function toHalfPoints(size) {
  if (!size) return undefined;
  const v = parseFloat(size);
  if (!v) return undefined;
  const pt = /px$/.test(size) ? v * 0.75 : v;
  return Math.round(pt * 2);
}

function firstFont(f) { return f ? f.split(',')[0].replace(/["']/g, '').trim() : undefined; }

async function imageData(src) {
  const res = await fetch(src);
  const buf = new Uint8Array(await res.arrayBuffer());
  const mime = res.headers.get('content-type') || (src.match(/^data:([^;,]+)/) || [])[1] || '';
  let type = { 'image/png': 'png', 'image/jpeg': 'jpg', 'image/jpg': 'jpg', 'image/gif': 'gif', 'image/bmp': 'bmp' }[mime];
  if (!type) {
    // μετατροπή άλλων μορφών (webp, svg…) σε PNG, σε διπλή ανάλυση για καθαρή εκτύπωση
    const url = URL.createObjectURL(new Blob([buf], { type: mime }));
    const bmp = await new Promise((res, rej) => { const im = new Image(); im.onload = () => res(im); im.onerror = rej; im.src = url; });
    const scale = mime.includes('svg') ? 2 : 1;
    const cv = document.createElement('canvas');
    cv.width = (bmp.naturalWidth || 300) * scale; cv.height = (bmp.naturalHeight || 150) * scale;
    cv.getContext('2d').drawImage(bmp, 0, 0, cv.width, cv.height);
    URL.revokeObjectURL(url);
    return { data: new Uint8Array(await (await new Promise((r) => cv.toBlob(r, 'image/png'))).arrayBuffer()), type: 'png', w: cv.width / scale, h: cv.height / scale };
    const pngBlob = await new Promise((r) => cv.toBlob(r, 'image/png'));
  }
  const bmp = await createImageBitmap(new Blob([buf], { type: mime })).catch(() => null);
  return { data: buf, type, w: bmp?.width || 400, h: bmp?.height || 300 };
}

const NUMFMT = { decimal: LevelFormat.DECIMAL, 'decimal-leading-zero': LevelFormat.DECIMAL_ZERO, 'lower-alpha': LevelFormat.LOWER_LETTER, 'upper-alpha': LevelFormat.UPPER_LETTER, 'lower-greek': LevelFormat.LOWER_LETTER, 'lower-roman': LevelFormat.LOWER_ROMAN, 'upper-roman': LevelFormat.UPPER_ROMAN, 'greek-ordinal': LevelFormat.ORDINAL, 'greek-words': LevelFormat.CARDINAL_TEXT, 'english-words': LevelFormat.CARDINAL_TEXT };
const NOTE_FMT = { decimal: 'decimal', 'lower-alpha': 'lowerLetter', 'upper-alpha': 'upperLetter', 'lower-roman': 'lowerRoman', 'upper-roman': 'upperRoman', symbol: 'chicago' };
const docxStyleId = (id) => (id.startsWith('w_') ? id.slice(2) : id).replace(/[^A-Za-z0-9_-]/g, '') || 'Style';
/** Δικά μας στυλ (παραγράφου/συνδεδεμένα/χαρακτήρα) → ορισμοί styles.xml */
function customStyleDefs(styles = {}) {
  const out = [];
  for (const [id, s] of Object.entries(styles)) {
    if (!s || !s.name || !['paragraph', 'linked', 'character'].includes(s.type || 'paragraph')) continue;
    if (/^(p|nospacing|h[1-6]|title|subtitle|quote|intense|listpara|code|strong|emphasis|subtleEmph|intenseEmph|subtleRef|intenseRef|bookTitle)$/.test(id)) continue;
    const f = s.font || {}; const p = s.para || {};
    const run = {};
    if (f.family) run.font = f.family; if (f.size) run.size = Math.round(f.size * 2); if (f.bold != null) run.bold = !!f.bold; if (f.italic != null) run.italics = !!f.italic;
    if (f.underline) run.underline = {}; if (f.color) run.color = toHex(f.color); if (f.caps) run.allCaps = true; if (f.smallCaps) run.smallCaps = true;
    if (f.spacing) run.characterSpacing = Math.round(f.spacing * 20);
    const paragraph = {};
    if (p.align && ALIGN[p.align]) paragraph.alignment = ALIGN[p.align];
    const sp = {}; if (p.before != null) sp.before = Math.round(p.before * 20); if (p.after != null) sp.after = Math.round(p.after * 20); if (p.lh) { sp.line = Math.round(p.lh * 240); sp.lineRule = LineRuleType.AUTO; }
    if (Object.keys(sp).length) paragraph.spacing = sp;
    if (p.left || p.right || p.first) paragraph.indent = { left: p.left ? Math.round(p.left * 20) : undefined, right: p.right ? Math.round(p.right * 20) : undefined, firstLine: p.first > 0 ? Math.round(p.first * 20) : undefined, hanging: p.first < 0 ? Math.round(-p.first * 20) : undefined };
    if (p.keepNext || s.keepNext) paragraph.keepNext = true;
    const def = { id: docxStyleId(id), name: s.name, quickFormat: s.quick !== false, run, type: s.type === 'character' ? 'character' : 'paragraph' };
    if (s.type !== 'character') { def.paragraph = paragraph; def.basedOn = s.basedOn && !/^p$/.test(s.basedOn) && styles[s.basedOn] ? docxStyleId(s.basedOn) : 'Normal'; if (s.next && s.next !== id && styles[s.next]) def.next = docxStyleId(s.next); }
    out.push(def);
  }
  return out;
}

/** Στοιχεία ελέγχου περιεχομένου της τελευταίας εξαγωγής (γράφονται ως w:sdt από το patchDocx). */
export let lastCcs = [];
export let lastRevs = [];
export let lastRepeats = [];
/** Αντικείμενα OLE της τελευταίας εξαγωγής (γράφονται ως w:object από το patchDocx). */
export let lastOles = [];
export let lastAxs = [];
export async function htmlDocToDocx(json, page) {
  lastCcs = []; lastRevs = []; lastRepeats = []; lastOles = []; lastAxs = [];
  const customDefs = customStyleDefs(page?.styles);
  const customLists = new Map();
  const customList = (spec) => { const k = JSON.stringify(spec); if (!customLists.has(k)) customLists.set(k, { ref: 'lst' + customLists.size, spec }); return customLists.get(k).ref; };
  const customStyleIds = new Set(Object.keys(page?.styles || {}).filter((id) => customDefs.some((d) => d.id === docxStyleId(id))));
  const contentWidthPx = page.contentWidthPx; // πλάτος κειμένου σε px (96dpi)
  const theme = page.theme || { h1: '#2F2A8A', h2: '#2F2A8A', h3: '#3D3A5C', accent: '#1F6FEB' };
  const accentHex = toHex(theme.accent) || '1F6FEB';
  const design = page.design || {};
  const capCount = {};
  const figures = [];
  (function walk(n) { if (n.type === 'paragraph' && n.attrs?.caption === 'figure') figures.push((n.content || []).map((c) => c.text || '').join('')); (n.content || []).forEach(walk); })(json);
  const sources = [];
  (function walk(n) { if (n.type === 'citation') { const k = JSON.stringify(n.attrs); if (!sources.some((x) => JSON.stringify(x) === k)) sources.push(n.attrs); } (n.content || []).forEach(walk); })(json);
  if (design.citeStyle !== 'ieee') sources.sort((a, b) => (a.author || a.placeholder || '').localeCompare(b.author || b.placeholder || '', 'el'));
  citeCfg.style = design.citeStyle || 'apa';
  const indexTerms = [];
  (function walk(n) { if (n.type === 'indexEntry') indexTerms.push(n.attrs); (n.content || []).forEach(walk); })(json);
  let listInstance = 0;
  let revId = 1;
  const commentIds = new Map(); // id → αριθμός
  const commentDefs = [];
  const footnoteDefs = {}; const endnoteDefs = {}; let enCounter = 0;
  let fnCounter = 0;
  let openComments = [];

  function commentNum(attrs) {
    if (!commentIds.has(attrs.id)) {
      const num = commentIds.size;
      commentIds.set(attrs.id, num);
      const reps = (attrs.replies || []).map((r) => `↳ ${r.author || 'Χρήστης'}${r.date ? ` (${String(r.date).slice(0, 10)})` : ''}: ${r.text}`);
      commentDefs.push({ id: num, author: attrs.author || 'Χρήστης', date: attrs.date ? new Date(attrs.date) : new Date(), children: [...(attrs.resolved ? ['[Επιλύθηκε]'] : []), ...(attrs.text || '').split('\n'), ...reps].map((t) => new Paragraph({ children: [new TextRun(t)] })) });
    }
    return commentIds.get(attrs.id);
  }

  function runsFrom(nodes = [], extra = {}) {
    const out = [];
    for (const n of nodes) {
      if (n.type === 'hardBreak') { out.push(new TextRun({ break: 1 })); continue; }
      if (n.type === 'footnote') {
        if (n.attrs.kind === 'en') { const id = ++enCounter; endnoteDefs[id] = { children: [new Paragraph({ children: [new TextRun(n.attrs.text || '')] })] }; out.push(new EndnoteReferenceRun(id)); continue; }
        const id = ++fnCounter;
        footnoteDefs[id] = { children: [new Paragraph({ children: [new TextRun(n.attrs.text || '')] })] };
        out.push(new FootnoteReferenceRun(id));
        continue;
      }
      if (n.type === 'equation') { out.push(latexToOmml(n.attrs.latex)); continue; }
      if (n.type === 'activex') { const i = lastAxs.length; lastAxs.push(n.attrs.ctl || {}); out.push(new TextRun({ text: `\u2060AX${i}\u2060` })); continue; }
      if (n.type === 'citation') {
        const txt = citationText(n.attrs, sources.findIndex((x) => x.author === n.attrs.author && x.title === n.attrs.title && x.year === n.attrs.year) + 1);
        const tag = n.attrs.srcId; const sw = [n.attrs.pages ? `\\p ${n.attrs.pages}` : '', n.attrs.noAuthor ? '\\n' : '', n.attrs.noYear ? '\\y' : '', n.attrs.noTitle ? '\\t' : '', ...(n.attrs.more || []).map((m) => `\\m ${typeof m === 'string' ? m : m.srcId}`)].filter(Boolean).join(' ');
        out.push(tag ? new SimpleField(`CITATION ${tag} \\l 1032 ${sw}`.trim(), txt) : new TextRun({ text: txt, ...extra }));
        continue;
      }
      if (n.type === 'contentControl') { const i = lastCcs.length; lastCcs.push(n.attrs.cc || {}); out.push(new TextRun({ text: `\u2060CC${i}\u2060`, ...extra })); continue; }
      if (n.type === 'indexEntry') {
        const a = n.attrs || {}; const q = (t) => String(t || '').replace(/"/g, '\'\'');
        if (a.kind === 'authority') { out.push(new SimpleField(`TA${a.term ? ` \\l "${q(a.term)}"` : ''}${a.short ? ` \\s "${q(a.short)}"` : ''} \\c ${a.cat || 1}`, '')); continue; }
        if (a.kind === 'index' || !a.kind) out.push(new SimpleField(`XE "${q(a.term)}${a.sub ? ':' + q(a.sub) : ''}"${a.see ? ` \\t "Βλέπε ${q(a.see)}"` : ''}${a.bm ? ` \\r ${a.bm}` : ''}${a.bold ? ' \\b' : ''}${a.italic ? ' \\i' : ''}${a.ixType ? ` \\f "${q(a.ixType)}"` : ''}`, ''));
        continue;
      }
      if (n.type === 'mergeField') { out.push(new TextRun({ text: `«${n.attrs.name}»`, ...extra })); continue; }
      if (n.type === 'fileObject') { out.push(new TextRun({ text: `📎 ${n.attrs.caption || n.attrs.name}`, ...extra })); continue; }
      if (n.type === 'docField') {
        const txt = String(n.attrs.result ?? (page.fieldValues || {})[n.attrs.kind] ?? '');
        const code = n.attrs.code || LEGACY_KIND[n.attrs.kind];
        if (code && !n.attrs.locked) out.push(new SimpleField(code, txt)); else out.push(new TextRun({ text: txt, ...extra }));
        continue;
      }
      if (n.type === 'bookmark') { out.push(new Bookmark({ id: 'bm-' + n.attrs.name, children: [] })); continue; }
      if (n.type !== 'text') continue;
      // σχόλια: αρχή / τέλος περιοχής
      const here = (n.marks || []).filter((m) => m.type === 'comment').map((m) => m.attrs);
      for (const c of openComments.filter((c) => !here.some((h) => h.id === c.id))) {
        const num = commentNum(c);
        out.push(new CommentRangeEnd(num), new TextRun({ children: [new CommentReference(num)] }));
      }
      for (const c of here.filter((h) => !openComments.some((o) => o.id === h.id))) out.push(new CommentRangeStart(commentNum(c)));
      openComments = here;
      const o = { text: n.text, ...extra };
      let link = null; let rev = null;
      for (const m of n.marks || []) {
        switch (m.type) {
          case 'bold': o.bold = true; break;
          case 'italic': o.italics = true; break;
          case 'underline': o.underline = {}; break;
          case 'strike': o.strike = true; break;
          case 'superscript': o.superScript = true; break;
          case 'subscript': o.subScript = true; break;
          case 'code': o.font = 'Consolas'; break;
          case 'highlight': {
            const hx = toHex(m.attrs?.color) || 'FFFF00';
            o.shading = { type: ShadingType.CLEAR, color: 'auto', fill: hx };
            break;
          }
          case 'textStyle': {
            const a = m.attrs || {};
            if (a.color) o.color = toHex(a.color);
            if (a.fontSize) o.size = toHalfPoints(a.fontSize);
            if (a.fontFamily) o.font = firstFont(a.fontFamily);
            if (a.backgroundColor) o.shading = { type: ShadingType.CLEAR, color: 'auto', fill: toHex(a.backgroundColor) };
            if (a.underlineStyle) o.underline = { type: { double: UnderlineType.DOUBLE, thick: UnderlineType.THICK, dotted: UnderlineType.DOTTED, dashed: UnderlineType.DASH, wavy: UnderlineType.WAVE, dotDash: UnderlineType.DOTDASH, dotDotDash: UnderlineType.DOTDOTDASH, longDash: UnderlineType.DASHLONG, words: UnderlineType.WORDS }[a.underlineStyle] || UnderlineType.SINGLE, ...(a.underlineColor ? { color: toHex(a.underlineColor) } : {}) };
            else if (a.underlineColor && o.underline) o.underline = { ...o.underline, color: toHex(a.underlineColor) };
            if (a.charScale && a.charScale !== 100) o.scale = a.charScale;
            if (a.kerning) o.kern = 16;
            if (a.position) o.position = `${a.position}pt`;
            if (a.gradient && !a.color) o.color = toHex(String(a.gradient).split(',')[0].trim());
            if (a.doubleStrike) { o.doubleStrike = true; o.strike = false; }
            if (a.fontVariant === 'small-caps') o.smallCaps = true;
            if (a.textTransform === 'uppercase') o.allCaps = true;
            if (a.letterSpacing) o.characterSpacing = Math.round(parseFloat(a.letterSpacing) * 20);
            if (a.hidden) o.vanish = true;
            if (a.textEffect === 'shadow' || a.textEffect === 'glow' || a.textEffect === 'neon') o.shadow = true;
            if (a.textEffect === 'emboss') o.emboss = true;
            if (a.textEffect === 'outline') o.outline = true;
            if (a.textEffect === 'gradient' && !a.color) o.color = '7C3AED';
            if (a.cstyle && customStyleIds.has(a.cstyle)) o.style = docxStyleId(a.cstyle);
            if (a.charBorder) o.border = { style: BorderStyle.SINGLE, size: 4, color: '000000', space: 0 };
            if (a.charShading) o.shading = { type: ShadingType.CLEAR, color: 'auto', fill: 'D9D9D9' };
            break;
          }
          case 'link': link = m.attrs?.href; break;
          case 'insertion': case 'deletion': rev = m; break;
        }
      }
      let run;
      if (rev) {
        const ra = { id: revId++, author: rev.attrs.author || 'Χρήστης', date: rev.attrs.date || new Date().toISOString().replace(/\.\d+Z$/, 'Z') };
        if (rev.type === 'insertion') run = new InsertedTextRun({ ...o, ...ra });
        else { const { text, ...rest } = o; run = new DeletedTextRun({ ...rest, ...ra, children: [text] }); }
      } else run = new TextRun(link ? { ...o, style: 'Hyperlink' } : o);
      out.push(link ? (link.startsWith('#') ? new InternalHyperlink({ anchor: link.slice(1), children: [run] }) : new ExternalHyperlink({ link, children: [run] })) : run);
    }
    return out;
  }

  function closeComments() {
    const out = [];
    for (const c of openComments) { const num = commentNum(c); out.push(new CommentRangeEnd(num), new TextRun({ children: [new CommentReference(num)] })); }
    openComments = [];
    return out;
  }

  function paraOpts(node, extra = {}) {
    const a = node.attrs || {};
    const o = { ...extra };
    if (a.textAlign && ALIGN[a.textAlign]) o.alignment = ALIGN[a.textAlign];
    const sp = {};
    if (a.lineHeight) { const lh = parseFloat(a.lineHeight); if (lh && /pt$/.test(String(a.lineHeight))) { sp.line = Math.round(lh * 20); sp.lineRule = a.lineRule === 'atLeast' ? LineRuleType.AT_LEAST : LineRuleType.EXACT; } else if (lh) { sp.line = Math.round(lh * 240); sp.lineRule = LineRuleType.AUTO; } }
    if (a.outlineLvl) o.outlineLevel = a.outlineLvl - 1;
    if (a.contextual) o.contextualSpacing = true;
    if (a.spaceBefore != null) sp.before = Math.round(a.spaceBefore * 20);
    if (a.spaceAfter != null) sp.after = Math.round(a.spaceAfter * 20);
    if (Object.keys(sp).length) o.spacing = { ...(o.spacing || {}), ...sp };
    if ((a.indent || a.indentRight || a.firstLine) && !o.numbering) {
      o.indent = { ...(o.indent || {}) };
      if (a.indent) o.indent.left = Math.round(a.indent * 720);
      if (a.indentRight) o.indent.right = Math.round(a.indentRight * 20);
      if (a.firstLine > 0) o.indent.firstLine = Math.round(a.firstLine * 20);
      if (a.firstLine < 0) o.indent.hanging = Math.round(-a.firstLine * 20);
    }
    if (a.shading) o.shading = { type: ShadingType.CLEAR, color: 'auto', fill: toHex(a.shading) };
    if (a.border) {
      const b = { style: BorderStyle.SINGLE, size: 8, color: '555555', space: 4 };
      o.border = a.border === 'box' ? { top: b, bottom: b, left: b, right: b } : { [a.border]: a.border === 'left' ? { ...b, size: 18, color: accentHex } : b };
    }
    if (a.pstyle === 'nospacing') o.spacing = { ...(o.spacing || {}), after: 0, line: 240, lineRule: LineRuleType.AUTO };
    if (a.pstyle === 'quote' || a.pstyle === 'intense') { o.alignment = AlignmentType.CENTER; o.indent = { left: 864, right: 864 }; }
    if (a.pstyle === 'listpara') o.indent = { left: 720 };
    if (a.pstyle && customStyleIds.has(a.pstyle)) o.style = docxStyleId(a.pstyle);
    if (a.keepNext) o.keepNext = true;
    if (a.keepLines) o.keepLines = true;
    if (a.noWidow) o.widowControl = false;
    if (a.pageBreakBefore) o.pageBreakBefore = true;
    if (a.dir === 'rtl') o.bidirectional = true;
    if (a.distributed) o.alignment = AlignmentType.DISTRIBUTE;
    if (a.tabs?.length) o.tabStops = a.tabs.map((t) => ({ position: Math.round(t.pos * 20), type: { left: TabStopType.LEFT, center: TabStopType.CENTER, right: TabStopType.RIGHT, decimal: TabStopType.DECIMAL, bar: TabStopType.BAR }[t.type] || TabStopType.LEFT, leader: { dots: LeaderType.DOT, dashes: LeaderType.HYPHEN, line: LeaderType.UNDERSCORE }[t.leader] }));
    return o;
  }

  function revMark(rev, kind) { if (!rev?.kind) return []; const i = lastRevs.length; lastRevs.push(rev); return [new TextRun({ text: `\u2060${kind}${i}\u2060` })]; }
  async function block(node, ctx = {}) {
    switch (node.type) {
      case 'paragraph': {
        const o = paraOpts(node, ctx.para);
        const a = node.attrs || {};
        if (a.titleStyle) o.heading = HeadingLevel.TITLE;
        let run = ctx.run;
        if (a.pstyle === 'subtitle') run = { ...run, size: 28, color: '6B7280' };
        if (a.pstyle === 'quote') run = { ...run, italics: true, color: '4B5563' };
        if (a.pstyle === 'intense') { run = { ...run, italics: true, color: accentHex }; o.border = { top: { style: BorderStyle.SINGLE, size: 6, color: accentHex, space: 6 }, bottom: { style: BorderStyle.SINGLE, size: 6, color: accentHex, space: 6 } }; }
        const kids = runsFrom(node.content, run);
        if (a.caption) {
          capCount[a.caption] = (capCount[a.caption] || 0) + 1;
          return [new Paragraph({ ...o, spacing: { after: 160 }, children: [new TextRun({ text: `${CAPTION_LABEL[a.caption] || ''} ${capCount[a.caption]}: `, bold: true, italics: true, size: 18, color: accentHex }), ...runsFrom(node.content, { italics: true, size: 18, color: accentHex })] })];
        }
        if (a.dropCap && kids.length) o.spacing = { ...(o.spacing || {}) };
        return [new Paragraph({ ...o, children: [...revMark(a.tcPara, 'TP'), ...kids] })];
      }
      case 'heading':
        return [new Paragraph({ ...paraOpts(node, ctx.para), heading: HEADINGS[node.attrs.level] || HeadingLevel.HEADING_1, children: [...revMark(node.attrs?.tcPara, 'TP'), ...runsFrom(node.content, ctx.run)] })];
      case 'blockquote': {
        const out = [];
        for (const c of node.content || []) out.push(...(await block(c, { para: { indent: { left: 720 }, border: { left: { style: BorderStyle.SINGLE, size: 12, color: '8B7CFF', space: 8 } } }, run: { italics: true, color: '555555' } })));
        return out;
      }
      case 'codeBlock':
        return (node.content?.[0]?.text || '').split('\n').map((line) => new Paragraph({
          spacing: { after: 0 }, shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'F3F2F8' },
          children: [new TextRun({ text: line, font: 'Consolas', size: 20 })],
        }));
      case 'subdocument': {
        const i = lastRepeats.length; lastRepeats.push({ title: node.attrs?.name || 'Δευτερεύον έγγραφο', tag: 'DOC-subdoc:' + (node.attrs?.path || node.attrs?.name || ''), plain: true });
        const out = [new Paragraph({ children: [new TextRun({ text: `\u2060RS${i}\u2060` })] })];
        for (const c of node.content || []) out.push(...(await block(c, ctx)));
        out.push(new Paragraph({ children: [new TextRun({ text: '\u2060RP\u2060' })] }));
        return out;
      }
      case 'repeatSection': {
        const i = lastRepeats.length; lastRepeats.push({ title: node.attrs?.title || '', tag: node.attrs?.tag || '' });
        const out = [new Paragraph({ children: [new TextRun({ text: `\u2060RS${i}\u2060` })] })];
        for (const [k, it] of (node.content || []).entries()) { if (k) out.push(new Paragraph({ children: [new TextRun({ text: '\u2060RI\u2060' })] })); for (const c of it.content || []) out.push(...(await block(c, ctx))); }
        out.push(new Paragraph({ children: [new TextRun({ text: '\u2060RE\u2060' })] }));
        return out;
      }
      case 'horizontalRule':
        return [new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '999999', space: 1 } }, children: [] })];
      case 'pageBreak':
        return [new Paragraph({ children: [new PageBreak()] })];
      case 'onlineVideo':
        return [new Paragraph({ children: [new ExternalHyperlink({ link: node.attrs.url, children: [new TextRun({ text: '▶ ' + (node.attrs.title || node.attrs.url), style: 'Hyperlink' })] })] })];
      case 'columnBreak':
        return [new Paragraph({ children: [new ColumnBreak()] })];
      case 'textBox': {
        const out = [];
        const b = { style: BorderStyle.SINGLE, size: 8, color: node.attrs.style === 'plain' ? '6B7280' : accentHex, space: 6 };
        const border = node.attrs.style === 'quote' ? { top: { ...b, size: 18 }, bottom: { ...b, size: 18 } } : node.attrs.style === 'accent' ? { left: { ...b, size: 24 } } : { top: b, bottom: b, left: b, right: b };
        const shading = node.attrs.style === 'accent' ? { type: ShadingType.CLEAR, color: 'auto', fill: 'EEF0FF' } : undefined;
        for (const c of node.content || []) out.push(...(await block(c, { para: { border, shading, indent: { left: 144, right: 144 } }, run: node.attrs.style === 'quote' ? { italics: true } : {} })));
        return out;
      }
      case 'bibliography': {
        const out = [new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(node.attrs?.title || 'Βιβλιογραφία')] })];
        sources.forEach((src, i) => out.push(new Paragraph({ indent: { left: 720, hanging: 720 }, children: [new TextRun(bibEntry(src, i + 1))] })));
        return out;
      }
      case 'indexList': case 'authoritiesList': {
        const kind = node.type === 'indexList' ? 'index' : 'authority';
        const flt = node.attrs?.filter || null;
        const terms = [...new Set(indexTerms.filter((t) => t.kind === kind && (kind !== 'index' || (t.ixType || null) === flt)).map((t) => t.term + (t.sub ? ', ' + t.sub : '')))].sort((a, b) => a.localeCompare(b, 'el'));
        const head = new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(node.attrs?.title || (kind === 'index' ? 'Ευρετήριο' : 'Πίνακας πηγών'))] });
        if (kind === 'index') { const cfg = node.attrs?.cfg || page.indexCfg || {}; return [head, new Paragraph({ children: [new SimpleField(`INDEX \\c "${cfg.cols || 2}"${cfg.headings !== false ? ' \\h "A"' : ''}${flt ? ` \\f "${flt}"` : ''}${cfg.right ? ' \\e "\t"' : ''}`, terms.join('; ') || ' ')] })]; }
        // πίνακας πηγών: ένα πεδίο TOA ανά κατηγορία (το Word το ενημερώνει)
        const tas = indexTerms.filter((t) => t.kind === 'authority'); const cats = page.toaCats?.length ? page.toaCats : ['Νομολογία', 'Νόμοι', 'Άλλες πηγές', 'Κανονισμοί', 'Συμβάσεις', 'Σύνταγμα'];
        const used = node.attrs?.cat ? [String(node.attrs.cat)] : [...new Set(tas.map((t) => String(t.cat || 1)))].sort((a, b) => a - b);
        const out = [head];
        for (const c of used) {
          const names = [...new Set(tas.filter((t) => String(t.cat || 1) === c && t.term).map((t) => t.term))].sort((x, y) => x.localeCompare(y, 'el'));
          out.push(new Paragraph({ children: [new TextRun({ text: cats[+c - 1] || 'Κατηγορία ' + c, bold: true })] }));
          out.push(new Paragraph({ children: [new SimpleField(`TOA \\c "${c}"${node.attrs?.passim !== false ? ' \\p' : ''} \\e "\t"`, names.join('; ') || ' ')] }));
        }
        return out;
      }
      case 'tableOfFigures': {
        const out = [new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Πίνακας εικόνων')] })];
        figures.forEach((t, i) => out.push(new Paragraph({ children: [new TextRun(`Εικόνα ${i + 1}: ${t}`)] })));
        return out;
      }
      case 'toc': {
        const out = [new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Πίνακας περιεχομένων')] })];
        for (const h of headingsList) out.push(new Paragraph({ indent: { left: (h.level - 1) * 360 }, spacing: { after: 60 }, children: [new TextRun(h.text)] }));
        return out;
      }
      case 'taskList': {
        const out = [];
        for (const li of node.content || []) for (const c of li.content || []) out.push(new Paragraph({ ...paraOpts(c), indent: { left: 360 }, children: [new TextRun({ text: li.attrs?.checked ? '☑ ' : '☐ ' }), ...runsFrom(c.content)] }));
        return out;
      }
      case 'bulletList': case 'orderedList': {
        const la = node.attrs || {};
        let ref = node.type === 'bulletList' ? ('bullets' + (la.listStyle ? '-' + la.listStyle : '')) : ('numbers' + (la.numStyle ? '-' + la.numStyle : ''));
        if (node.type === 'bulletList' && la.bullet) ref = customList({ kind: 'b', bullet: la.bullet, color: la.bulletColor });
        if (node.type === 'orderedList' && (la.numFmt || la.numPre || la.numPost != null || la.multilevel || (la.start && la.start !== 1))) ref = customList({ kind: 'n', fmt: la.numFmt, pre: la.numPre || '', post: la.numPost ?? '.', ml: la.multilevel, start: la.start || 1 });
        const level = ctx.level ?? 0;
        const instance = node.type === 'orderedList' && level === 0 ? ++listInstance : (ctx.instance ?? 0);
        const out = [];
        for (const li of node.content || []) {
          let first = true;
          for (const c of li.content || []) {
            if (c.type === 'bulletList' || c.type === 'orderedList') {
              out.push(...(await block(c, { level: level + 1, instance })));
            } else if (first && (c.type === 'paragraph' || c.type === 'heading')) {
              out.push(new Paragraph({ ...paraOpts(c), spacing: { after: 40, ...(paraOpts(c).spacing || {}) }, numbering: { reference: ref, level: Math.min(level, 8), instance }, children: runsFrom(c.content) }));
              first = false;
            } else {
              out.push(...(await block(c, { para: { indent: { left: 720 * (level + 1) } } })));
            }
          }
        }
        return out;
      }
      case 'image': {
        if (node.attrs?.chart) { const cr = wordChart(node.attrs.chart, +node.attrs.width || node.attrs.chart.w || 560, contentWidthPx, node.attrs); if (cr) return [new Paragraph({ alignment: node.attrs.align === 'center' ? AlignmentType.CENTER : node.attrs.align === 'right' ? AlignmentType.RIGHT : undefined, children: [cr] })]; }
        if (node.attrs?.ole?.b64 && !node.attrs.ole.activex) {
          try {
            const img = await imageData(node.attrs.src); const w = +node.attrs.width || img.w; const h = +node.attrs.height || Math.round((img.h / img.w) * w);
            const i = lastOles.length; lastOles.push({ ole: node.attrs.ole, prev: img.data, prevType: img.type, w, h });
            return [new Paragraph({ alignment: node.attrs.align === 'center' ? AlignmentType.CENTER : node.attrs.align === 'right' ? AlignmentType.RIGHT : undefined, children: [new TextRun({ text: `\u2060OL${i}\u2060` })] })];
          } catch (e) { console.warn('ole export', e); }
        }
        try {
          const img = await imageData(node.attrs.src);
          let w = +node.attrs.width || img.w; let h = +node.attrs.height || Math.round((img.h / img.w) * w);
          if (w > contentWidthPx) { h = Math.round(h * (contentWidthPx / w)); w = contentWidthPx; }
          const a = node.attrs; const EMU = 9525;
          const transformation = { width: w, height: h, ...(a.rotate ? { rotation: a.rotate } : {}), ...(a.flipH || a.flipV ? { flip: { horizontal: !!a.flipH, vertical: !!a.flipV } } : {}) };
          let floating;
          if (a.wrap && a.wrap !== 'topbottom') {
            const free = a.wrap === 'behind' || a.wrap === 'front'; const dist = (a.dist ?? 12) * EMU;
            floating = {
              horizontalPosition: free ? { relative: 'margin', offset: Math.round((a.posX || 0) * EMU) } : { relative: 'margin', align: a.align === 'right' ? 'right' : 'left' },
              verticalPosition: { relative: 'paragraph', offset: Math.round((free ? a.posY || 0 : 0) * EMU) },
              behindDocument: a.wrap === 'behind', allowOverlap: true, lockAnchor: !!a.lockAnchor, zIndex: Math.max(0, (a.z || 0) + 10),
              wrap: free ? { type: TextWrappingType.NONE } : { type: a.wrap === 'tight' || a.wrap === 'through' ? TextWrappingType.TIGHT : TextWrappingType.SQUARE, side: 'bothSides' },
              margins: { left: dist, right: dist, top: Math.round(dist / 2), bottom: Math.round(dist / 2) },
            };
          } else if (a.wrap === 'topbottom') floating = { horizontalPosition: { relative: 'margin', align: a.align === 'right' ? 'right' : a.align === 'center' ? 'center' : 'left' }, verticalPosition: { relative: 'paragraph', offset: 0 }, wrap: { type: TextWrappingType.TOP_AND_BOTTOM } };
          return [new Paragraph({ alignment: a.align === 'center' ? AlignmentType.CENTER : a.align === 'right' ? AlignmentType.RIGHT : undefined, children: [new ImageRun({ type: img.type, data: img.data, transformation, ...(floating ? { floating } : {}), altText: a.alt || a.objName ? { name: a.objName || 'Εικόνα', description: a.alt || '', title: a.alt || a.objName || '' } : undefined })] })];
        } catch (e) {
          console.warn('image export failed', e);
          return [];
        }
      }
      case 'table': {
        const rows = node.content || [];
        const cols = Math.max(1, ...rows.map((r) => (r.content || []).reduce((s, c) => s + (c.attrs?.colspan || 1), 0)));
        const totalTw = Math.round(contentWidthPx * 15); // px → twips
        const colW = Math.floor(totalTw / cols);
        const trs = [];
        const tstyle = node.attrs?.tstyle || 'grid';
        const nb = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
        const noBorders = { top: nb, bottom: nb, left: nb, right: nb };
        const txt = (n) => (n.text || '') + (n.content || []).map(txt).join('');
        const sheet = node.attrs?.sheet ? computeGrid(rows.map((r) => (r.content || []).map((c) => (c.content || []).map(txt).join('\n')))) : null;
        for (const [ri, r] of rows.entries()) {
          const cells = [];
          const tso = node.attrs?.tso || {};
          const headRun0 = ri === 0 && ['header', 'banded', 'dark'].includes(tstyle) ? { run: { color: 'FFFFFF', bold: true } } : ri === 0 && tstyle === 'minimal' ? { run: { bold: true } } : {};
          for (const [ci, c] of (r.content || []).entries()) {
            const emph = (tso.total && ri === rows.length - 1) || (tso.first && ci === 0) || (tso.last && ci === (r.content || []).length - 1);
            const headRun = emph && !headRun0.run ? { run: { bold: true } } : headRun0;
            const tsoFill = (tso.bandRows && ri > 0 && ri % 2 === 1) || (tso.bandCols && ci % 2 === 1) ? 'EEF2F7' : null;
            const kidsBlocks = [];
            if (sheet?.formulas.has(ri + ',' + ci)) kidsBlocks.push(new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun(sheet.out[ri][ci])] }));
            else for (const k of c.content || []) kidsBlocks.push(...(await block(k, headRun)));
            if (ci === 0 && r.attrs?.tcRow) kidsBlocks.unshift(new Paragraph({ children: revMark(r.attrs.tcRow, 'TR') }));
            if (!kidsBlocks.length) kidsBlocks.push(new Paragraph({ children: [] }));
            const span = c.attrs?.colspan || 1;
            const ca = c.attrs || {};
            const cssB = (v) => { if (!v || v === 'none') return { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }; const m = String(v).match(/([\d.]+)px\s+(\w+)\s+(#[0-9a-f]{3,8})/i); return m ? { style: { dashed: BorderStyle.DASHED, dotted: BorderStyle.DOTTED, double: BorderStyle.DOUBLE }[m[2]] || BorderStyle.SINGLE, size: Math.max(2, Math.round(+m[1] * 6)), color: toHex(m[3]) } : undefined; };
            const tb = node.attrs?.tborder; const tbB = tb ? { style: { dashed: BorderStyle.DASHED, dotted: BorderStyle.DOTTED, double: BorderStyle.DOUBLE }[tb.style] || BorderStyle.SINGLE, size: Math.max(2, Math.round((tb.width || 1) * 6)), color: toHex(tb.color || '#000') } : null;
            const cb = ca.cborders ? Object.fromEntries(Object.entries({ top: ca.cborders.t, bottom: ca.cborders.b, left: ca.cborders.l, right: ca.cborders.r }).filter(([, v]) => v).map(([k, v]) => [k, cssB(v)])) : null;
            const cp = node.attrs?.cellPad;
            cells.push(new TableCell({
              ...(ca.valign ? { verticalAlign: ca.valign === 'middle' ? 'center' : ca.valign } : {}),
              ...(ca.textDir ? { textDirection: ca.textDir === 'vertical-lr' ? 'btLr' : 'tbRl' } : {}),
              ...(cp ? { margins: { top: Math.round((cp.t || 0) * 20), bottom: Math.round((cp.b || 0) * 20), left: Math.round((cp.l || 0) * 20), right: Math.round((cp.r || 0) * 20) } } : {}),
              children: kidsBlocks,
              columnSpan: span > 1 ? span : undefined,
              rowSpan: (c.attrs?.rowspan || 1) > 1 ? c.attrs.rowspan : undefined,
              width: { size: colW * span, type: WidthType.DXA },
              shading: c.attrs?.background ? { type: ShadingType.CLEAR, color: 'auto', fill: toHex(c.attrs.background) }
                : (ri === 0 && ['header', 'banded'].includes(tstyle)) ? { type: ShadingType.CLEAR, color: 'auto', fill: accentHex }
                  : (ri === 0 && tstyle === 'dark') ? { type: ShadingType.CLEAR, color: 'auto', fill: '1F2937' }
                    : (ri > 0 && ri % 2 === 0 && ['banded', 'dark'].includes(tstyle)) ? { type: ShadingType.CLEAR, color: 'auto', fill: tstyle === 'dark' ? 'F3F4F6' : 'DBEAFE' }
                      : c.type === 'tableHeader' ? { type: ShadingType.CLEAR, color: 'auto', fill: 'ECEBFF' } : tsoFill ? { type: ShadingType.CLEAR, color: 'auto', fill: tsoFill } : undefined,
              borders: (cb || tbB) ? { ...(tbB ? { top: tbB, bottom: tbB, left: tbB, right: tbB } : {}), ...(cb || {}) } : tstyle === 'plain' ? noBorders : tstyle === 'minimal' ? { top: nb, left: nb, right: nb, bottom: { style: BorderStyle.SINGLE, size: ri === 0 ? 12 : 4, color: ri === 0 ? '374151' : 'D1D5DB' } } : undefined,
            }));
          }
          const ra = r.attrs || {};
          trs.push(new TableRow({ children: cells, tableHeader: !!ra.repeat || (ri === 0 && (r.content || []).every((c) => c.type === 'tableHeader')), ...(ra.cantSplit ? { cantSplit: true } : {}), ...(ra.rheight ? { height: { value: Math.round(ra.rheight * 20), rule: ra.hrule === 'exact' ? 'exact' : 'atLeast' } } : {}) }));
        }
        const ta = node.attrs || {};
        const tw = ta.twidth ? Math.round(totalTw * ta.twidth / 100) : colW * cols;
        return [new Table({ rows: trs, width: ta.tlayout === 'auto' ? { size: 0, type: WidthType.AUTO } : { size: tw, type: WidthType.DXA }, columnWidths: Array(cols).fill(Math.floor(tw / cols)), ...(ta.talign ? { alignment: ta.talign === 'center' ? AlignmentType.CENTER : AlignmentType.RIGHT } : {}), ...(ta.tindent ? { indent: { size: Math.round(ta.tindent * 20), type: WidthType.DXA } } : {}), ...(ta.tlayout === 'auto' ? { layout: 'autofit' } : {}) })];
      }
      default:
        if (node.content) {
          const out = [];
          for (const c of node.content) out.push(...(await block(c, ctx)));
          return out;
        }
        return [];
    }
  }

  const headingsList = [];
  (function walk(n) { if (n.type === 'heading' && n.attrs.level <= 3) headingsList.push({ level: n.attrs.level, text: (n.content || []).map((c) => c.text || '').join('') }); (n.content || []).forEach(walk); })(json);

  // ενότητες: οι περιοχές με στήλες γίνονται ξεχωριστές ενότητες (συνεχόμενες)
  const groups = [];
  let pendingSect = null; // αλλαγή ενότητας: η επόμενη ομάδα ξεκινά νέα ενότητα με αυτόν τον τύπο/ρυθμίσεις
  for (const n of json.content || []) {
    if (n.type === 'pageBreak' && n.attrs?.section) { pendingSect = { type: n.attrs.section, sect: n.attrs.sect || {} }; groups.push({ cols: pendingSect.sect.cols || 1, nodes: [], ...pendingSect, explicit: true }); continue; }
    if (n.type === 'columns') groups.push({ cols: n.attrs.count || 2, colGap: n.attrs.colGap, colRule: n.attrs.colRule, colWidths: n.attrs.colWidths, nodes: n.content || [], sect: pendingSect?.sect });
    else if (groups.length && groups[groups.length - 1].cols === (groups[groups.length - 1].sect?.cols || 1) && (groups[groups.length - 1].explicit || groups[groups.length - 1].cols === 1)) groups[groups.length - 1].nodes.push(n);
    else groups.push({ cols: pendingSect?.sect?.cols || 1, nodes: [n], sect: pendingSect?.sect });
  }
  if (!groups.length) groups.push({ cols: 1, nodes: [] });
  const sectionChildren = [];
  for (const g of groups) {
    const ch = [];
    for (const n of g.nodes) ch.push(...(await block(n)));
    if (!ch.length || ch[ch.length - 1] instanceof Table) ch.push(new Paragraph({ children: [] }));
    sectionChildren.push({ cols: g.cols, colGap: g.colGap, colRule: g.colRule, colWidths: g.colWidths, children: ch, type: g.type, sect: g.sect || {} });
  }
  const tail = closeComments();
  if (tail.length) sectionChildren[sectionChildren.length - 1].children.push(new Paragraph({ children: tail }));

  // κεφαλίδα / υποσέλιδο
  const FIELD_TOK = { '{page}': PageNumber.CURRENT, '{total}': PageNumber.TOTAL_PAGES, '{sectionpages}': PageNumber.TOTAL_PAGES_IN_SECTION };
  const hfRuns = async (text) => {
    const src = String(text || ''); if (!src) return [];
    if (!/<[a-z][\s\S]*>/i.test(src)) {
      const parts = src.split(/(\{page\}|\{total\}|\{sectionpages\})/);
      const kids = parts.filter(Boolean).map((p) => FIELD_TOK[p] || p);
      return kids.length ? [new TextRun({ children: kids, color: '666666', size: 18 })] : [];
    }
    // HTML: έντονα/πλάγια/υπογράμμιση/χρώμα/μέγεθος, αλλαγές γραμμής, εικόνες
    const out = []; const dom = new DOMParser().parseFromString(`<div>${src}</div>`, 'text/html').body.firstChild;
    const walk = async (el, f) => {
      for (const c of el.childNodes) {
        if (c.nodeType === 3) { const parts = c.textContent.split(/(\{page\}|\{total\}|\{sectionpages\})/).filter(Boolean); if (parts.length) out.push(new TextRun({ children: parts.map((p) => FIELD_TOK[p] || p), bold: f.b, italics: f.i, ...(f.u ? { underline: {} } : {}), color: f.color || '666666', size: f.size || 18, ...(f.font ? { font: f.font } : {}) })); continue; }
        if (c.nodeType !== 1) continue; const t = c.tagName.toLowerCase();
        if (t === 'br') { out.push(new TextRun({ break: 1 })); continue; }
        if (t === 'img') { try { const img = await imageData(c.getAttribute('src')); const h = parseFloat(c.style.height) || Math.min(60, img.h); const w = Math.round((img.w / img.h) * h); out.push(new ImageRun({ type: img.type, data: img.data, transformation: { width: w, height: h } })); } catch { /* */ } continue; }
        const g = { ...f }; if (t === 'b' || t === 'strong') g.b = true; if (t === 'i' || t === 'em') g.i = true; if (t === 'u') g.u = true;
        if (c.style?.color) g.color = toHex(c.style.color); if (c.style?.fontSize) { const v = parseFloat(c.style.fontSize); g.size = Math.round((c.style.fontSize.endsWith('px') ? v * 0.75 : v) * 2); } if (c.style?.fontFamily) g.font = c.style.fontFamily.replace(/["']/g, '').split(',')[0];
        if (c.style?.fontWeight === 'bold' || +c.style?.fontWeight >= 600) g.b = true; if (c.style?.fontStyle === 'italic') g.i = true;
        if ((t === 'div' || t === 'p') && out.length) out.push(new TextRun({ break: 1 }));
        await walk(c, g);
      }
    };
    await walk(dom, {}); return out;
  };
  const hfPara = async (hf) => {
    hf = hf || {}; const L = await hfRuns(hf.left); const C = await hfRuns(hf.center); const R = await hfRuns(hf.right); const tab = () => new TextRun({ children: ['\t'], size: 18 });
    const cw = Math.round(contentWidthPx * 15);
    if (C.length) return new Paragraph({ tabStops: [{ type: TabStopType.CENTER, position: Math.round(cw / 2) }, { type: TabStopType.RIGHT, position: cw }], children: [...L, tab(), ...C, ...(R.length ? [tab(), ...R] : [])] });
    return new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: cw }], children: [...L, ...(R.length ? [tab(), ...R] : [])] });
  };
  const su = page.setup || {};
  const has = (o) => o && (o.left || o.right || o.center);
  // ενότητα 0: κεφαλίδες του εγγράφου· επόμενες ενότητες: δικές τους (αλλιώς «Σύνδεση με προηγούμενο» = κληρονομούνται)
  const docHF = { header: page.header, footer: page.footer, ...(su.firstDiff ? { headerFirst: su.headerFirst || {}, footerFirst: su.footerFirst || {} } : {}), ...(su.oddEven ? { headerEven: su.headerEven || {}, footerEven: su.footerEven || {} } : {}) };
  const mkSet = async (Ctor, hf, kind, firstDiff) => {
    const d = hf[kind]; const fi = hf[kind + 'First']; const ev = hf[kind + 'Even'];
    if (!has(d) && !(firstDiff && fi) && !(su.oddEven && ev)) return undefined;
    return { default: new Ctor({ children: [await hfPara(d || {})] }), ...(firstDiff ? { first: new Ctor({ children: [await hfPara(fi || {})] }) } : {}), ...(su.oddEven ? { even: new Ctor({ children: [await hfPara(ev || {})] }) } : {}) };
  };
  const hdr = await mkSet(Header, docHF, 'header', su.firstDiff);
  const ftr = await mkSet(Footer, docHF, 'footer', su.firstDiff);
  /** κεφαλίδες ανά ενότητα: μόνο όταν η ενότητα έχει δικές της (αλλιώς το Word τις παίρνει από την προηγούμενη) */
  const sectHF = async (sect, kind, Ctor) => { const hf = sect?.hf; if (!hf || !['', 'First', 'Even'].some((v) => hf[kind + v])) return undefined; const res = (slot) => hf[slot] ?? docHF[slot]; return mkSet(Ctor, { [kind]: res(kind), [kind + 'First']: res(kind + 'First'), [kind + 'Even']: res(kind + 'Even') }, kind, sect.firstDiff ?? su.firstDiff); };

  const bulletChars = ['•', '◦', '▪', '•', '◦', '▪', '•', '◦', '▪'];
  const numFormats = [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN];

  const props = page.props || {};
  const bulletText = { circle: '◦', square: '▪', check: '✓', arrow: '➢', dash: '–', diamond: '◆', star: '★', none: ' ' };
  const numFmt = { a: LevelFormat.LOWER_LETTER, A: LevelFormat.UPPER_LETTER, i: LevelFormat.LOWER_ROMAN, I: LevelFormat.UPPER_ROMAN };
  const extraNumbering = [
    ...Object.entries(bulletText).map(([k, chr]) => ({ reference: 'bullets-' + k, levels: bulletChars.map((_, i) => ({ level: i, format: LevelFormat.BULLET, text: chr, alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } } })) })),
    ...Object.entries(numFmt).map(([k, f]) => ({ reference: 'numbers-' + k, levels: bulletChars.map((_, i) => ({ level: i, format: i === 0 ? f : numFormats[i % 3], text: `%${i + 1}.`, alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } } })) })),
  ];
  const pbc = { thin: ['555555', 4, BorderStyle.SINGLE], thick: ['333333', 24, BorderStyle.SINGLE], double: ['444444', 6, BorderStyle.DOUBLE], dashed: ['666666', 8, BorderStyle.DASHED], accent: [accentHex, 18, BorderStyle.SINGLE] }[design.pageBorder];
  const pageBorders = pbc ? { pageBorderTop: { style: pbc[2], size: pbc[1], color: pbc[0], space: 24 }, pageBorderBottom: { style: pbc[2], size: pbc[1], color: pbc[0], space: 24 }, pageBorderLeft: { style: pbc[2], size: pbc[1], color: pbc[0], space: 24 }, pageBorderRight: { style: pbc[2], size: pbc[1], color: pbc[0], space: 24 } } : undefined;
  // υδατογράφημα: γκρι κείμενο στην κεφαλίδα
  let hdrFinal = hdr;
  if (design.wm) {
    const wmPara = new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: design.wm, color: 'D0D0D0', size: 40, bold: true, characterSpacing: 60 })] });
    hdrFinal = { ...(hdr || {}), default: new Header({ children: [...(has(page.header) ? [await hfPara(page.header)] : []), wmPara] }) };
  }
  const sectHdrs = []; const sectFtrs = [];
  for (const [i, sec] of sectionChildren.entries()) if (i > 0) { sectHdrs[i] = await sectHF(sec.sect, 'header', Header); sectFtrs[i] = await sectHF(sec.sect, 'footer', Footer); }
  const doc = new Document({
    creator: props.author || 'DOC',
    title: props.title || undefined, subject: props.subject || undefined, keywords: props.keywords || undefined, description: props.description || undefined,
    ...(design.pageColor ? { background: { color: toHex(design.pageColor) } } : {}),
    styles: {
      default: {
        document: { run: { font: design.bodyFont || 'Calibri', size: Math.round((design.bodySize || 11) * 2) }, paragraph: { spacing: { after: Math.round(parseFloat((design.pspace || '8|1.08').split('|')[0]) * 20), line: Math.round(parseFloat((design.pspace || '8|1.08').split('|')[1]) * 240), lineRule: LineRuleType.AUTO } } },
        heading1: { run: { size: 32, bold: true, color: toHex(theme.h1), ...(design.headFont ? { font: design.headFont } : {}) }, paragraph: { spacing: { before: 240, after: 80 } } },
        heading2: { run: { size: 26, bold: true, color: toHex(theme.h2), ...(design.headFont ? { font: design.headFont } : {}) }, paragraph: { spacing: { before: 200, after: 80 } } },
        heading3: { run: { size: 24, bold: true, color: toHex(theme.h3), ...(design.headFont ? { font: design.headFont } : {}) }, paragraph: { spacing: { before: 160, after: 60 } } },
        heading4: { run: { size: 22, bold: true, italics: true, color: toHex(theme.h2) } },
        title: { run: { size: 56, ...(design.headFont ? { font: design.headFont } : {}) }, paragraph: { spacing: { after: 240 } } },
        hyperlink: { run: { color: '1A5FD0', underline: {} } },
      },
      paragraphStyles: customDefs.filter((d) => d.type !== 'character'),
      characterStyles: customDefs.filter((d) => d.type === 'character'),
    },
    numbering: {
      config: [
        { reference: 'bullets', levels: bulletChars.map((ch, i) => ({ level: i, format: LevelFormat.BULLET, text: ch, alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } } })) },
        { reference: 'numbers', levels: bulletChars.map((_, i) => ({ level: i, format: numFormats[i % 3], text: `%${i + 1}.`, alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } } })) },
        ...extraNumbering,
        ...[...customLists.values()].map(({ ref, spec }) => ({ reference: ref, levels: Array.from({ length: 9 }, (_, i) => {
          const ind = { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } };
          if (spec.kind === 'b') return { level: i, format: LevelFormat.BULLET, text: i === 0 ? spec.bullet : bulletChars[i], alignment: AlignmentType.LEFT, style: { ...ind, ...(spec.color && i === 0 ? { run: { color: toHex(spec.color) } } : {}) } };
          const f = i === 0 ? (NUMFMT[spec.fmt] || LevelFormat.DECIMAL) : spec.ml === 'outline' ? [LevelFormat.UPPER_ROMAN, LevelFormat.UPPER_LETTER, LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN][i % 5] : spec.ml ? LevelFormat.DECIMAL : numFormats[i % 3];
          let text = `%${i + 1}.`;
          if (spec.ml === 'decimal' || spec.ml === 'legal' || spec.ml === 'chapter' || spec.ml === 'article') text = Array.from({ length: i + 1 }, (_, j) => `%${j + 1}`).join('.') + (spec.ml === 'decimal' ? '.' : '');
          if (i === 0) text = (spec.ml === 'chapter' ? 'Κεφάλαιο ' : spec.ml === 'article' ? 'Άρθρο ' : spec.pre) + '%1' + (spec.ml === 'chapter' ? ':' : spec.ml ? (spec.ml === 'decimal' ? '.' : '') : spec.post);
          return { level: i, format: spec.ml === 'outline' && i === 0 ? LevelFormat.UPPER_ROMAN : f, text, start: i === 0 ? spec.start || 1 : 1, alignment: AlignmentType.LEFT, style: ind };
        }) })),
      ],
    },
    comments: { children: commentDefs },
    ...(su.oddEven ? { evenAndOddHeaderAndFooters: true } : {}),
    footnotes: footnoteDefs,
    ...(enCounter ? { endnotes: endnoteDefs } : {}),
    sections: sectionChildren.map((sec, i) => ({
      properties: {
        ...(i > 0 ? { type: { nextPage: SectionType.NEXT_PAGE, evenPage: SectionType.EVEN_PAGE, oddPage: SectionType.ODD_PAGE }[sec.type] || SectionType.CONTINUOUS } : {}),
        page: {
          size: (() => { const land = sec.sect.orientation ? sec.sect.orientation === 'landscape' : page.landscape; const sz = sec.sect.size && page.sizes?.[sec.sect.size]; const W = sz ? sz[2] : page.wTw; const H = sz ? sz[3] : page.hTw; const sw = Math.min(W, H); const sh = Math.max(W, H); return { width: sw, height: sh, orientation: land ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT }; })(),
          ...(() => { const PF = { lowerRoman: 'lowerRoman', upperRoman: 'upperRoman', lowerLetter: 'lowerLetter', upperLetter: 'upperLetter', 'lower-roman': 'lowerRoman', 'upper-roman': 'upperRoman', 'lower-alpha': 'lowerLetter', 'upper-alpha': 'upperLetter', dash: 'numberInDash' }; const start = i === 0 ? (page.pageNum?.start > 1 || page.pageNum?.start === 0 ? page.pageNum.start : null) : sec.sect.pgStart ?? null; const f = i === 0 ? page.pageNum?.fmt : sec.sect.pgFmt !== undefined ? sec.sect.pgFmt : null; const pf = f && PF[f]; return start != null || pf ? { pageNumbers: { ...(start != null ? { start } : {}), ...(pf ? { formatType: pf } : {}) } } : {}; })(),
          margin: { top: (page.margins?.t ?? page.marginTw) - (page.gutterT || 0), bottom: page.margins?.b ?? page.marginTw, left: (page.margins?.l ?? page.marginTw) - (page.gutterL || 0), right: page.margins?.r ?? page.marginTw, header: su.headerDist != null ? Math.round(su.headerDist * 567) : 708, footer: su.footerDist != null ? Math.round(su.footerDist * 567) : 708, gutter: page.gutter || 0 },
          ...(pageBorders ? { borders: { ...pageBorders } } : {}),
        },
        ...(sec.cols > 1 ? { column: { count: sec.cols, space: sec.colGap ? Math.round(sec.colGap * 567) : 708, separate: !!sec.colRule, ...(sec.colWidths?.length === sec.cols ? { equalWidth: false, children: sec.colWidths.map((w) => new Column({ width: Math.round(w * 567), space: sec.colGap ? Math.round(sec.colGap * 567) : 708 })) } : { equalWidth: true }) } } : {}),
        ...(design.lineNumbers ? { lineNumbers: { countBy: 1, restart: 'continuous' } } : {}),
        ...((i === 0 ? su.firstDiff : (sec.sect.firstDiff ?? su.firstDiff)) ? { titlePage: true } : {}),
        ...(page.notes && (page.notes.fnFmt || page.notes.fnStart > 1 || page.notes.restart) ? { footnoteProperties: { numberFormat: { type: NOTE_FMT[page.notes.fnFmt] || 'decimal' }, start: page.notes.fnStart || 1, ...(page.notes.restart === 'page' ? { restart: 'eachPage' } : page.notes.restart === 'section' ? { restart: 'eachSect' } : {}) } } : {}),
        ...(page.notes && (page.notes.enFmt || page.notes.enStart > 1) ? { endnoteProperties: { numberFormat: { type: NOTE_FMT[page.notes.enFmt] || 'lowerRoman' }, start: page.notes.enStart || 1 } } : {}),
        ...((i === 0 ? su.vAlign : sec.sect.vAlign ?? su.vAlign) ? { verticalAlign: (i === 0 ? su.vAlign : sec.sect.vAlign ?? su.vAlign) } : {}),
        ...(su.grid ? { grid: { type: su.grid.type === 'linesChars' ? 'linesAndChars' : 'lines', linePitch: Math.round(((page.hTw - (page.margins?.t ?? 1440) - (page.margins?.b ?? 1440)) / su.grid.lines)) } } : {}),
      },
      headers: i === 0 ? hdrFinal : sectHdrs[i], footers: i === 0 ? ftr : sectFtrs[i],
      children: sec.children,
    })),
  });
  return Packer.toBlob(doc);
}

/** Γράφημα του DOC → εγγενές γράφημα του Word (με ενσωματωμένο βιβλίο εργασίας). null για τύπους που το Word γράφει αλλιώς (γίνονται εικόνα). */
export function wordChart(c, width, maxW, a = {}) {
  try {
    const W = Math.min(width, maxW || width); const H = Math.round(W * ((c.h || 340) / (c.w || 560)));
    const title = c.title || undefined; const legend = !c.legend || c.legend === 'none' ? false : { position: c.legend === 'right' ? 'right' : c.legend === 'top' ? 'top' : 'bottom' };
    const base = { title, legend, transformation: { width: W, height: H }, altText: { name: c.title || 'Γράφημα', description: a.alt || c.title || '' } };
    const cats = (c.labels || []).map(String); const ser = (c.series || []).filter((s) => s && s.values);
    const num = (v) => (Number.isFinite(+v) ? +v : null);
    const S = (s) => ({ name: s.name || 'Σειρά', values: cats.map((_, i) => num(s.values[i])) });
    const dl = c.dataLabels ? { dataLabels: { value: true } } : {};
    const axes = { ...(c.xTitle ? { categoryAxis: { title: c.xTitle } } : {}), ...(c.yTitle ? { valueAxis: { title: c.yTitle } } : {}) };
    const cat = (type, stacking = 'none', extra = {}) => new ChartRun({ ...base, type, categories: cats, series: ser.map(S), stacking, ...dl, ...axes, ...(c.dataTable ? { dataTable: true } : {}), ...extra });
    switch (c.type) {
      case 'column': return cat('column');
      case 'stacked': return cat('column', 'stacked');
      case 'stacked100': return cat('column', 'percent');
      case 'bar': return cat('bar');
      case 'stackedBar': return cat('bar', 'stacked');
      case 'stacked100Bar': return cat('bar', 'percent');
      case 'line': return cat('line', 'none', { markers: true });
      case 'area': return cat('area');
      case 'stackedArea': return cat('area', 'stacked');
      case 'combo': { const isLine = (s, i) => s.kind === 'line' || (!ser.some((x) => x.kind) && i === ser.length - 1 && ser.length > 1); return new ChartRun({ ...base, type: 'column', categories: cats, series: ser.map((s, i) => ({ ...S(s), ...(isLine(s, i) ? { type: 'line', ...(s.axis === 'secondary' ? { axis: 'secondary' } : {}) } : {}) })), ...dl, ...axes }); }
      case 'pie': case 'doughnut': return new ChartRun({ ...base, type: c.type, categories: cats, series: [{ name: ser[0]?.name || 'Σειρά', values: cats.map((_, i) => Math.max(0, num(ser[0]?.values[i]) ?? 0)) }], ...(c.dataLabels ? { dataLabels: { value: true } } : {}) });
      case 'radar': case 'radarFilled': return new ChartRun({ ...base, type: 'radar', categories: cats, series: ser.map(S), ...(c.type === 'radarFilled' ? { filled: true } : { markers: true }) });
      case 'scatter': { const xs = ser[0]?.values || []; return new ChartRun({ ...base, type: 'scatter', series: ser.slice(1).map((s) => ({ name: s.name, points: s.values.map((v, i) => ({ x: num(xs[i]) ?? i, y: num(v) ?? 0 })).filter((p) => Number.isFinite(p.x) && Number.isFinite(p.y)) })) }); }
      case 'bubble': { const xs = ser[0]?.values || []; const out = []; for (let k = 1; k < ser.length; k += 2) { const ys = ser[k]; const zs = ser[k + 1] || { values: ys.values.map(() => 1) }; out.push({ name: ys.name, points: ys.values.map((v, i) => ({ x: num(xs[i]) ?? i, y: num(v) ?? 0, size: Math.max(0.0001, num(zs.values[i]) ?? 1) })) }); } return new ChartRun({ ...base, type: 'bubble', series: out }); }
      case 'stock': { const four = ser.length >= 4; const [o, h, l, cl] = four ? ser : [null, ser[0], ser[1], ser[2]]; if (!h || !l || !cl) return null; const v = (s) => cats.map((_, i) => num(s.values[i])); return new ChartRun({ ...base, type: 'stock', categories: cats, ...(o ? { open: v(o) } : {}), high: v(h), low: v(l), close: v(cl) }); }
      default: return null; // καταρράκτης, χωνί, ιστόγραμμα, δενδρικός χάρτης, ηλιακή έκρηξη, θηκόγραμμα → εικόνα
    }
  } catch (e) { console.warn('wordChart', e); return null; }
}
