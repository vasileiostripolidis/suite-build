// Μοντέλο αντικειμένων του Word για τις μακροεντολές VBA: Application, ActiveDocument, Selection, Range, Find,
// Font, ParagraphFormat, Paragraphs/Words/Characters/Sentences, Tables, Bookmarks. Οι θέσεις (Start/End) μετρούν
// χαρακτήρες όπως στο Word: κάθε παράγραφος τελειώνει με vbCr, κάθε κελί με vbCr + Chr(7).
import { VbaError, NOPE } from './interp.js';

const lc = (s) => String(s).toLowerCase();
const argOf = (args, name, i) => { const n = args.find((a) => a.name && lc(a.name) === lc(name)); if (n) return n.v; const a = args[i]; return a && !a.missing && !a.name ? a.v : undefined; };

export const CONSTS = {
  vbcr: '\r', vblf: '\n', vbcrlf: '\r\n', vbnewline: '\r\n', vbtab: '\t', vbnullstring: '', vbnullchar: '\0', vbback: '\b', vbformfeed: '\f', vbverticaltab: '\v',
  vbokonly: 0, vbokcancel: 1, vbabortretryignore: 2, vbyesnocancel: 3, vbyesno: 4, vbretrycancel: 5, vbcritical: 16, vbquestion: 32, vbexclamation: 48, vbinformation: 64, vbdefaultbutton1: 0, vbdefaultbutton2: 256, vbdefaultbutton3: 512,
  vbok: 1, vbcancel: 2, vbabort: 3, vbretry: 4, vbignore: 5, vbyes: 6, vbno: 7, vbtrue: -1, vbfalse: 0, vbbinarycompare: 0, vbtextcompare: 1, vbuppercase: 1, vblowercase: 2, vbpropercase: 3,
  vbempty: 0, vbnull: 1, vbinteger: 2, vblong: 3, vbsingle: 4, vbdouble: 5, vbstring: 8, vbobject: 9, vbboolean: 11, vbarray: 8192,
  vbblack: 0, vbred: 255, vbgreen: 65280, vbyellow: 65535, vbblue: 16711680, vbmagenta: 16711935, vbcyan: 16776960, vbwhite: 16777215,
  wdreplacenone: 0, wdreplaceone: 1, wdreplaceall: 2, wdfindstop: 0, wdfindcontinue: 1, wdfindask: 2,
  wdcharacter: 1, wdword: 2, wdsentence: 3, wdparagraph: 4, wdline: 5, wdstory: 6, wdscreen: 7, wdsection: 8, wdcolumn: 9, wdrow: 10, wdcell: 12, wdtable: 15,
  wdmove: 0, wdextend: 1, wdcollapsestart: 1, wdcollapseend: 0, wdtoggle: 9999998, wdundefined: 9999999,
  wdalignparagraphleft: 0, wdalignparagraphcenter: 1, wdalignparagraphright: 2, wdalignparagraphjustify: 3,
  wdunderlinenone: 0, wdunderlinesingle: 1, wdunderlinedouble: 3, wdunderlinedotted: 4, wdunderlinethick: 6,
  wdpagebreak: 7, wdlinebreak: 6, wdsectionbreaknextpage: 2, wdcolumnbreak: 8,
  wdcolorautomatic: -16777216, wdcolorblack: 0, wdcolorred: 255, wdcolorgreen: 32768, wdcolorbrightgreen: 65280, wdcolorblue: 16711680, wdcoloryellow: 65535, wdcolorwhite: 16777215, wdcolorgray50: 8421504, wdcolordarkred: 128, wdcolororange: 26367, wdcolorviolet: 8388736, wdcolordarkblue: 8388608, wdcolorteal: 8421376,
  wdyellow: 7, wdbrightgreen: 4, wdturquoise: 3, wdpink: 5, wdblue: 2, wdred: 6, wdgreen: 11, wdnohighlight: 0, wdgray25: 16,
  wdstyleheading1: -2, wdstyleheading2: -3, wdstyleheading3: -4, wdstyleheading4: -5, wdstyleheading5: -6, wdstyleheading6: -7, wdstylenormal: -1, wdstyletitle: -63,
  wdsavechanges: -1, wddonotsavechanges: 0, wdpromptosavechanges: -2, wdformatdocument: 0, wdformatxmldocument: 12, wdformatpdf: 17,
  wdlinespacesingle: 0, wdlinespace1pt5: 1, wdlinespacedouble: 2, wdlinespaceatleast: 3, wdlinespaceexactly: 4, wdlinespacemultiple: 5,
  msotrue: -1, msofalse: 0, true: true, false: false,
};
const STYLE_IDS = { '-1': 'Normal', '-2': 'Heading 1', '-3': 'Heading 2', '-4': 'Heading 3', '-5': 'Heading 4', '-6': 'Heading 5', '-7': 'Heading 6', '-63': 'Title' };
const bgrToHex = (n) => { n = Math.round(n); if (n < 0) return null; const r = n & 255; const g = (n >> 8) & 255; const b = (n >> 16) & 255; return '#' + [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join(''); };
const hexToBgr = (h) => { const m = String(h || '').match(/^#?([0-9a-f]{6})$/i); if (!m) return 0; const v = parseInt(m[1], 16); return ((v & 255) << 16) | (v & 0xff00) | (v >> 16); };
const HL = ['', '#000000', '#0000ff', '#00ffff', '#00ff00', '#ff00ff', '#ff0000', '#ffff00', '#ffffff', '#000080', '#008080', '#008000', '#800080', '#800000', '#808000', '#808080', '#c0c0c0'];

/** Βάση για αντικείμενα του Word: ιδιότητες/μέθοδοι με πεζά ονόματα. */
class H {
  constructor(type, def) { this.vbType = type; this.defName = def || null; }
  vbGet(n, args, asStmt) {
    const k = lc(n); const m = this['m_' + k]; if (typeof m === 'function') return m.call(this, args || [], asStmt);
    const g = this['g_' + k]; if (typeof g === 'function') { const v = g.call(this); return args && args.length && v && v.vbIndex ? v.vbIndex(args.map((a) => a.v)) : v; }
    throw new VbaError(`Το αντικείμενο ${this.vbType} δεν υποστηρίζει την ιδιότητα ή μέθοδο «${n}»`, 438);
  }
  vbSet(n, v) { const s = this['s_' + lc(n)]; if (typeof s !== 'function') throw new VbaError(`Η ιδιότητα «${n}» του ${this.vbType} είναι μόνο για ανάγνωση ή δεν υποστηρίζεται`, 438); return s.call(this, v); }
  vbDefault() { if (this.defName) return this.vbGet(this.defName, []); return `[${this.vbType}]`; }
  vbIndex(ix) { if (this.m_item) return this.m_item(ix.map((v) => ({ v }))); throw new VbaError('Το αντικείμενο δεν είναι συλλογή', 438); }
  vbSame(o) { return this === o || (this.key && o.key && this.key() === o.key()); }
}

export function createWord(editor, ctx) {
  const view = () => editor.view; const st = () => editor.state;
  const live = new Set();
  /* ---------- αντιστοίχιση χαρακτήρων Word ↔ θέσεων ProseMirror ---------- */
  let cache = null;
  function model() {
    if (cache && cache.doc === st().doc) return cache;
    const doc = st().doc; let text = ''; const segs = []; const paras = []; const tables = []; const cells = [];
    doc.descendants((n, pos, parent) => {
      if (n.type.name === 'table') tables.push({ pos, node: n });
      if (n.type.name === 'tableCell' || n.type.name === 'tableHeader') cells.push({ pos, node: n, start: text.length });
      if (!n.isTextblock) return true;
      const cpStart = text.length; let off = pos + 1;
      n.forEach((c) => { if (c.isText) { segs.push({ cp: text.length, len: c.text.length, pm: off }); text += c.text; } else { segs.push({ cp: text.length, len: 1, pm: off }); text += c.type.name === 'hardBreak' ? '\v' : c.type.name === 'tab' ? '\t' : '\u0001'; } off += c.nodeSize; });
      const endPm = pos + 1 + n.content.size; segs.push({ cp: text.length, len: 1, pm: endPm, mark: true }); text += '\r';
      const inCell = parent && (parent.type.name === 'tableCell' || parent.type.name === 'tableHeader') && parent.lastChild === n;
      if (inCell) { segs.push({ cp: text.length, len: 1, pm: endPm, mark: true }); text += '\x07'; }
      paras.push({ pos, node: n, start: cpStart, end: text.length });
      return false;
    });
    for (const c of cells) { const last = paras.filter((p) => p.pos > c.pos && p.pos < c.pos + c.node.nodeSize).pop(); c.end = last ? last.end : c.start; }
    cache = { doc, text, segs, paras, tables, cells };
    return cache;
  }
  function cpToPm(cp) {
    const m = model(); cp = Math.max(0, Math.min(cp, m.text.length));
    let lo = 0; let hi = m.segs.length - 1; let best = m.segs[0];
    while (lo <= hi) { const mid = (lo + hi) >> 1; if (m.segs[mid].cp <= cp) { best = m.segs[mid]; lo = mid + 1; } else hi = mid - 1; }
    if (!best) return 1;
    if (best.mark) return best.pm;
    return best.pm + Math.min(cp - best.cp, best.len);
  }
  function pmToCp(pm) {
    const m = model(); let r = 0;
    for (const s of m.segs) { if (s.mark) { if (s.pm <= pm) r = s.cp + (s.pm < pm ? 1 : 0); continue; } if (pm >= s.pm && pm <= s.pm + s.len) return s.cp + (pm - s.pm); if (s.pm < pm) r = s.cp + s.len; }
    return r;
  }
  const docLen = () => model().text.length;
  /* ---------- επεξεργασία ---------- */
  function shiftRanges(a, b, len) { const d = len - (b - a); for (const r of live) { if (r.isSel) continue; if (r.s >= b) r.s += d; else if (r.s > a) r.s = a; if (r.e >= b) r.e += d; else if (r.e > a) r.e = a + len; } }
  function replaceText(a, b, text) {
    { const t = model().text; if (b > a && t[b - 1] === '\x07') b = Math.max(a, b - 2); if (b > a && b >= t.length) b = t.length - 1; }
    const from = cpToPm(a); const to = cpToPm(b);
    const tr = st().tr; const parts = String(text).replace(/\r\n|\n/g, '\r').split('\r');
    let pos = from; const marks = st().doc.resolve(from).marks();
    if (to > from) { tr.delete(from, to); }
    parts.forEach((p, i) => {
      if (i > 0) { tr.split(pos); pos += 2; }
      const clean = p.replace(/\x07/g, '').replace(/\v/g, '\n');
      if (clean) {
        const segs = clean.split('\n');
        segs.forEach((sg, j) => { if (j > 0) { const hb = st().schema.nodes.hardBreak; if (hb) { tr.insert(pos, hb.create()); pos += 1; } } if (sg) { tr.insert(pos, st().schema.text(sg, marks)); pos += sg.length; } });
      }
    });
    view().dispatch(tr); cache = null; ctx.dirty();
    const len = String(text).replace(/\r\n|\n/g, '\r').replace(/\x07/g, '').length;
    shiftRanges(a, b, len);
    return len;
  }
  function setMark(a, b, name, attrs, on = true) {
    const from = cpToPm(a); const to = cpToPm(b); if (to <= from) return; const type = st().schema.marks[name]; if (!type) return;
    const tr = st().tr; if (on) tr.addMark(from, to, type.create(attrs)); else tr.removeMark(from, to, type);
    view().dispatch(tr); ctx.dirty();
  }
  function textStyle(a, b, patch) {
    const from = cpToPm(a); const to = cpToPm(b); if (to <= from) return; const type = st().schema.marks.textStyle; const tr = st().tr;
    st().doc.nodesBetween(from, to, (n, pos) => { if (!n.isText) return; const s = Math.max(from, pos); const e = Math.min(to, pos + n.nodeSize); const cur = type.isInSet(n.marks)?.attrs || {}; tr.addMark(s, e, type.create({ ...cur, ...patch })); });
    view().dispatch(tr); ctx.dirty();
  }
  function marksState(a, b, test) { const from = cpToPm(a); const to = cpToPm(b); let all = true; let any = false; let seen = false; st().doc.nodesBetween(from, Math.max(to, from + 1), (n) => { if (!n.isText) return; seen = true; const v = test(n.marks); if (v) any = true; else all = false; }); if (!seen) { const m = st().doc.resolve(from).marks(); return test(m) ? -1 : 0; } return all ? -1 : any ? 9999999 : 0; }
  function styleVal(a, b, key) { const from = cpToPm(a); const to = cpToPm(b); const vals = new Set(); const type = st().schema.marks.textStyle; st().doc.nodesBetween(from, Math.max(to, from + 1), (n) => { if (n.isText) vals.add(type.isInSet(n.marks)?.attrs[key] ?? null); }); return vals.size === 1 ? [...vals][0] : vals.size ? '\u0000multi' : null; }
  function parasIn(a, b) { const m = model(); return m.paras.filter((p) => p.end > a && p.start < Math.max(b, a + 1)); }
  function setParaAttrs(a, b, patch) { const tr = st().tr; for (const p of parasIn(a, b)) { const n = tr.doc.nodeAt(p.pos); if (!n) continue; const attrs = { ...n.attrs }; for (const [k, v] of Object.entries(patch)) if (k in attrs) attrs[k] = v; tr.setNodeMarkup(p.pos, undefined, attrs); } view().dispatch(tr); cache = null; ctx.dirty(); }
  function setStyle(a, b, name) {
    let nm = String(name); if (/^-?\d+$/.test(nm)) nm = STYLE_IDS[nm] || 'Normal';
    const hm = nm.match(/^(?:heading|επικεφαλίδα)\s*(\d)$/i); const S = st().schema; const tr = st().tr;
    for (const p of parasIn(a, b)) {
      const n = tr.doc.nodeAt(p.pos); if (!n) continue;
      if (hm && S.nodes.heading) tr.setNodeMarkup(p.pos, S.nodes.heading, { ...n.attrs, level: Math.min(6, +hm[1]) });
      else if (/^(normal|κανονικό)$/i.test(nm)) tr.setNodeMarkup(p.pos, S.nodes.paragraph, { ...n.attrs, titleStyle: false });
      else if (/^(title|τίτλος)$/i.test(nm)) tr.setNodeMarkup(p.pos, S.nodes.paragraph, { ...n.attrs, titleStyle: true });
      else { const ps = ctx.styleIdByName?.(nm); if (ps && 'pstyle' in n.attrs) tr.setNodeMarkup(p.pos, S.nodes.paragraph, { ...n.attrs, pstyle: ps }); else throw new VbaError(`Δεν υπάρχει το στυλ «${nm}»`, 5834); }
    }
    view().dispatch(tr); cache = null; ctx.dirty();
  }
  function styleName(a) { const p = parasIn(a, a)[0]; if (!p) return 'Normal'; if (p.node.type.name === 'heading') return 'Heading ' + p.node.attrs.level; if (p.node.attrs.titleStyle) return 'Title'; return ctx.styleName?.(p.node.attrs.pstyle) || 'Normal'; }

  /* ---------- αναζήτηση ---------- */
  function buildRe(f) {
    let src = f.text; if (f.wild) src = src.replace(/[.+^${}()|\\]/g, '\\$&').replace(/\?/g, '.').replace(/\*/g, '.*?').replace(/</g, '\\b').replace(/>/g, '\\b').replace(/\[!/g, '[^'); else src = src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    src = src.replace(/\^p/g, '\\r').replace(/\^t/g, '\\t').replace(/\^l/g, '\\v');
    if (f.whole) src = `(?<![\\p{L}\\p{N}_])${src}(?![\\p{L}\\p{N}_])`;
    return new RegExp(src, 'gu' + (f.matchCase ? '' : 'i'));
  }
  class Find extends H {
    constructor(owner) { super('Find'); this.owner = owner; this.text = ''; this.replacement = { text: '' }; this.matchCase = false; this.whole = false; this.wild = false; this.forward = true; this.wrap = 0; this.found = false; }
    g_text() { return this.text; } s_text(v) { this.text = String(v ?? ''); }
    g_replacement() { const F = this; return Object.assign(new H('Replacement'), { g_text: () => F.replacement.text, s_text: (v) => { F.replacement.text = String(v ?? ''); }, m_clearformatting: () => undefined, g_font: () => new H('Font') }); }
    g_matchcase() { return this.matchCase; } s_matchcase(v) { this.matchCase = !!v; }
    g_matchwholeword() { return this.whole; } s_matchwholeword(v) { this.whole = !!v; }
    g_matchwildcards() { return this.wild; } s_matchwildcards(v) { this.wild = !!v; }
    g_forward() { return this.forward; } s_forward(v) { this.forward = !!v; }
    g_wrap() { return this.wrap; } s_wrap(v) { this.wrap = +v || 0; }
    g_found() { return this.found; }
    s_format() { } g_format() { return false; } s_matchsoundslike() { } s_matchallwordforms() { } s_matchprefix() { } s_matchsuffix() { } s_ignorepunct() { } s_ignorespace() { } s_highlight() { } s_style() { }
    m_clearformatting() { return undefined; } m_clearallfuzzyoptions() { return undefined; } g_font() { return new H('Font'); }
    m_execute(args) {
      const ft = argOf(args, 'FindText', 0); if (ft !== undefined) this.text = String(ft);
      const mc = argOf(args, 'MatchCase', 1); if (mc !== undefined) this.matchCase = !!mc;
      const mw = argOf(args, 'MatchWholeWord', 2); if (mw !== undefined) this.whole = !!mw;
      const wc = argOf(args, 'MatchWildcards', 3); if (wc !== undefined) this.wild = !!wc;
      const fw = argOf(args, 'Forward', 6); if (fw !== undefined) this.forward = !!fw;
      const wr = argOf(args, 'Wrap', 7); if (wr !== undefined) this.wrap = +wr;
      const rw = argOf(args, 'ReplaceWith', 9); if (rw !== undefined) this.replacement.text = String(rw);
      const rp = +(argOf(args, 'Replace', 10) ?? 0);
      if (!this.text) { this.found = false; return false; }
      const R = this.owner; const re = buildRe(this);
      const isSel = R.isSel; const text = model().text;
      let a = R.start(); let b = R.end();
      if (isSel) { if (a === b || rp === 2) { a = rp === 2 && this.wrap === 1 ? 0 : (this.forward ? b : 0); b = rp === 2 && this.wrap === 1 ? text.length : this.forward ? text.length : a; } else { a = this.forward ? b : 0; b = this.forward ? text.length : R.start(); } }
      if (rp === 2) {
        const hits = []; re.lastIndex = 0; const seg = text.slice(a, b); let m; while ((m = re.exec(seg))) { if (!m[0].length) { re.lastIndex++; continue; } hits.push([a + m.index, a + m.index + m[0].length, m]); }
        if (isSel && this.wrap === 0 && R.start() !== R.end()) { /* μόνο στην επιλογή */ }
        for (const [s, e, m] of hits.reverse()) replaceText(s, e, this.repl(m));
        this.found = hits.length > 0; return this.found;
      }
      const findIn = (x, y) => { const seg = text.slice(x, y); re.lastIndex = 0; let m; let last = null; while ((m = re.exec(seg))) { if (!m[0].length) { re.lastIndex++; continue; } if (this.forward) return [x + m.index, x + m.index + m[0].length, m]; last = [x + m.index, x + m.index + m[0].length, m]; } return last; };
      let hit = this.forward ? findIn(a, b) : findIn(0, isSel ? R.start() : b);
      if (!hit && isSel && this.wrap === 1) hit = this.forward ? findIn(0, a) : findIn(R.end(), text.length);
      if (!hit) { this.found = false; return false; }
      R.setRange(hit[0], hit[1]);
      if (rp === 1) { const len = replaceText(hit[0], hit[1], this.repl(hit[2])); R.setRange(hit[0], hit[0] + len); }
      this.found = true; return true;
    }
    repl(m) { return this.replacement.text.replace(/\^&/g, m[0]).replace(/\\(\d)/g, (_, d) => (this.wild ? m[+d] || '' : '\\' + d)).replace(/\^p/g, '\r').replace(/\^t/g, '\t'); }
    m_replacement() { return this.g_replacement(); }
  }

  /* ---------- Font / ParagraphFormat ---------- */
  function fontOf(R) {
    const F = new H('Font', 'Name');
    const tog = (v, cur) => (v === 9999998 ? cur !== -1 : !!v && v !== 0);
    Object.assign(F, {
      g_bold: () => marksState(R.start(), R.end(), (ms) => ms.some((m) => m.type.name === 'bold')), s_bold: (v) => setMark(R.start(), R.end(), 'bold', null, tog(v, F.g_bold())),
      g_italic: () => marksState(R.start(), R.end(), (ms) => ms.some((m) => m.type.name === 'italic')), s_italic: (v) => setMark(R.start(), R.end(), 'italic', null, tog(v, F.g_italic())),
      g_underline: () => (marksState(R.start(), R.end(), (ms) => ms.some((m) => m.type.name === 'underline')) ? 1 : 0), s_underline: (v) => setMark(R.start(), R.end(), 'underline', null, tog(v, F.g_underline() ? -1 : 0)),
      g_strikethrough: () => marksState(R.start(), R.end(), (ms) => ms.some((m) => m.type.name === 'strike')), s_strikethrough: (v) => setMark(R.start(), R.end(), 'strike', null, !!v),
      g_superscript: () => marksState(R.start(), R.end(), (ms) => ms.some((m) => m.type.name === 'superscript')), s_superscript: (v) => setMark(R.start(), R.end(), 'superscript', null, !!v),
      g_subscript: () => marksState(R.start(), R.end(), (ms) => ms.some((m) => m.type.name === 'subscript')), s_subscript: (v) => setMark(R.start(), R.end(), 'subscript', null, !!v),
      g_name: () => { const v = styleVal(R.start(), R.end(), 'fontFamily'); return v === '\u0000multi' ? '' : (v || 'Calibri').replace(/["']/g, '').split(',')[0]; }, s_name: (v) => textStyle(R.start(), R.end(), { fontFamily: String(v) }),
      g_size: () => { const v = styleVal(R.start(), R.end(), 'fontSize'); if (v === '\u0000multi') return 9999999; if (!v) return ctx.bodySize?.() || 11; const n = parseFloat(v); return /px$/.test(v) ? n * 0.75 : n; }, s_size: (v) => textStyle(R.start(), R.end(), { fontSize: `${+v}pt` }),
      g_color: () => { const v = styleVal(R.start(), R.end(), 'color'); return v === '\u0000multi' ? 9999999 : v ? hexToBgr(v) : -16777216; }, s_color: (v) => textStyle(R.start(), R.end(), { color: +v < 0 ? null : bgrToHex(+v) }),
      g_colorindex: () => 0, s_colorindex: (v) => textStyle(R.start(), R.end(), { color: HL[+v] || null }),
      g_allcaps: () => 0, s_allcaps: (v) => textStyle(R.start(), R.end(), { textTransform: v ? 'uppercase' : null }),
      m_reset: () => { const from = cpToPm(R.start()); const to = cpToPm(R.end()); view().dispatch(st().tr.removeMark(from, to)); ctx.dirty(); },
      m_grow: () => { const s = F.g_size(); F.s_size((s > 1000 ? 11 : s) + 1); }, m_shrink: () => { const s = F.g_size(); F.s_size(Math.max(1, (s > 1000 ? 11 : s) - 1)); },
    });
    return F;
  }
  function pfOf(R) {
    const P = new H('ParagraphFormat'); const first = () => parasIn(R.start(), R.end())[0]?.node.attrs || {};
    const AL = ['left', 'center', 'right', 'justify'];
    Object.assign(P, {
      g_alignment: () => Math.max(0, AL.indexOf(first().textAlign || 'left')), s_alignment: (v) => setParaAttrs(R.start(), R.end(), { textAlign: AL[+v] === 'left' ? null : AL[+v] || null }),
      g_spacebefore: () => first().spaceBefore ?? 0, s_spacebefore: (v) => setParaAttrs(R.start(), R.end(), { spaceBefore: +v }),
      g_spaceafter: () => first().spaceAfter ?? 8, s_spaceafter: (v) => setParaAttrs(R.start(), R.end(), { spaceAfter: +v }),
      g_leftindent: () => (first().indent || 0) * 36, s_leftindent: (v) => setParaAttrs(R.start(), R.end(), { indent: Math.max(0, +v / 36) }),
      g_rightindent: () => first().indentRight || 0, s_rightindent: (v) => setParaAttrs(R.start(), R.end(), { indentRight: +v || null }),
      g_firstlineindent: () => first().firstLine || 0, s_firstlineindent: (v) => setParaAttrs(R.start(), R.end(), { firstLine: +v || null }),
      g_linespacing: () => 12 * (parseFloat(first().lineHeight) || 1), s_linespacing: (v) => setParaAttrs(R.start(), R.end(), { lineHeight: String(+(+v / 12).toFixed(2)) }),
      s_linespacingrule: (v) => { const m = { 0: '1', 1: '1.5', 2: '2' }[+v]; if (m) setParaAttrs(R.start(), R.end(), { lineHeight: m }); }, g_linespacingrule: () => 5,
      g_keepwithnext: () => !!first().keepNext, s_keepwithnext: (v) => setParaAttrs(R.start(), R.end(), { keepNext: !!v }),
      g_keeptogether: () => !!first().keepLines, s_keeptogether: (v) => setParaAttrs(R.start(), R.end(), { keepLines: !!v }),
      g_pagebreakbefore: () => !!first().pageBreakBefore, s_pagebreakbefore: (v) => setParaAttrs(R.start(), R.end(), { pageBreakBefore: !!v }),
      g_widowcontrol: () => !first().noWidow, s_widowcontrol: (v) => setParaAttrs(R.start(), R.end(), { noWidow: !v }),
      g_outlinelevel: () => (parasIn(R.start(), R.end())[0]?.node.type.name === 'heading' ? parasIn(R.start(), R.end())[0].node.attrs.level : 10),
      g_style: () => styleName(R.start()), s_style: (v) => setStyle(R.start(), R.end(), v),
    });
    return P;
  }

  /* ---------- Range ---------- */
  class Range extends H {
    constructor(s, e) { super('Range', 'Text'); this.s = s; this.e = Math.max(s, e); live.add(this); }
    start() { return Math.max(0, Math.min(this.s, docLen())); } end() { return Math.max(this.start(), Math.min(this.e, docLen())); }
    setRange(a, b) { this.s = a; this.e = b; }
    key() { return 'R' + this.start() + ':' + this.end(); }
    g_text() { return model().text.slice(this.start(), this.end()); }
    s_text(v) { const a = this.start(); const len = replaceText(a, this.end(), String(v ?? '')); this.setRange(a, a + len); }
    g_start() { return this.start(); } s_start(v) { this.s = Math.max(0, +v); if (this.e < this.s) this.e = this.s; }
    g_end() { return this.end(); } s_end(v) { this.e = Math.max(0, +v); if (this.s > this.e) this.s = this.e; }
    g_font() { return fontOf(this); } s_font() { }
    g_paragraphformat() { return pfOf(this); } g_format() { return pfOf(this); }
    g_bold() { return fontOf(this).g_bold(); } s_bold(v) { fontOf(this).s_bold(v); }
    g_italic() { return fontOf(this).g_italic(); } s_italic(v) { fontOf(this).s_italic(v); }
    g_underline() { return fontOf(this).g_underline(); } s_underline(v) { fontOf(this).s_underline(v); }
    g_highlightcolorindex() { return 0; } s_highlightcolorindex(v) { if (+v === 0) setMark(this.start(), this.end(), 'highlight', null, false); else setMark(this.start(), this.end(), 'highlight', { color: HL[+v] || '#ffff00' }); }
    g_style() { return styleName(this.start()); } s_style(v) { setStyle(this.start(), this.end(), v); }
    g_find() { return this._find || (this._find = new Find(this)); }
    g_paragraphs() { return paraColl(this.start(), this.end()); }
    g_words() { return unitColl(this, 'word'); } g_characters() { return unitColl(this, 'char'); } g_sentences() { return unitColl(this, 'sentence'); }
    g_tables() { return tableColl(this.start(), this.end()); }
    g_document() { return ctx.doc; } g_duplicate() { return new Range(this.start(), this.end()); }
    g_storylength() { return docLen(); } g_information() { return 0; }
    m_select() { selectCp(this.start(), this.end()); return undefined; }
    m_insertafter(args) { const t = String(argOf(args, 'Text', 0) ?? ''); const e = this.end(); const len = replaceText(e, e, t); this.setRange(this.start(), e + len); }
    m_insertbefore(args) { const t = String(argOf(args, 'Text', 0) ?? ''); const s = this.start(); const len = replaceText(s, s, t); this.setRange(s, this.end()); this.e = Math.max(this.e, s + len); }
    m_insertparagraphafter() { const e = this.end(); replaceText(e, e, '\r'); this.setRange(this.start(), e + 1); }
    m_insertparagraphbefore() { const s = this.start(); replaceText(s, s, '\r'); this.setRange(s, this.end()); }
    m_insertparagraph() { const len = replaceText(this.start(), this.end(), '\r'); this.setRange(this.start(), this.start() + len); }
    m_insertbreak(args) { const kind = +(argOf(args, 'Type', 0) ?? 7); const at = this.end(); if (kind === 6) { replaceText(at, at, '\v'); return; } const pm = cpToPm(at); const S = st().schema; const node = S.nodes.pageBreak; if (!node) return; const $p = st().doc.resolve(pm); const tr = st().tr; if ($p.parent.isTextblock && $p.parentOffset > 0 && $p.parentOffset < $p.parent.content.size) tr.split(pm); const ins = tr.mapping.map(pm); const $q = tr.doc.resolve(ins); tr.insert($q.depth ? $q.after(1) : ins, node.create()); view().dispatch(tr); cache = null; ctx.dirty(); }
    m_insertdatetime() { const t = new Date().toLocaleDateString(); this.m_insertafter([{ v: t }]); }
    m_delete(args) { const unit = argOf(args, 'Unit', 0); const cnt = +(argOf(args, 'Count', 1) ?? 1); let a = this.start(); let b = this.end(); if (a === b) { if (unit === undefined || +unit === 1) b = Math.min(docLen(), a + cnt); } if (b > a) replaceText(a, b, ''); this.setRange(a, a); return b > a ? 1 : 0; }
    m_collapse(args) { const d = +(argOf(args, 'Direction', 0) ?? 1); if (d === 0) this.s = this.end(); else this.e = this.start(); }
    m_moveend(args) { const u = +(argOf(args, 'Unit', 0) ?? 1); const c = +(argOf(args, 'Count', 1) ?? 1); this.e = moveBy(this.end(), u, c); if (this.e < this.s) this.s = this.e; return c; }
    m_movestart(args) { const u = +(argOf(args, 'Unit', 0) ?? 1); const c = +(argOf(args, 'Count', 1) ?? 1); this.s = moveBy(this.start(), u, c); if (this.s > this.e) this.e = this.s; return c; }
    m_move(args) { const u = +(argOf(args, 'Unit', 0) ?? 1); const c = +(argOf(args, 'Count', 1) ?? 1); const p = moveBy(c > 0 ? this.end() : this.start(), u, c); this.setRange(p, p); return c; }
    m_expand(args) { const u = +(argOf(args, 'Unit', 0) ?? 2); const [a, b] = unitBounds(this.start(), this.end(), u); this.setRange(a, b); return b - a; }
    m_setrange(args) { this.setRange(+argOf(args, 'Start', 0), +argOf(args, 'End', 1)); }
    m_inrange(args) { const o = argOf(args, 'Range', 0); return o.start() >= this.start() && o.end() <= this.end(); }
    m_copy() { try { navigator.clipboard.writeText(this.g_text()); } catch { /* */ } }
    m_cut() { this.m_copy(); this.m_delete([]); }
    m_paste() { return undefined; }
    m_calculate() { try { return Function('"use strict";return (' + this.g_text().replace(/[^0-9+\-*/(). ]/g, '') + ')')(); } catch { return 0; } }
    m_computestatistics(args) { return stats(this.g_text(), +(argOf(args, 'Statistic', 0) ?? 0)); }
    g_case() { return 0; } s_case(v) { const t = this.g_text(); const c = +v; const r = c === 1 ? t.toUpperCase() : c === 0 ? t.toLowerCase() : c === 2 ? t.replace(/(^|\s)(\S)/g, (_, a, ch) => a + ch.toUpperCase()) : t; if (r !== t) this.s_text(r); }
    g_listformat() { const R = this; return Object.assign(new H('ListFormat'), { m_applybulletdefault: () => { selectCp(R.start(), R.end()); editor.commands.toggleBulletList(); }, m_applynumberdefault: () => { selectCp(R.start(), R.end()); editor.commands.toggleOrderedList(); }, m_removenumbers: () => { selectCp(R.start(), R.end()); editor.commands.liftListItem?.('listItem'); }, g_liststring: () => '', g_listtype: () => 0 }); }
    g_bookmarks() { return ctx.doc.g_bookmarks(); }
    g_fields() { return Object.assign(new H('Fields'), { g_count: () => 0, m_update: () => { ctx.commands?.syncFields?.(); return 0; } }); }
    g_inlineshapes() { return Object.assign(new H('InlineShapes'), { g_count: () => { let n = 0; st().doc.nodesBetween(cpToPm(this.start()), cpToPm(this.end()), (x) => { if (x.type.name === 'image') n++; }); return n; } }); }
  }
  function stats(t, k) { const words = (t.match(/[\p{L}\p{N}]+(?:['’-][\p{L}\p{N}]+)*/gu) || []).length; return k === 0 ? words : k === 3 ? t.replace(/[\r\x07]/g, '').length : k === 5 ? t.replace(/[\s\x07]/g, '').length : k === 4 ? (t.match(/\r/g) || []).length : k === 1 ? (t.match(/\r/g) || []).length : k === 2 ? ctx.pages?.() || 1 : words; }
  function unitBounds(a, b, u) {
    const t = model().text;
    if (u === 6) return [0, t.length];
    if (u === 4) { const ps = parasIn(a, b); return ps.length ? [ps[0].start, ps[ps.length - 1].end] : [a, b]; }
    if (u === 2) { let s = a; while (s > 0 && /[\p{L}\p{N}_]/u.test(t[s - 1])) s--; let e = Math.max(b, a); while (e < t.length && /[\p{L}\p{N}_]/u.test(t[e])) e++; while (e < t.length && t[e] === ' ') e++; return [s, e]; }
    if (u === 3) { let s = a; while (s > 0 && !/[.!?\r]/.test(t[s - 1])) s--; while (t[s] === ' ') s++; let e = Math.max(b, a); while (e < t.length && !/[.!?\r]/.test(t[e])) e++; while (e < t.length && /[.!?]/.test(t[e])) e++; while (e < t.length && t[e] === ' ') e++; return [s, e]; }
    if (u === 15 || u === 12) { const m = model(); const c = m.cells.find((x) => x.start <= a && x.end >= a); if (c && u === 12) return [c.start, c.end]; }
    return [a, b];
  }
  function moveBy(p, u, c) {
    const t = model().text; let x = p; const n = Math.abs(c); const dir = Math.sign(c) || 1;
    for (let k = 0; k < n; k++) {
      if (u === 1) x += dir;
      else if (u === 2) { if (dir > 0) { while (x < t.length && /[\p{L}\p{N}_]/u.test(t[x])) x++; while (x < t.length && !/[\p{L}\p{N}_\r]/u.test(t[x])) x++; if (t[x] === '\r' && x === p) x++; } else { x--; while (x > 0 && !/[\p{L}\p{N}_]/u.test(t[x])) x--; while (x > 0 && /[\p{L}\p{N}_]/u.test(t[x - 1])) x--; } }
      else if (u === 4) { const ps = model().paras; if (dir > 0) { const q = ps.find((pp) => pp.start > x); x = q ? q.start : t.length; } else { const cur = ps.findIndex((pp) => pp.start <= x && pp.end > x); const q = ps[Math.max(0, (cur > 0 && ps[cur].start === x ? cur - 1 : cur))]; x = q ? q.start : 0; } }
      else if (u === 3) { const [, e] = unitBounds(x, x, 3); if (dir > 0) x = e; else { const [s] = unitBounds(Math.max(0, x - 1), Math.max(0, x - 1), 3); x = s; } }
      else if (u === 5) x = lineMove(x, dir);
      else if (u === 6) x = dir > 0 ? t.length : 0;
    }
    return Math.max(0, Math.min(t.length, x));
  }
  function lineMove(cp, dir) { try { const pm = cpToPm(cp); const c = view().coordsAtPos(pm); const y = dir > 0 ? c.bottom + (c.bottom - c.top) * 0.6 : c.top - (c.bottom - c.top) * 0.6; const hit = view().posAtCoords({ left: c.left, top: y }); return hit ? pmToCp(hit.pos) : cp; } catch { return cp; } }
  function lineBounds(cp) { try { const pm = cpToPm(cp); const c = view().coordsAtPos(pm); const r = view().dom.getBoundingClientRect(); const s = view().posAtCoords({ left: r.left + 2, top: (c.top + c.bottom) / 2 }); const e = view().posAtCoords({ left: r.right - 2, top: (c.top + c.bottom) / 2 }); return [s ? pmToCp(s.pos) : cp, e ? pmToCp(e.pos) : cp]; } catch { return [cp, cp]; } }
  function selectCp(a, b) { const from = cpToPm(a); const to = cpToPm(b); editor.commands.setTextSelection({ from, to }); }

  /* ---------- συλλογές ---------- */
  function coll(type, list, extra = {}) {
    const C = new H(type);
    Object.assign(C, { g_count: () => list().length, m_item: (args) => { const i = args[0]?.v; const L = list(); const it = typeof i === 'string' ? L.find((x) => lc(x.name) === lc(i)) : L[Math.round(+i) - 1]; if (!it) throw new VbaError('Το ζητούμενο μέλος της συλλογής δεν υπάρχει', 5941); return it.obj ? it.obj() : it; }, vbEach: () => list().map((x) => (x.obj ? x.obj() : x)), g_first: () => C.m_item([{ v: 1 }]), g_last: () => C.m_item([{ v: list().length }]), ...extra });
    return C;
  }
  function paraObj(p) {
    const R = new Range(p.start, p.end); const P = new H('Paragraph', 'Range');
    Object.assign(P, { g_range: () => R, g_format: () => pfOf(R), g_style: () => styleName(p.start), s_style: (v) => setStyle(R.start(), R.end(), v), g_alignment: () => pfOf(R).g_alignment(), s_alignment: (v) => pfOf(R).s_alignment(v), g_outlinelevel: () => pfOf(R).g_outlinelevel(),
      g_next: () => { const ps = model().paras; const i = ps.findIndex((x) => x.start >= R.end()); return i >= 0 ? paraObj(ps[i]) : null; }, g_previous: () => { const ps = model().paras.filter((x) => x.end <= R.start()); return ps.length ? paraObj(ps[ps.length - 1]) : null; },
      m_indent: () => pfOf(R).s_leftindent(pfOf(R).g_leftindent() + 36), m_outdent: () => pfOf(R).s_leftindent(Math.max(0, pfOf(R).g_leftindent() - 36)),
      g_spaceafter: () => pfOf(R).g_spaceafter(), s_spaceafter: (v) => pfOf(R).s_spaceafter(v), g_spacebefore: () => pfOf(R).g_spacebefore(), s_spacebefore: (v) => pfOf(R).s_spacebefore(v),
      g_leftindent: () => pfOf(R).g_leftindent(), s_leftindent: (v) => pfOf(R).s_leftindent(v), g_firstlineindent: () => pfOf(R).g_firstlineindent(), s_firstlineindent: (v) => pfOf(R).s_firstlineindent(v), g_keepwithnext: () => pfOf(R).g_keepwithnext(), s_keepwithnext: (v) => pfOf(R).s_keepwithnext(v),
      vbDefault: () => R.g_text(), m_select: () => R.m_select(), key: () => 'P' + p.pos });
    return P;
  }
  function paraColl(a, b) {
    const list = () => parasIn(a, b).map((p) => ({ obj: () => paraObj(p) }));
    return coll('Paragraphs', list, { m_add: (args) => { const r = argOf(args, 'Range', 0); const at = r ? r.start() : b; replaceText(at, at, '\r'); cache = null; const p = model().paras.find((x) => x.start >= at + 1) || model().paras[model().paras.length - 1]; return paraObj(p); } });
  }
  function unitColl(R, kind) {
    const list = () => { const t = model().text.slice(R.start(), R.end()); const base = R.start(); const out = []; const re = kind === 'char' ? /[\s\S]/gu : kind === 'word' ? /[\p{L}\p{N}_]+[ ]*|[^\p{L}\p{N}_\s][ ]*|\r|\x07/gu : /[^.!?\r]+[.!?]*[ ]*|\r/gu; let m; while ((m = re.exec(t))) out.push({ obj: () => new Range(base + m.index, base + m.index + m[0].length) }); return out; };
    return coll(kind === 'char' ? 'Characters' : kind === 'word' ? 'Words' : 'Sentences', list);
  }
  function tableObj(t) {
    const T = new H('Table'); const pos = t.pos; const node = () => st().doc.nodeAt(pos);
    const cellAt = (r, c) => { const m = model(); const tn = node(); let k = 0; let res = null; tn.forEach((row, ro, ri) => { row.forEach((cell, co, ci) => { const cpos = pos + 1 + ro + 1 + co; if (ri === r - 1 && ci === c - 1) res = m.cells.find((x) => x.pos === cpos); k++; }); }); if (!res) throw new VbaError('Το ζητούμενο κελί δεν υπάρχει', 5941); return res; };
    Object.assign(T, {
      g_rows: () => Object.assign(coll('Rows', () => { const out = []; node().forEach((row, ro, ri) => out.push({ obj: () => rowObj(ri + 1) })); return out; }), { m_add: () => { ctx.tableCmd?.(pos, 'addRowAfter'); cache = null; return rowObj(node().childCount); } }),
      g_columns: () => Object.assign(coll('Columns', () => { const out = []; node().firstChild.forEach(() => out.push({ obj: () => T })); return out; }), { m_add: () => { ctx.tableCmd?.(pos, 'addColumnAfter'); cache = null; } }),
      m_cell: (args) => { const c = cellAt(+argOf(args, 'Row', 0), +argOf(args, 'Column', 1)); const R = new Range(c.start, c.end); return Object.assign(new H('Cell', 'Range'), { g_range: () => R, vbDefault: () => R.g_text(), m_select: () => R.m_select(), g_shading: () => Object.assign(new H('Shading'), { s_backgroundpatterncolor: () => undefined }) }); },
      g_range: () => { const m = model(); const cs = m.cells.filter((x) => x.pos > pos && x.pos < pos + node().nodeSize); return new Range(cs[0]?.start ?? 0, cs[cs.length - 1]?.end ?? 0); },
      m_delete: () => { const n = node(); view().dispatch(st().tr.delete(pos, pos + n.nodeSize)); cache = null; ctx.dirty(); },
      m_select: () => T.g_range().m_select(), s_style: () => undefined, g_style: () => '', s_borders: () => undefined, g_borders: () => Object.assign(new H('Borders'), { s_enable: () => undefined, s_insidelinestyle: () => undefined, s_outsidelinestyle: () => undefined }),
      m_autofitwindow: () => undefined, m_autofitbehavior: () => undefined, m_sort: () => undefined,
    });
    function rowObj(ri) { const R = () => { const m = model(); let first = null; let last = null; node().child(ri - 1).forEach((cell, co) => { const cpos = pos + 1 + rowOff(ri - 1) + 1 + co; const c = m.cells.find((x) => x.pos === cpos); if (c) { first = first ?? c; last = c; } }); return new Range(first?.start ?? 0, last?.end ?? 0); }; return Object.assign(new H('Row'), { g_range: R, g_cells: () => coll('Cells', () => { const out = []; node().child(ri - 1).forEach((cell, co, ci) => out.push({ obj: () => T.m_cell([{ v: ri }, { v: ci + 1 }]) })); return out; }), m_delete: () => { ctx.tableCmd?.(pos, 'deleteRow', ri); cache = null; }, g_index: () => ri }); }
    function rowOff(i) { let o = 0; for (let k = 0; k < i; k++) o += node().child(k).nodeSize; return o; }
    return T;
  }
  function tableColl(a, b) {
    const list = () => model().tables.filter((t) => { const r = tableObj(t).g_range(); return a === 0 && b >= docLen() - 1 ? true : r.end() > a && r.start() < b; }).map((t) => ({ obj: () => tableObj(t) }));
    return coll('Tables', list, { m_add: (args) => {
      const r = argOf(args, 'Range', 0); const rows = Math.max(1, +argOf(args, 'NumRows', 1) || 1); const cols = Math.max(1, +argOf(args, 'NumColumns', 2) || 1);
      const S = st().schema; const cell = () => S.nodes.tableCell.create(null, S.nodes.paragraph.create()); const table = S.nodes.table.create(null, Array.from({ length: rows }, () => S.nodes.tableRow.create(null, Array.from({ length: cols }, cell))));
      const a = r ? r.start() : sel.start(); const b = r ? r.end() : a; const ps = parasIn(a, b); const tr = st().tr; let at;
      // όπως στο Word: ο πίνακας αντικαθιστά τις παραγράφους της περιοχής (ή μπαίνει πριν από την παράγραφο, αν η περιοχή είναι κενή)
      if (b > a && ps.length) { const first = ps[0]; const last = ps[ps.length - 1]; at = first.pos; const lastNode = st().doc.nodeAt(last.pos); tr.replaceWith(first.pos, last.pos + lastNode.nodeSize, table); }
      else { const p0 = ps[0] || model().paras[model().paras.length - 1]; at = p0 ? p0.pos : 0; tr.insert(at, table); }
      view().dispatch(tr); cache = null; ctx.dirty();
      const t = model().tables.find((x) => x.pos === at) || model().tables.find((x) => x.pos >= at); return tableObj(t);
    } });
  }
  function bookmarks() {
    const list = () => { const out = []; st().doc.descendants((n, pos) => { if (n.type.name === 'bookmark') { const cp = pmToCp(pos); out.push({ name: n.attrs.name, obj: () => Object.assign(new H('Bookmark', 'Name'), { g_name: () => n.attrs.name, g_range: () => new Range(cp, cp), m_delete: () => { view().dispatch(st().tr.delete(pos, pos + n.nodeSize)); cache = null; }, m_select: () => selectCp(cp, cp) }) }); } }); return out; };
    return coll('Bookmarks', list, { m_exists: (args) => list().some((x) => lc(x.name) === lc(argOf(args, 'Name', 0))), m_add: (args) => { const name = String(argOf(args, 'Name', 0)); const r = argOf(args, 'Range', 1) || sel; const pm = cpToPm(r.start()); const bm = st().schema.nodes.bookmark; if (bm) { view().dispatch(st().tr.insert(pm, bm.create({ name }))); cache = null; ctx.dirty(); } return undefined; } });
  }

  /* ---------- Selection ---------- */
  const sel = new Range(0, 0); sel.isSel = true; sel.vbType = 'Selection';
  sel.start = () => pmToCp(st().selection.from); sel.end = () => pmToCp(st().selection.to);
  sel.setRange = (a, b) => selectCp(Math.max(0, a), Math.max(a, b));
  Object.defineProperty(sel, 's', { get: () => sel.start(), set: (v) => sel.setRange(v, Math.max(v, sel.end())) });
  Object.defineProperty(sel, 'e', { get: () => sel.end(), set: (v) => sel.setRange(Math.min(sel.start(), v), v) });
  Object.assign(sel, {
    m_typetext(args) { const t = String(argOf(args, 'Text', 0) ?? ''); const a = sel.start(); const len = replaceText(a, sel.end(), t); selectCp(a + len, a + len); },
    m_typeparagraph() { sel.m_typetext([{ v: '\r' }]); },
    m_typebackspace() { const a = sel.start(); const b = sel.end(); if (a !== b) replaceText(a, b, ''); else if (a > 0) { replaceText(a - 1, a, ''); selectCp(a - 1, a - 1); } },
    m_homekey(args) { const u = +(argOf(args, 'Unit', 0) ?? 5); const ext = +(argOf(args, 'Extend', 1) ?? 0) === 1; const anchor = sel.end(); const p = u === 6 ? 0 : u === 4 ? unitBounds(sel.start(), sel.start(), 4)[0] : lineBounds(sel.start())[0]; if (ext) selectCp(p, anchor); else selectCp(p, p); return 1; },
    m_endkey(args) { const u = +(argOf(args, 'Unit', 0) ?? 5); const ext = +(argOf(args, 'Extend', 1) ?? 0) === 1; const anchor = sel.start(); let p = u === 6 ? docLen() - 1 : u === 4 ? unitBounds(sel.end(), sel.end(), 4)[1] - 1 : lineBounds(sel.end())[1]; p = Math.max(0, p); if (ext) selectCp(anchor, p); else selectCp(p, p); return 1; },
    m_moveright(args) { return moveSel(args, 1); }, m_moveleft(args) { return moveSel(args, -1); }, m_movedown(args) { return moveSel(args, 1, 5); }, m_moveup(args) { return moveSel(args, -1, 5); },
    m_wholestory() { selectCp(0, docLen() - 1); }, m_selectall() { selectCp(0, docLen() - 1); },
    m_collapse(args) { const d = +(argOf(args, 'Direction', 0) ?? 1); const p = d === 0 ? sel.end() : sel.start(); selectCp(p, p); },
    m_expand(args) { const u = +(argOf(args, 'Unit', 0) ?? 2); const [a, b] = unitBounds(sel.start(), sel.end(), u); selectCp(a, b); return b - a; },
    m_insertafter(args) { const t = String(argOf(args, 'Text', 0) ?? ''); const a = sel.start(); const e = sel.end(); const len = replaceText(e, e, t); selectCp(a, e + len); },
    m_insertbefore(args) { const t = String(argOf(args, 'Text', 0) ?? ''); const a = sel.start(); const e = sel.end(); const len = replaceText(a, a, t); selectCp(a, e + len); },
    s_text(v) { const a = sel.start(); const len = replaceText(a, sel.end(), String(v ?? '')); selectCp(a, a + len); },
    g_range: () => new Range(sel.start(), sel.end()),
    m_copy() { try { navigator.clipboard.writeText(sel.g_text()); } catch { /* */ } }, m_paste() { return undefined; },
    m_delete(args) { const a = sel.start(); const b = sel.end(); const cnt = +(argOf(args, 'Count', 1) ?? 1); if (a !== b) replaceText(a, b, ''); else replaceText(a, Math.min(docLen(), a + cnt), ''); selectCp(a, a); },
    g_type: () => (sel.start() === sel.end() ? 1 : 2),
    m_gotostart: () => selectCp(0, 0),
    m_goto(args) { const what = +(argOf(args, 'What', 0) ?? 1); const which = +(argOf(args, 'Which', 1) ?? 1); const cnt = +(argOf(args, 'Count', 2) ?? 1); const name = argOf(args, 'Name', 3); if (what === -1 && name) { const b = bookmarks().m_item([{ v: name }]); b.m_select(); return sel; } if (what === 1) { const ps = model().paras; const target = ps[Math.min(ps.length - 1, Math.max(0, cnt - 1) * 40)] || ps[0]; selectCp(target.start, target.start); } void which; return sel; },
  });
  function moveSel(args, dir, defUnit = 1) {
    const u = +(argOf(args, 'Unit', 0) ?? defUnit); const c = +(argOf(args, 'Count', 1) ?? 1) * dir; const ext = +(argOf(args, 'Extend', 2) ?? 0) === 1;
    const { from, to, anchor, head } = st().selection; const a = pmToCp(anchor); const h = pmToCp(head);
    if (!ext && from !== to && (u === 1)) { const p = dir > 0 ? pmToCp(to) : pmToCp(from); selectCp(p, p); return 1; }
    const nh = moveBy(h, u, c); if (ext) { const af = cpToPm(a); const hf = cpToPm(nh); editor.commands.setTextSelection({ from: af, to: hf }); } else selectCp(nh, nh); return Math.abs(c);
  }
  live.delete(sel);

  /* ---------- Document / Application ---------- */
  const D = new H('Document', 'Name');
  Object.assign(D, {
    g_content: () => new Range(0, docLen()), m_range: (args) => { const a = argOf(args, 'Start', 0); const b = argOf(args, 'End', 1); return new Range(a === undefined ? 0 : +a, b === undefined ? docLen() : +b); },
    g_paragraphs: () => paraColl(0, docLen()), g_words: () => unitColl(new Range(0, docLen()), 'word'), g_characters: () => unitColl(new Range(0, docLen()), 'char'), g_sentences: () => unitColl(new Range(0, docLen()), 'sentence'),
    g_tables: () => tableColl(0, docLen()), g_bookmarks: () => bookmarks(), g_name: () => ctx.docName(), g_fullname: () => ctx.docPath() || ctx.docName(), g_path: () => (ctx.docPath() || '').replace(/[\\/][^\\/]*$/, ''),
    g_saved: () => !ctx.isDirty(), s_saved: (v) => ctx.setSaved(!!v), m_save: () => ctx.save(), m_saveas: () => ctx.saveAs(), m_saveas2: () => ctx.saveAs(), m_printout: () => ctx.print(), m_close: () => undefined, m_activate: () => undefined,
    m_undo: (args) => { const n = +(argOf(args, 'Times', 0) ?? 1); for (let i = 0; i < n; i++) editor.commands.undo(); cache = null; return true; }, m_redo: (args) => { const n = +(argOf(args, 'Times', 0) ?? 1); for (let i = 0; i < n; i++) editor.commands.redo(); cache = null; return true; },
    m_select: () => selectCp(0, docLen() - 1), m_computestatistics: (args) => stats(model().text, +(argOf(args, 'Statistic', 0) ?? 0)),
    g_fields: () => Object.assign(new H('Fields'), { g_count: () => 0, m_update: () => { ctx.commands?.syncFields?.(); return 0; } }),
    m_builtindocumentproperties: (args) => { const n = String(argOf(args, 'Index', 0) ?? ''); const map = { title: 'title', subject: 'subject', author: 'author', keywords: 'keywords', comments: 'comments', company: 'company', category: 'category' }; const key = map[lc(n)] || lc(n); return Object.assign(new H('DocumentProperty', 'Value'), { g_value: () => ctx.prop(key), s_value: (v) => ctx.setProp(key, String(v)), g_name: () => n }); },
    g_inlineshapes: () => new Range(0, docLen()).g_inlineshapes(), g_shapes: () => Object.assign(new H('Shapes'), { g_count: () => 0 }),
    g_trackrevisions: () => ctx.tracking(), s_trackrevisions: (v) => ctx.setTracking(!!v),
    g_revisions: () => Object.assign(new H('Revisions'), { g_count: () => ctx.revisionCount(), m_acceptall: () => ctx.commands?.acceptAll?.(), m_rejectall: () => ctx.commands?.rejectAll?.() }),
    g_comments: () => Object.assign(new H('Comments'), { g_count: () => ctx.commentCount() }),
    g_styles: () => coll('Styles', () => []), g_application: () => App, g_parent: () => App,
    g_readonly: () => false, g_type: () => 0, g_selection: () => sel,
  });
  const docs = coll('Documents', () => [{ name: ctx.docName(), obj: () => D }], { m_add: () => { throw new VbaError('Η δημιουργία νέου εγγράφου από μακροεντολή δεν υποστηρίζεται.', 4198); }, m_open: () => { throw new VbaError('Το άνοιγμα αρχείων από μακροεντολή δεν επιτρέπεται για λόγους ασφαλείας.', 70); } });
  const App = new H('Application', 'Name');
  Object.assign(App, {
    g_activedocument: () => D, g_selection: () => sel, g_documents: () => docs, g_name: () => 'Microsoft Word', g_version: () => '16.0', g_build: () => '16.0', g_username: () => ctx.userName(), s_username: () => undefined,
    g_screenupdating: () => true, s_screenupdating: () => undefined, g_displayalerts: () => 0, s_displayalerts: () => undefined, s_statusbar: (v) => ctx.status(String(v)), g_statusbar: () => '',
    m_run: (args) => ctx.runMacro(String(argOf(args, 'MacroName', 0)), args.slice(1).map((a) => a.v)), m_quit: () => undefined, m_screenrefresh: () => undefined, g_options: () => Object.assign(new H('Options'), {}), g_path: () => '', g_pathseparator: () => '\\',
    g_wordbasic: () => { throw new VbaError('Το WordBasic δεν υποστηρίζεται.', 438); }, g_application: () => App,
    m_inchestopoints: (args) => +argOf(args, 'Inches', 0) * 72, m_centimeterstopoints: (args) => +argOf(args, 'Centimeters', 0) * 28.3465, m_millimeterstopoints: (args) => +argOf(args, 'Millimeters', 0) * 2.83465, m_pointstocentimeters: (args) => +argOf(args, 'Points', 0) / 28.3465, m_pointstoinches: (args) => +argOf(args, 'Points', 0) / 72,
  });
  ctx.doc = D;
  return {
    App, D, sel,
    global(n, args) {
      const k = lc(n);
      if (k in CONSTS) return CONSTS[k];
      if (/^(application|word)$/.test(k)) return App;
      if (k === 'activedocument' || k === 'thisdocument') return D;
      if (k === 'selection') return sel;
      if (k === 'documents') return args.length ? docs.m_item(args) : docs;
      const m = App['m_' + k]; if (typeof m === 'function') return m.call(App, args);
      return NOPE;
    },
    invalidate() { cache = null; },
  };
}
