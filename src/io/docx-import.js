// Μετατροπή .docx (Office Open XML / ECMA-376) σε HTML για τον επεξεργαστή.
// Γραμμένο από την αρχή — διαβάζει απευθείας το XML του αρχείου.
import JSZip from 'jszip';
import { readDocProps } from './docprops.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const V = 'urn:schemas-microsoft-com:vml';

const HIGHLIGHT = {
  yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000',
  darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff',
};

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
import { chartSvg2 } from '../graphics/chart.js';
/** Γράφημα του Word (word/charts/chartN.xml) → προδιαγραφή γραφήματος του DOC. */
export function chartSpecFromXml(xml) {
  try {
    const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'; const AA = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const d = new DOMParser().parseFromString(xml, 'application/xml'); const q = (el, n) => el?.getElementsByTagNameNS(C, n)[0]; const qa = (el, n) => (el ? [...el.getElementsByTagNameNS(C, n)] : []);
    const val = (el) => el?.getAttribute('val');
    const pts = (el) => { if (!el) return []; const out = []; for (const pt of qa(el, 'pt')) out[+pt.getAttribute('idx')] = q(pt, 'v')?.textContent ?? ''; const cnt = +val(q(el, 'ptCount')) || out.length; return Array.from({ length: cnt }, (_, i) => out[i] ?? ''); };
    const plot = q(d, 'plotArea'); if (!plot) return null;
    const kinds = [...plot.children].filter((e) => /Chart$/.test(e.localName));
    if (!kinds.length) return null;
    const title = [...(q(q(d, 'chart'), 'title')?.getElementsByTagNameNS(AA, 't') || [])].map((t) => t.textContent).join('') || '';
    const lp = val(q(q(d, 'legend'), 'legendPos')); const legend = !q(d, 'legend') ? 'none' : lp === 'r' ? 'right' : lp === 't' ? 'top' : 'bottom';
    let labels = []; const series = []; let type = 'column';
    kinds.forEach((k, ki) => {
      const name = k.localName; const grouping = val(q(k, 'grouping')) || 'clustered';
      let t = name === 'barChart' ? (val(q(k, 'barDir')) === 'bar' ? (grouping === 'stacked' ? 'stackedBar' : grouping === 'percentStacked' ? 'stacked100Bar' : 'bar') : (grouping === 'stacked' ? 'stacked' : grouping === 'percentStacked' ? 'stacked100' : 'column'))
        : name === 'lineChart' ? 'line' : name === 'areaChart' ? (grouping === 'stacked' ? 'stackedArea' : 'area') : name === 'pieChart' || name === 'pie3DChart' ? 'pie' : name === 'doughnutChart' ? 'doughnut'
          : name === 'radarChart' ? (val(q(k, 'radarStyle')) === 'filled' ? 'radarFilled' : 'radar') : name === 'scatterChart' ? 'scatter' : name === 'bubbleChart' ? 'bubble' : name === 'stockChart' ? 'stock' : name === 'bar3DChart' ? 'column' : name === 'line3DChart' ? 'line' : 'column';
      if (ki === 0) type = t;
      for (const sr of qa(k, 'ser').filter((x) => x.parentNode === k)) {
        const nm = pts(q(q(sr, 'tx'), 'strCache'))[0] || q(sr, 'tx')?.textContent?.trim() || `Σειρά ${series.length + 1}`;
        if (t === 'scatter' || t === 'bubble') {
          const xs = pts(q(q(sr, 'xVal'), 'numCache') || q(q(sr, 'xVal'), 'strCache')).map(Number); const ys = pts(q(q(sr, 'yVal'), 'numCache')).map(Number);
          if (!series.length) series.push({ name: 'Χ', values: xs }); series.push({ name: nm, values: ys });
          if (t === 'bubble') series.push({ name: nm + ' (μέγεθος)', values: pts(q(q(sr, 'bubbleSize'), 'numCache')).map(Number) });
          continue;
        }
        const cats = pts(q(q(sr, 'cat'), 'strCache') || q(q(sr, 'cat'), 'numCache')); if (cats.length > labels.length) labels = cats;
        const s = { name: nm, values: pts(q(q(sr, 'val'), 'numCache')).map((v) => (v === '' ? 0 : +v)) };
        if (ki > 0 && name === 'lineChart') { s.kind = 'line'; type = 'combo'; }
        series.push(s);
      }
    });
    if (type === 'stock') { /* σειρές: (Άνοιγμα), Υψηλή, Χαμηλή, Κλείσιμο */ }
    const showVal = qa(plot, 'showVal').some((e) => val(e) === '1');
    return { type, title, labels: labels.length ? labels : series[0]?.values.map((_, i) => String(i + 1)) || [], series, legend, dataLabels: showVal, palette: 'office', style: 'flat', gridlines: true };
  } catch (e) { console.warn('chart import', e); return null; }
}
const kids = (el, local) => (el ? Array.from(el.childNodes).filter((n) => n.nodeType === 1 && (!local || n.localName === local)) : []);
const kid = (el, local) => kids(el, local)[0] || null;
/** Ενσωματωμένο w:sdt → στοιχείο ελέγχου περιεχομένου του DOC (ή null για να διαβαστεί ως απλό περιεχόμενο). */
function sdtToCc(n) {
  const pr = kid(n, 'sdtPr'); if (!pr) return null; const content = kid(n, 'sdtContent');
  if (content && kids(content).some((c) => ['p', 'tbl', 'tr', 'tc'].includes(c.localName))) return null;
  const has = (l) => pr.getElementsByTagNameNS('*', l)[0] || null;
  const text = content ? Array.from(content.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join('') : '';
  const ph = !!kid(pr, 'showingPlcHdr');
  const lock = wAttr(kid(pr, 'lock'), 'val') || '';
  const base = { title: wAttr(kid(pr, 'alias'), 'val') || '', tag: wAttr(kid(pr, 'tag'), 'val') || '', lockDel: /sdtLocked|sdtContentLocked/.test(lock), lockEdit: /contentLocked|sdtContentLocked/.test(lock) };
  const items = (el) => kids(el, 'listItem').map((li) => ({ t: wAttr(li, 'displayText') || wAttr(li, 'value') || '', v: wAttr(li, 'value') || wAttr(li, 'displayText') || '' }));
  const val = (it) => (it.find((i) => i.t === text) || {}).v ?? text;
  let el;
  if ((el = has('checkbox'))) { const c = el.getElementsByTagNameNS('*', 'checked')[0]; const v = c?.getAttributeNS(el.namespaceURI, 'val') ?? c?.getAttribute('w14:val'); return { ...base, type: 'checkbox', checked: v === '1' || v === 'true' }; }
  if ((el = kid(pr, 'dropDownList'))) { const it = items(el); return { ...base, type: 'dropdown', items: it, value: ph ? '' : val(it) }; }
  if ((el = kid(pr, 'comboBox'))) { const it = items(el); return { ...base, type: 'combo', items: it, value: ph ? '' : val(it) }; }
  if ((el = kid(pr, 'date'))) { const fd = wAttr(el, 'fullDate'); return { ...base, type: 'date', fmt: wAttr(kid(el, 'dateFormat'), 'val') || 'd/M/yyyy', value: ph ? '' : (fd ? new Date(fd).toISOString() : text) }; }
  if (kid(pr, 'picture')) return null; // η εικόνα διαβάζεται ως κανονική εικόνα
  if (kid(pr, 'docPartObj')) return null; // π.χ. πίνακας περιεχομένων, αριθμοί σελίδων
  if (kid(pr, 'docPartList')) return { ...base, type: 'gallery', value: '' };
  if (kid(pr, 'text')) return { ...base, type: 'text', value: ph ? '' : text, ...(ph && text ? { placeholder: text } : {}) };
  if (kid(pr, 'richText') || base.title || base.tag || ph) return { ...base, type: 'rich', value: ph ? '' : text, ...(ph && text ? { placeholder: text } : {}) };
  return null;
}
const wAttr = (el, name) => (el ? el.getAttributeNS(W, name) ?? el.getAttribute('w:' + name) : null);
const onOff = (el) => {
  if (!el) return null;
  const v = wAttr(el, 'val');
  return !(v === '0' || v === 'false' || v === 'off' || v === 'none');
};

function parseXml(str) { return new DOMParser().parseFromString(str, 'application/xml'); }

function mimeOf(path) {
  const ext = path.split('.').pop().toLowerCase();
  return { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/emf', wmf: 'image/wmf' }[ext] || 'application/octet-stream';
}

function bytesToB64(u8) {
  let s = '';
  for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000));
  return btoa(s);
}

// OMML (εξισώσεις Word) → LaTeX
function ommlToLatex(el) {
  const k = (e, name) => (e ? Array.from(e.childNodes).find((x) => x.nodeType === 1 && x.localName === name) : null);
  const conv = (e) => {
    if (!e) return '';
    let out = '';
    for (const c of Array.from(e.childNodes).filter((x) => x.nodeType === 1)) {
      switch (c.localName) {
        case 'r': out += Array.from(c.childNodes).filter((x) => x.localName === 't').map((x) => x.textContent).join(''); break;
        case 'f': out += `\\frac{${conv(k(c, 'num'))}}{${conv(k(c, 'den'))}}`; break;
        case 'rad': { const d = conv(k(c, 'deg')); out += d ? `\\sqrt[${d}]{${conv(k(c, 'e'))}}` : `\\sqrt{${conv(k(c, 'e'))}}`; break; }
        case 'sSup': out += `{${conv(k(c, 'e'))}}^{${conv(k(c, 'sup'))}}`; break;
        case 'sSub': out += `{${conv(k(c, 'e'))}}_{${conv(k(c, 'sub'))}}`; break;
        case 'sSubSup': out += `{${conv(k(c, 'e'))}}_{${conv(k(c, 'sub'))}}^{${conv(k(c, 'sup'))}}`; break;
        case 'nary': {
          const chr = k(k(c, 'naryPr'), 'chr')?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/math', 'val') || k(k(c, 'naryPr'), 'chr')?.getAttribute('m:val') || '∫';
          const op = chr === '∑' ? '\\sum' : chr === '∏' ? '\\prod' : '\\int';
          const sub = conv(k(c, 'sub')); const sup = conv(k(c, 'sup'));
          out += `${op}${sub ? `_{${sub}}` : ''}${sup ? `^{${sup}}` : ''} ${conv(k(c, 'e'))}`; break;
        }
        case 'd': out += `(${Array.from(c.childNodes).filter((x) => x.localName === 'e').map(conv).join(', ')})`; break;
        default: out += conv(c);
      }
    }
    return out;
  };
  return conv(el);
}

export async function docxToHtml(arrayBuffer) {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const read = async (p) => (zip.file(p) ? zip.file(p).async('string') : null);

  const docXml = await read('word/document.xml');
  if (!docXml) throw new Error('Το αρχείο δεν είναι έγκυρο .docx');
  const doc = parseXml(docXml);

  // relationships
  const rels = {};
  const relXml = await read('word/_rels/document.xml.rels');
  if (relXml) {
    for (const r of parseXml(relXml).getElementsByTagName('Relationship')) {
      rels[r.getAttribute('Id')] = { target: r.getAttribute('Target'), mode: r.getAttribute('TargetMode') };
    }
  }

  // styles: id -> {heading level, name, rPr, pPr, basedOn}
  // γραμματοσειρές θέματος (minor/major) για rFonts με asciiTheme/hAnsiTheme
  const themeFonts = { minor: 'Calibri', major: 'Calibri Light' };
  try {
    const tx = await read('word/theme/theme1.xml');
    if (tx) { const td = parseXml(tx); const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'; for (const k of ['minor', 'major']) { const el = td.getElementsByTagNameNS(A, k + 'Font')[0]; const lat = el && [...el.children].find((c) => c.localName === 'latin'); const tf = lat?.getAttribute('typeface'); if (tf) themeFonts[k] = tf; } }
  } catch { /* */ }
  const styles = {};
  let docFont = 'Calibri'; let docSize = 11;
  let defaultRun = {}; let pPrDefault = null; let defaultParaStyle = 'Normal';
  const stylesXml = await read('word/styles.xml');
  if (stylesXml) {
    const sd = parseXml(stylesXml);
    const rPrDefault = sd.getElementsByTagNameNS(W, 'rPrDefault')[0];
    if (rPrDefault) defaultRun = runProps(kid(rPrDefault, 'rPr'), null);
    pPrDefault = kid(sd.getElementsByTagNameNS(W, 'pPrDefault')[0], 'pPr');
    for (const s of sd.getElementsByTagNameNS(W, 'style')) if (wAttr(s, 'type') === 'paragraph' && /^(1|true|on)$/.test(wAttr(s, 'default') || '')) defaultParaStyle = wAttr(s, 'styleId');
    for (const s of sd.getElementsByTagNameNS(W, 'style')) {
      const id = wAttr(s, 'styleId');
      const name = (wAttr(kid(s, 'name'), 'val') || '').toLowerCase();
      const outline = wAttr(kid(kid(s, 'pPr'), 'outlineLvl'), 'val');
      let level = null;
      const m = name.match(/^heading\s*(\d)$/) || (id || '').match(/^Heading(\d)$/i);
      if (m) level = +m[1];
      else if (outline != null && +outline < 6) level = +outline + 1;
      styles[id] = {
        name, level, type: wAttr(s, 'type'),
        title: name === 'title' || id === 'Title',
        basedOn: wAttr(kid(s, 'basedOn'), 'val'),
        rPr: kid(s, 'rPr'), pPr: kid(s, 'pPr'),
      };
    }
  }

  // numbering: numId -> ilvl -> 'ul' | 'ol'
  const numbering = {};
  const numXml = await read('word/numbering.xml');
  if (numXml) {
    const nd = parseXml(numXml);
    const abstract = {};
    for (const an of nd.getElementsByTagNameNS(W, 'abstractNum')) {
      const lv = {};
      for (const l of kids(an, 'lvl')) {
        const fmt = wAttr(kid(l, 'numFmt'), 'val');
        lv[wAttr(l, 'ilvl')] = fmt === 'bullet' || fmt === 'none' ? 'ul' : ({ lowerLetter: 'ol|a', upperLetter: 'ol|A', lowerRoman: 'ol|i', upperRoman: 'ol|I' }[fmt] || 'ol');
      }
      abstract[wAttr(an, 'abstractNumId')] = lv;
    }
    for (const n of nd.getElementsByTagNameNS(W, 'num')) {
      numbering[wAttr(n, 'numId')] = abstract[wAttr(kid(n, 'abstractNumId'), 'val')] || {};
    }
  }

  // σχόλια
  const comments = {};
  const comXml = await read('word/comments.xml');
  if (comXml) {
    for (const c of parseXml(comXml).getElementsByTagNameNS(W, 'comment')) {
      const text = Array.from(c.getElementsByTagNameNS(W, 'p')).map((p) => Array.from(p.getElementsByTagNameNS(W, 't')).map((t) => t.textContent).join('')).join('\n');
      // απαντήσεις που έγραψε το DOC ως «↳ Όνομα (ημερομηνία): κείμενο»
      const lines = text.split('\n'); const main = []; const replies = []; let resolved = false; if (lines[0] === '[Επιλύθηκε]') { resolved = true; lines.shift(); }
      for (const l of lines) { const m = l.match(/^↳ ([^:(]+?)(?: \(([^)]*)\))?: (.*)$/); if (m) replies.push({ author: m[1].trim(), date: m[2] || '', text: m[3] }); else main.push(l); }
      comments[wAttr(c, 'id')] = { author: wAttr(c, 'author') || '', date: wAttr(c, 'date') || '', text: main.join('\n'), replies, resolved };
    }
    // απαντήσεις του Word (commentsExtended: paraIdParent) → νήματα
    const ext = await read('word/commentsExtended.xml');
    if (ext) {
      const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
      const paraOf = {}; for (const c of parseXml(comXml).getElementsByTagNameNS(W, 'comment')) { const ps = c.getElementsByTagNameNS(W, 'p'); const last = ps[ps.length - 1]; const pid = last?.getAttributeNS('http://schemas.microsoft.com/office/word/2010/wordml', 'paraId'); if (pid) paraOf[pid] = wAttr(c, 'id'); }
      for (const e of parseXml(ext).getElementsByTagNameNS(W15, 'commentEx')) {
        const pid = e.getAttributeNS(W15, 'paraId'); const parent = e.getAttributeNS(W15, 'paraIdParent'); const done = e.getAttributeNS(W15, 'done') === '1';
        const id = paraOf[pid]; if (!id || !comments[id]) continue;
        if (done) comments[id].resolved = true;
        if (parent && paraOf[parent] && comments[paraOf[parent]]) { const p = comments[paraOf[parent]]; p.replies = [...(p.replies || []), { author: comments[id].author, date: comments[id].date, text: comments[id].text }]; comments[id].isReply = true; }
      }
    }
  }
  // υποσημειώσεις
  const footnotes = {};
  const fnXml = await read('word/footnotes.xml');
  if (fnXml) {
    for (const f of parseXml(fnXml).getElementsByTagNameNS(W, 'footnote')) {
      const t = wAttr(f, 'type');
      if (t === 'separator' || t === 'continuationSeparator' || t === 'continuationNotice') continue;
      footnotes[wAttr(f, 'id')] = Array.from(f.getElementsByTagNameNS(W, 'p')).map((p) => Array.from(p.getElementsByTagNameNS(W, 't')).map((x) => x.textContent).join('')).join(' ').trim();
    }
  }
  const endnotes = {};
  const enXml = await read('word/endnotes.xml');
  if (enXml) {
    for (const f of parseXml(enXml).getElementsByTagNameNS(W, 'endnote')) {
      const t = wAttr(f, 'type'); if (t === 'separator' || t === 'continuationSeparator' || t === 'continuationNotice') continue;
      endnotes[wAttr(f, 'id')] = Array.from(f.getElementsByTagNameNS(W, 'p')).map((p) => Array.from(p.getElementsByTagNameNS(W, 't')).map((x) => x.textContent).join('')).join(' ').trim();
    }
  }

  // κεφαλίδα / υποσέλιδο → {left, right} (απλό κείμενο, {page} / {total} για αριθμούς)
  /** Κεφαλίδα/υποσέλιδο → {left, center, right} με μορφοποίηση (HTML), εικόνες και {page}/{total}. type: default|first|even */
  const escH = (t) => String(t).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  async function headerFooter(sect, kind, type = 'default') {
    if (!sect) return null;
    const refs = kids(sect, kind + 'Reference');
    const ref = type === 'default' ? (refs.find((r) => (wAttr(r, 'type') || 'default') === 'default') || null) : refs.find((r) => wAttr(r, 'type') === type);
    if (!ref) return null;
    const rid = ref.getAttributeNS(R, 'id') || ref.getAttribute('r:id');
    const rel = rels[rid]; if (!rel) return null;
    const path = 'word/' + rel.target.replace(/^\/?(word\/)?/, '');
    const xml = await read(path); if (!xml) return null;
    const hd = parseXml(xml);
    // σχέσεις της κεφαλίδας (εικόνες)
    const hrels = {}; const rx = await read(path.replace(/([^/]+)$/, '_rels/$1.rels'));
    if (rx) for (const r of parseXml(rx).getElementsByTagName('Relationship')) hrels[r.getAttribute('Id')] = r.getAttribute('Target');
    const imgOf = async (id) => { const t = hrels[id]; if (!t) return null; const ip = 'word/' + t.replace(/^\/?(word\/)?/, ''); const f = zip.file(ip); if (!f) return null; const mime = mimeOf(ip); if (/emf|wmf|tiff/.test(mime)) return null; return `data:${mime};base64,${bytesToB64(await f.async('uint8array'))}`; };
    const slots = { left: [], center: [], right: [] }; let any = false;
    for (const p of hd.getElementsByTagNameNS(W, 'p')) {
      if (p.parentNode && p.parentNode.localName === 'txbxContent') continue;
      const parts = ['']; let inInstr = false; let instr = '';
      const fmtRun = (r, html) => { const rp = kid(r, 'rPr'); if (!rp) return html; let o = html; if (kid(rp, 'b') && wAttr(kid(rp, 'b'), 'val') !== '0' && wAttr(kid(rp, 'b'), 'val') !== 'false') o = `<b>${o}</b>`; if (kid(rp, 'i') && wAttr(kid(rp, 'i'), 'val') !== '0') o = `<i>${o}</i>`; if (kid(rp, 'u') && wAttr(kid(rp, 'u'), 'val') !== 'none') o = `<u>${o}</u>`; const c = wAttr(kid(rp, 'color'), 'val'); const sz = wAttr(kid(rp, 'sz'), 'val'); const st = [c && c !== 'auto' && c !== '666666' ? `color:#${c}` : '', sz && +sz !== 18 ? `font-size:${+sz / 2}pt` : ''].filter(Boolean).join(';'); return st ? `<span style="${st}">${o}</span>` : o; };
      const walk = async (el, run) => {
        for (const c of kids(el)) {
          const ln = c.localName;
          if (ln === 'fldSimple') { const ins = (wAttr(c, 'instr') || '').trim().toUpperCase(); parts[parts.length - 1] += ins.startsWith('PAGE') ? '{page}' : ins.startsWith('NUMPAGES') ? '{total}' : ins.startsWith('SECTIONPAGES') ? '{sectionpages}' : ins.startsWith('SECTION') ? '{section}' : escH(c.textContent); }
          else if (ln === 'fldChar') { const t = wAttr(c, 'fldCharType'); if (t === 'begin') { inInstr = true; instr = ''; } else if (t === 'separate') { const u = instr.trim().toUpperCase(); const tok = u.startsWith('PAGE') ? '{page}' : u.startsWith('NUMPAGES') ? '{total}' : u.startsWith('SECTIONPAGES') ? '{sectionpages}' : u.startsWith('SECTION') ? '{section}' : null; if (tok) { parts[parts.length - 1] += tok; inInstr = 'skip'; } else inInstr = false; } else if (t === 'end') inInstr = false; }
          else if (ln === 'instrText') instr += c.textContent;
          else if (ln === 't') { if (!inInstr) c.textContent.split('\t').forEach((seg, k) => { if (k) parts.push(''); if (seg) parts[parts.length - 1] += fmtRun(run || c.parentNode, escH(seg)); }); }
          else if (ln === 'tab') { if (!inInstr) parts.push(''); }
          else if (ln === 'br') { if (!inInstr) parts[parts.length - 1] += '<br>'; }
          else if (ln === 'drawing' || ln === 'pict') { const blip = c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'blip')[0]; const id = blip?.getAttributeNS(R, 'embed') || c.getElementsByTagNameNS('urn:schemas-microsoft-com:vml', 'imagedata')[0]?.getAttributeNS(R, 'id'); const src = id && (await imgOf(id)); const ext = c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', 'extent')[0]; const h = ext ? Math.round(+ext.getAttribute('cy') / 9525) : 40; if (src) parts[parts.length - 1] += `<img src="${src}" style="height:${Math.min(h, 120)}px">`; }
          else if (['r', 'hyperlink', 'sdt', 'sdtContent', 'smartTag', 'ins', 'AlternateContent', 'Choice'].includes(ln)) await walk(c, ln === 'r' ? c : run);
        }
      };
      await walk(p, null);
      const ps = parts.map((x) => x.trim()); if (!ps.some((x) => x.replace(/<br>/g, '').trim())) continue;
      any = true; const jc = wAttr(kid(kid(p, 'pPr'), 'jc'), 'val');
      const tabKinds = kids(kid(kid(p, 'pPr'), 'tabs'), 'tab').map((t) => wAttr(t, 'val'));
      if (ps.length >= 3) { slots.left.push(ps[0]); slots.center.push(ps[1]); slots.right.push(ps.slice(2).join(' ')); }
      else if (ps.length === 2 && tabKinds[0] === 'center') { slots.left.push(ps[0]); slots.center.push(ps[1]); }
      else if (ps.length === 2) { slots.left.push(ps[0]); slots.right.push(ps[1]); }
      else if (jc === 'center') slots.center.push(ps[0]);
      else if (jc === 'right' || jc === 'end') slots.right.push(ps[0]);
      else slots.left.push(ps[0]);
    }
    if (!any) return { left: '', right: '' };
    const j = (a) => a.filter(Boolean).join('<br>');
    const o = { left: j(slots.left), right: j(slots.right) }; if (slots.center.length) o.center = j(slots.center);
    // απλό κείμενο όταν δεν υπάρχει μορφοποίηση (συμβατότητα με παλιές εκδόσεις)
    for (const k of Object.keys(o)) if (!/<[a-z]/i.test(o[k])) o[k] = o[k].replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
    return o;
  }
  /** Ιδιότητες ενότητας για το DOC (προσανατολισμός, μέγεθος, αρίθμηση, κατακόρυφη στοίχιση, κεφαλίδες). */
  async function sectProps(sp, base) {
    if (!sp) return {};
    const o = {}; const pgSz = kid(sp, 'pgSz');
    if (pgSz) { const land = wAttr(pgSz, 'orient') === 'landscape' || +wAttr(pgSz, 'w') > +wAttr(pgSz, 'h'); const bl = base && (base.landscape || base.w > base.h); if (land !== !!bl) o.orientation = land ? 'landscape' : 'portrait'; }
    const pn = kid(sp, 'pgNumType'); if (pn) { if (wAttr(pn, 'start') != null) o.pgStart = +wAttr(pn, 'start'); const f = wAttr(pn, 'fmt'); if (f) o.pgFmt = f === 'decimal' ? null : f; }
    const va = wAttr(kid(sp, 'vAlign'), 'val'); if (va && va !== 'top') o.vAlign = va;
    if (kid(sp, 'titlePg') && wAttr(kid(sp, 'titlePg'), 'val') !== '0') o.firstDiff = true;
    const cols = +(wAttr(kid(sp, 'cols'), 'num') || 1); if (cols > 1) o.cols = cols;
    const hf = {};
    for (const kind of ['header', 'footer']) for (const [t, slot] of [['default', kind], ['first', kind + 'First'], ['even', kind + 'Even']]) { const v = await headerFooter(sp, kind, t); if (v) hf[slot] = v; }
    if (Object.keys(hf).length) o.hf = hf;
    return o;
  }
  const SECT_TYPE = { nextPage: 'nextPage', evenPage: 'evenPage', oddPage: 'oddPage', continuous: 'continuous', nextColumn: 'continuous' };

  // images
  const imageCache = {};
  async function imageSrc(rid) {
    const rel = rels[rid];
    if (!rel) return null;
    if (rel.mode === 'External') return rel.target;
    if (imageCache[rid]) return imageCache[rid];
    let p = rel.target.replace(/^\//, '');
    if (!p.startsWith('word/')) p = 'word/' + p;
    const f = zip.file(p);
    if (!f) return null;
    const mime = mimeOf(p);
    const data = await f.async('uint8array');
    if (mime === 'image/emf' || mime === 'image/wmf') { const { metafileToSvg } = await import('./metafile.js'); const r = await metafileToSvg(data, mime === 'image/emf' ? 'emf' : 'wmf'); return (imageCache[rid] = r ? r.src : null); }
    if (mime === 'image/tiff') return null; // δεν εμφανίζεται σε browser
    return (imageCache[rid] = `data:${mime};base64,${bytesToB64(data)}`);
  }

  function styleChainRPr(styleId) {
    const chain = [];
    let s = styles[styleId]; let guard = 0;
    while (s && guard++ < 10) { if (s.rPr) chain.unshift(s.rPr); s = styles[s.basedOn]; }
    return chain;
  }

  function runProps(rPr, base) {
    const p = { ...(base || {}) };
    if (!rPr) return p;
    for (const c of kids(rPr)) {
      switch (c.localName) {
        case 'b': p.b = onOff(c); break;
        case 'i': p.i = onOff(c); break;
        case 'u': { const v = wAttr(c, 'val') || 'single'; p.u = v !== 'none'; p.ul = { double: 'double', thick: 'thick', dotted: 'dotted', dottedHeavy: 'dotted', dash: 'dashed', dashLong: 'dashed', dashedHeavy: 'dashed', wave: 'wavy', wavyHeavy: 'wavy', wavyDouble: 'wavy' }[v] || null; break; }
        case 'strike': p.s = onOff(c); break;
        case 'dstrike': p.ds = onOff(c); break;
        case 'smallCaps': p.sc = onOff(c); break;
        case 'spacing': { const v = +wAttr(c, 'val'); if (v) p.ls = v / 20; break; }
        case 'shadow': p.fx = onOff(c) ? 'shadow' : p.fx; break;
        case 'outline': p.fx = onOff(c) ? 'outline' : p.fx; break;
        case 'emboss': p.fx = onOff(c) ? 'emboss' : p.fx; break;
        case 'vertAlign': p.va = wAttr(c, 'val'); break;
        case 'color': { const v = wAttr(c, 'val'); if (v && v !== 'auto') p.color = '#' + v; break; }
        case 'sz': p.sz = (+wAttr(c, 'val')) / 2; break;
        case 'rFonts': { const th = (v) => (v ? themeFonts[/^major/.test(v) ? 'major' : 'minor'] : null); const f = wAttr(c, 'hAnsi') || wAttr(c, 'ascii') || th(wAttr(c, 'hAnsiTheme')) || th(wAttr(c, 'asciiTheme')) || wAttr(c, 'cs'); if (f) p.font = f; break; }
        case 'highlight': { const v = wAttr(c, 'val'); if (HIGHLIGHT[v]) p.hl = HIGHLIGHT[v]; break; }
        case 'shd': { const v = wAttr(c, 'fill'); if (v && v !== 'auto' && v !== 'FFFFFF') p.hl = '#' + v; break; }
        case 'caps': p.caps = onOff(c); break;
        case 'bdr': if (wAttr(c, 'val') && wAttr(c, 'val') !== 'none' && wAttr(c, 'val') !== 'nil') p.cbdr = true; break;
        case 'vanish': p.vanish = onOff(c); break;
        case 'rStyle': {
          if (/^hyperlink$/i.test(wAttr(c, 'val'))) break;
          if (!/^(Normal|Heading\d|Title|Subtitle|DefaultParagraphFont|TableNormal|NoList|Quote|IntenseQuote|ListParagraph|NoSpacing|Hyperlink)$/i.test(wAttr(c, 'val')) && styles[wAttr(c, 'val')]?.type === 'character') p.cstyle = (/^u_/.test(wAttr(c, 'val')) ? '' : 'w_') + wAttr(c, 'val');
          for (const r of styleChainRPr(wAttr(c, 'val'))) Object.assign(p, runProps(r, {}));
          break;
        }
      }
    }
    return p;
  }

  let activeComments = new Set();
  let trackCtx = null; // {type:'ins'|'del', author, date}
  function wrapRun(text, p) {
    if (!text) return '';
    let h = esc(text);
    h = decorate(h);
    return styleRun(h, p);
  }
  function decorate(h) {
    if (trackCtx) {
      const a = `data-track data-author="${esc(trackCtx.author || '')}" data-date="${esc(trackCtx.date || '')}"`;
      h = trackCtx.type === 'del' ? `<del ${a}>${h}</del>` : `<ins ${a}>${h}</ins>`;
    }
    for (const id of activeComments) {
      const c = comments[id];
      if (c && !c.isReply) h = `<span data-comment-id="c${esc(id)}" data-comment-author="${esc(c.author)}" data-comment-date="${esc(c.date)}" data-comment-text="${esc(c.text)}"${c.resolved ? ' data-comment-resolved=""' : ''}${c.replies?.length ? ` data-comment-replies="${esc(JSON.stringify(c.replies))}"` : ''}>${h}</span>`;
    }
    return h;
  }
  function styleRun(h, p) {
    const css = [];
    if (p.color) css.push(`color:${p.color}`);
    if (p.sz && Math.abs(p.sz - docSize) > 0.01) css.push(`font-size:${p.sz}pt`);
    if (p.font && !/^\+/.test(p.font) && p.font !== docFont) css.push(`font-family:${esc(p.font)}`);
    if (p.caps) css.push('text-transform:uppercase');
    if (p.sc) css.push('font-variant:small-caps');
    if (p.ls) css.push(`letter-spacing:${p.ls}pt`);
    const extra = [];
    if (p.ul && p.u) { extra.push(`data-underline="${p.ul}"`); p = { ...p, u: false }; }
    if (p.ds) extra.push('data-dstrike="1"');
    if (p.vanish) extra.push('data-hidden="1"');
    if (p.fx) extra.push(`data-effect="${p.fx}"`);
    if (p.cstyle) extra.push(`data-cstyle="${esc(p.cstyle)}"`);
    if (p.cbdr) extra.push('data-cborder=""');
    if (css.length || extra.length) { h = `<span${css.length ? ` style="${css.join(';')}"` : ''}${extra.length ? ' ' + extra.join(' ') : ''}>${h}</span>`; css.length = 0; }
    if (css.length) h = `<span style="${css.join(';')}">${h}</span>`;
    if (p.hl) h = `<mark data-color="${p.hl}" style="background-color:${p.hl}">${h}</mark>`;
    if (p.va === 'superscript') h = `<sup>${h}</sup>`;
    if (p.va === 'subscript') h = `<sub>${h}</sub>`;
    if (p.s) h = `<s>${h}</s>`;
    if (p.u) h = `<u>${h}</u>`;
    if (p.i) h = `<em>${h}</em>`;
    if (p.b) h = `<strong>${h}</strong>`;
    return h;
  }

  // Returns {html, pageBreak}
  // Πεδία σώματος που έχουν νόημα ως ζωντανά πεδία στο DOC (τα TOC/PAGEREF/HYPERLINK μένουν ως κείμενο).
  const FIELD_OK = /^(DATE|TIME|CREATEDATE|SAVEDATE|PRINTDATE|EDITTIME|AUTHOR|TITLE|SUBJECT|KEYWORDS|COMMENTS|FILENAME|FILESIZE|NUMPAGES|NUMWORDS|NUMCHARS|PAGE|SECTION|SECTIONPAGES|SEQ|DOCPROPERTY|USERNAME|USERINITIALS|USERADDRESS|REVNUM|LASTSAVEDBY|TEMPLATE|=|IF|COMPARE|QUOTE|SYMBOL|STYLEREF|DISPLAYBARCODE|AUTONUM|LISTNUM|DOCVARIABLE)$/;
  const fieldOk = (instr) => FIELD_OK.test((instr.trim().match(/^=|^\S+/) || [''])[0].toUpperCase()) || /^(CITATION|XE|INDEX|TA|TOA)\b/i.test(instr.trim());
  const fieldSpan = (instr, resHtml, lock) => {
    const cm = instr.trim().match(/^CITATION\s+(\S+)(.*)$/i);
    if (cm) {
      const rest = cm[2]; const pg = rest.match(/\\p\s+("?)([^"\\]+)\1/); const more = [...rest.matchAll(/\\m\s+(\S+)/g)].map((m) => m[1]);
      return `<span data-citation="" data-src="${esc(cm[1])}"${pg ? ` data-pages="${esc(pg[2].trim())}"` : ''}${/\\n\b/.test(rest) ? ' data-no-author=""' : ''}${/\\y\b/.test(rest) ? ' data-no-year=""' : ''}${/\\t\b/.test(rest) ? ' data-no-title=""' : ''}${more.length ? ` data-more="${esc(JSON.stringify(more))}"` : ''}></span>`;
    }
    const xe = instr.trim().match(/^XE\s+"([^"]*)"(.*)$/i);
    if (xe) {
      const [term, sub] = xe[1].split(':'); const rest = xe[2]; const g = (sw) => (rest.match(new RegExp('\\\\' + sw + '\\s+"([^"]*)"', 'i')) || [])[1];
      const see = (g('t') || '').replace(/^(Βλέπε|See)\s+/i, ''); const f = g('f'); const rb = (rest.match(/\\r\s+(\S+)/i) || [])[1];
      return `<span data-index-entry="" data-term="${esc(term.trim())}" data-kind="index"${sub ? ` data-sub="${esc(sub.trim())}"` : ''}${see ? ` data-see="${esc(see)}"` : ''}${f ? ` data-ix-type="${esc(f)}"` : ''}${rb ? ` data-bm="${esc(rb)}"` : ''}${/\\b\b/i.test(rest) ? ' data-bold=""' : ''}${/\\i\b/i.test(rest) ? ' data-italic=""' : ''}></span>`;
    }
    const ta = instr.trim().match(/^TA\b(.*)$/i);
    if (ta) { const g = (sw) => (ta[1].match(new RegExp('\\\\' + sw + '\\s+"([^"]*)"', 'i')) || [])[1]; const c = (ta[1].match(/\\c\s+"?(\d+)"?/i) || [])[1] || '1'; return `<span data-index-entry="" data-kind="authority" data-term="${esc(g('l') || '')}"${g('s') ? ` data-short="${esc(g('s'))}"` : ''} data-cat="${esc(c)}"></span>`; }
    const toa = instr.trim().match(/^TOA\b(.*)$/i);
    if (toa) { const c = (toa[1].match(/\\c\s+"?(\d+)"?/i) || [])[1]; return `</p><div data-authorities=""${c ? ` data-cat="${esc(c)}"` : ''}${/\\p\b/i.test(toa[1]) ? '' : ' data-passim="false"'}></div><p>`; }
    const ix = instr.trim().match(/^INDEX\b(.*)$/i);
    if (ix) { const f = (ix[1].match(/\\f\s+"([^"]*)"/i) || [])[1]; return `</p><div data-index-list=""${f ? ` data-filter="${esc(f)}"` : ''}></div><p>`; }
    const code = instr.trim().replace(/\s+/g, ' '); const text = resHtml.replace(/<[^>]+>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
    const kind = (code.match(/^=|^\S+/) || ['field'])[0].toLowerCase().replace(/[^a-z]/g, '') || 'formula';
    return `<span data-field="${kind}" data-code="${esc(code)}" data-result="${esc(text)}"${lock ? ' data-locked=""' : ''}>${esc(text)}</span>`;
  };
  async function runsToHtml(container, baseProps, state) {
    let out = '';
    for (const n of kids(container)) {
      switch (n.localName) {
        case 'r': {
          const p = runProps(kid(n, 'rPr'), baseProps);
          for (const c of kids(n)) {
            switch (c.localName) {
              case 't': case 'delText': out += wrapRun(c.textContent, p); break;
              case 'footnoteReference': {
                const fid = wAttr(c, 'id');
                const fn = footnotes[fid];
                if (fn != null) out += `<sup data-footnote data-text="${esc(fn)}"></sup>`;
                break;
              }
              case 'endnoteReference': {
                const en = endnotes[wAttr(c, 'id')];
                if (en != null) out += `<sup data-footnote data-kind="en" data-text="${esc(en)}"></sup>`;
                break;
              }
              case 'tab': out += decorate('\t'); break;
              case 'noBreakHyphen': out += '‑'; break;
              case 'sym': {
                const code = parseInt(wAttr(c, 'char'), 16);
                if (code) out += wrapRun(String.fromCharCode(code > 0xF000 ? code - 0xF000 : code), p);
                break;
              }
              case 'br': {
                if (wAttr(c, 'type') === 'column') state.colBreak = true;
                else if (wAttr(c, 'type') === 'page') state.breaks.push(out), (out = '');
                else out += '<br>';
                break;
              }
              case 'lastRenderedPageBreak': break;
              case 'fldChar': {
                const t = wAttr(c, 'fldCharType'); const st = state.fld || (state.fld = []);
                if (t === 'begin') st.push({ instr: '', mark: null, lock: ['1', 'true', 'on'].includes(wAttr(c, 'fldLock')) });
                else if (t === 'separate' && st.length) st[st.length - 1].mark = out.length;
                else if (t === 'end' && st.length) {
                  const f = st.pop();
                  if (f.mark != null && f.mark <= out.length && st.length === 0 && fieldOk(f.instr)) { const res = out.slice(f.mark); out = out.slice(0, f.mark) + fieldSpan(f.instr, res, f.lock); }
                  else if (f.mark == null && st.length === 0 && /^\s*(XE|TA|TC)\b/i.test(f.instr)) out += fieldSpan(f.instr, '', f.lock);
                }
                break;
              }
              case 'instrText': if (state.fld?.length) state.fld[state.fld.length - 1].instr += c.textContent; break;
              case 'drawing': {
                const chEl = c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/chart', 'chart')[0];
                if (chEl && !c.getElementsByTagNameNS(A, 'blip')[0]) {
                  const crid = chEl.getAttributeNS(R, 'id') || chEl.getAttribute('r:id'); const crel = rels[crid];
                  const cxml = crel && (await read('word/' + crel.target.replace(/^\/?(word\/)?/, '')));
                  const spec = cxml && chartSpecFromXml(cxml);
                  if (spec) {
                    const ext = c.getElementsByTagNameNS(WP, 'extent')[0]; const w = ext ? Math.round(+ext.getAttribute('cx') / 9525) : 560; const h = ext ? Math.round(+ext.getAttribute('cy') / 9525) : 340;
                    spec.w = 560; spec.h = Math.round(560 * (h / w));
                    const svg = chartSvg2(spec); const src = 'data:image/svg+xml;base64,' + bytesToB64(new TextEncoder().encode(svg));
                    state.images.push(`<img src="${src}" width="${w}" data-chart='${JSON.stringify(spec).replace(/&/g, '&amp;').replace(/'/g, '&#39;')}' alt="${esc(spec.title || 'Γράφημα')}">`);
                    break;
                  }
                }
                const blip = c.getElementsByTagNameNS(A, 'blip')[0];
                const rid = blip && (blip.getAttributeNS(R, 'embed') || blip.getAttribute('r:embed'));
                const src = rid && (await imageSrc(rid));
                if (src) {
                  const ext = c.getElementsByTagNameNS(WP, 'extent')[0];
                  const w = ext ? Math.round(+ext.getAttribute('cx') / 9525) : null;
                  const h = ext ? Math.round(+ext.getAttribute('cy') / 9525) : null;
                  const ex = [];
                  const anchor = c.getElementsByTagNameNS(WP, 'anchor')[0];
                  if (anchor) {
                    const has = (t) => anchor.getElementsByTagNameNS(WP, t)[0];
                    const behind = anchor.getAttribute('behindDoc') === '1';
                    const wrapT = has('wrapSquare') ? 'square' : has('wrapTight') ? 'tight' : has('wrapThrough') ? 'through' : has('wrapTopAndBottom') ? 'topbottom' : has('wrapNone') ? (behind ? 'behind' : 'front') : null;
                    if (wrapT) ex.push(`data-wrap="${wrapT}"`);
                    const off = (t) => { const el = has(t); const o = el?.getElementsByTagNameNS(WP, 'posOffset')[0]; return o ? Math.round(+o.textContent / 9525) : null; };
                    const alH = has('positionH')?.getElementsByTagNameNS(WP, 'align')[0]?.textContent;
                    if (wrapT === 'behind' || wrapT === 'front') { const x = off('positionH'); const y = off('positionV'); if (x != null) ex.push(`data-x="${x}"`); if (y != null) ex.push(`data-y="${y}"`); }
                    if (alH === 'right' || alH === 'center') ex.push(`data-align="${alH}"`);
                  }
                  const xfrm = c.getElementsByTagNameNS(A, 'xfrm')[0];
                  if (xfrm) { const rot = Math.round(+(xfrm.getAttribute('rot') || 0) / 60000); if (rot) ex.push(`data-rotate="${((rot % 360) + 360) % 360}"`); if (['1', 'true'].includes(xfrm.getAttribute('flipH'))) ex.push('data-flip-h=""'); if (['1', 'true'].includes(xfrm.getAttribute('flipV'))) ex.push('data-flip-v=""'); }
                  const docPr = c.getElementsByTagNameNS(WP, 'docPr')[0]; const alt = docPr?.getAttribute('descr');
                  if (alt) ex.push(`alt="${esc(alt)}"`);
                  state.images.push(`<img src="${src}"${w ? ` width="${w}"` : ''}${h ? ` height="${h}"` : ''}${ex.length ? ' ' + ex.join(' ') : ''}>`);
                }
                break;
              }
              case 'pict': case 'object': {
                const im = c.getElementsByTagNameNS(V, 'imagedata')[0];
                const rid = im && (im.getAttributeNS(R, 'id') || im.getAttribute('r:id'));
                let src = rid && (await imageSrc(rid));
                // αντικείμενο OLE (π.χ. φύλλο Excel) ή στοιχείο ελέγχου ActiveX: προεπισκόπηση + τα δεδομένα του για επεξεργασία/αποθήκευση
                const O = 'urn:schemas-microsoft-com:office:office';
                const oo = c.getElementsByTagNameNS(O, 'OLEObject')[0]; const ctl = kid(c, 'control');
                const sh = c.getElementsByTagNameNS(V, 'shape')[0]; const stl = sh?.getAttribute('style') || '';
                const dim = (k) => { const m = stl.match(new RegExp(k + ':\\s*([\\d.]+)(pt|px|in|cm|mm)?')); if (!m) return null; const v = +m[1]; return Math.round(v * ({ pt: 4 / 3, px: 1, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 }[m[2] || 'px'])); };
                const w = dim('width'); const h = dim('height');
                let ole = null;
                if (ctl && !oo) {
                  // στοιχείο ελέγχου ActiveX (Forms 2.0): λειτουργικό στοιχείο στο έγγραφο
                  try {
                    const crid = ctl.getAttributeNS(R, 'id') || ctl.getAttribute('r:id'); const crel = crid && rels[crid];
                    let xp = crel ? crel.target.replace(/^\//, '') : null; if (xp && !xp.startsWith('word/')) xp = 'word/' + xp;
                    const xml = xp && zip.file(xp) ? await zip.file(xp).async('string') : '';
                    let bin = null; const relsP = xp && xp.replace(/([^/]+)$/, '_rels/$1.rels');
                    if (relsP && zip.file(relsP)) { const rx = await zip.file(relsP).async('string'); const tg = (rx.match(/Target="([^"]+)"/) || [])[1]; if (tg) { const bp = xp.replace(/[^/]+$/, '') + tg; if (zip.file(bp)) bin = await zip.file(bp).async('uint8array'); } }
                    const AX = await import('./activex.js');
                    const cobj = await AX.readControl(xml, bin, wAttr(ctl, 'name'));
                    if (cobj.kind === 'unknown') { cobj.raw = { xml, bin: bin ? bytesToB64(bin) : null }; cobj.preview = src || null; }
                    if (!cobj.props.width && w) { cobj.props.width = AX.pxToHim(w); cobj.props.height = AX.pxToHim(h || 24); }
                    state.images.push(`<span data-activex="${esc(JSON.stringify(cobj))}"></span>`);
                    break;
                  } catch (e) { console.warn('activex import', e); }
                }
                if (oo || ctl) {
                  const orid = oo ? (oo.getAttributeNS(R, 'id') || oo.getAttribute('r:id')) : (ctl.getAttributeNS(R, 'id') || ctl.getAttribute('r:id'));
                  const rel = orid && rels[orid]; let b64 = null; let name = null;
                  if (rel && rel.mode !== 'External') { let pth = rel.target.replace(/^\//, ''); if (!pth.startsWith('word/')) pth = 'word/' + pth; const f = zip.file(pth); if (f) { const bytes = await f.async('uint8array'); if (bytes.length < 25e6) b64 = bytesToB64(bytes); name = pth.split('/').pop(); } }
                  ole = oo ? { progId: oo.getAttribute('ProgID') || '', type: oo.getAttribute('Type') || 'Embed', name, b64, link: rel?.mode === 'External' ? rel.target : null } : { activex: true, name: wAttr(ctl, 'name') || 'ActiveX', progId: 'ActiveX' };
                  if (ctl && name && b64) ole.b64 = b64;
                }
                if (!src && ole) { const label = (ole.progId || 'Αντικείμενο').replace(/\.\d+$/, ''); src = 'data:image/svg+xml;base64,' + bytesToB64(new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg" width="${w || 160}" height="${h || 60}"><rect width="100%" height="100%" fill="#f3f5f8" stroke="#9aa6b8"/><text x="50%" y="55%" text-anchor="middle" font-family="Segoe UI, sans-serif" font-size="12" fill="#334">${esc(label)}</text></svg>`)); }
                if (src) state.images.push(`<img src="${src}"${w ? ` width="${w}"` : ''}${h ? ` height="${h}"` : ''}${ole ? ` data-ole="${esc(JSON.stringify(ole))}" alt="${esc(ole.progId || 'Αντικείμενο')}"` : ''}>`);
                break;
              }
            }
          }
          break;
        }
        case 'hyperlink': {
          const rid = n.getAttributeNS(R, 'id') || n.getAttribute('r:id');
          const inner = await runsToHtml(n, baseProps, state);
          const href = rid && rels[rid] ? rels[rid].target : null;
          out += href ? `<a href="${esc(href)}">${inner}</a>` : inner;
          break;
        }
        case 'fldSimple': {
          const instr = wAttr(n, 'instr') || ''; const inner = await runsToHtml(n, baseProps, state);
          out += fieldOk(instr) ? fieldSpan(instr, inner, wAttr(n, 'fldLock') === '1' || wAttr(n, 'fldLock') === 'true') : inner; break;
        }
        case 'smartTag': case 'customXml': case 'sdtContent':
          out += await runsToHtml(n, baseProps, state); break;
        case 'sdt': { const cc = sdtToCc(n); if (cc) out += `<span data-cc="${esc(JSON.stringify(cc))}"></span>`; else out += await runsToHtml(kid(n, 'sdtContent'), baseProps, state); break; }
        case 'ins': case 'del': case 'moveTo': case 'moveFrom': {
          const prev = trackCtx;
          trackCtx = { type: n.localName === 'del' || n.localName === 'moveFrom' ? 'del' : 'ins', author: wAttr(n, 'author') || '', date: wAttr(n, 'date') || '' };
          out += await runsToHtml(n, baseProps, state);
          trackCtx = prev;
          break;
        }
        case 'oMathPara': for (const m of kids(n, 'oMath')) out += `<span data-latex="${esc(ommlToLatex(m))}"></span>`; break;
        case 'oMath': out += `<span data-latex="${esc(ommlToLatex(n))}"></span>`; break;
        case 'commentRangeStart': activeComments.add(wAttr(n, 'id')); break;
        case 'commentRangeEnd': activeComments.delete(wAttr(n, 'id')); break;
      }
    }
    return out;
  }

  // διαστήματα παραγράφου όπως στο Word: προεπιλογές εγγράφου → αλυσίδα στυλ → άμεση μορφοποίηση
  const pChain = (sid) => { const out = []; let s0 = styles[sid || defaultParaStyle]; let g = 0; while (s0 && g++ < 10) { if (s0.pPr) out.unshift(s0.pPr); s0 = styles[s0.basedOn]; } if (pPrDefault) out.unshift(pPrDefault); return out; };
  const spacingOf = (chain) => {
    const r = { before: 0, after: 0, line: 1, ctx: false };
    for (const pp of chain) {
      const sp = kid(pp, 'spacing');
      if (sp) {
        if (wAttr(sp, 'before') != null) r.before = +wAttr(sp, 'before') / 20;
        if (wAttr(sp, 'after') != null) r.after = +wAttr(sp, 'after') / 20;
        if (wAttr(sp, 'line') != null) { const rule = wAttr(sp, 'lineRule') || 'auto'; const v = +wAttr(sp, 'line'); r.line = rule === 'auto' ? +(v / 240).toFixed(3) : (v / 20) + 'pt'; }
      }
      if (kid(pp, 'contextualSpacing')) r.ctx = onOff(kid(pp, 'contextualSpacing'));
    }
    return r;
  };
  const baseSp = spacingOf(pChain(null)); const tblPPrStack = [];
  { let nr = { ...defaultRun }; for (const r of styleChainRPr(defaultParaStyle)) nr = runProps(r, nr); docFont = nr.font || 'Calibri'; docSize = nr.sz || 10; }
  async function paragraph(p) {
    const pPr = kid(p, 'pPr');
    const styleId = wAttr(kid(pPr, 'pStyle'), 'val');
    const st = styles[styleId] || {};
    // base run props: doc defaults → paragraph style chain
    let base = { ...defaultRun };
    for (const r of styleChainRPr(styleId || defaultParaStyle)) base = runProps(r, base);
    if (st.level) delete base.b;

    // paragraph props (style chain then direct)
    const pprChain = [];
    let s = st; let g = 0;
    while (s && g++ < 10) { if (s.pPr) pprChain.unshift(s.pPr); s = styles[s.basedOn]; }
    if (pPr) pprChain.push(pPr);
    let spaceBefore = null; let spaceAfter = null;
    const dsp = kid(pPr, 'spacing');
    if (dsp) {
      if (wAttr(dsp, 'before') != null) spaceBefore = +wAttr(dsp, 'before') / 20;
      if (wAttr(dsp, 'after') != null) spaceAfter = +wAttr(dsp, 'after') / 20;
    }
    let pShd = null; let pBorder = null; let firstLine = null; let indRight = null;
    const shdEl = kid(pPr, 'shd'); if (shdEl) { const f = wAttr(shdEl, 'fill'); if (f && f !== 'auto' && f.toUpperCase() !== 'FFFFFF') pShd = '#' + f; }
    const bdr = kid(pPr, 'pBdr');
    if (bdr) { const has = (k) => kid(bdr, k) && wAttr(kid(bdr, k), 'val') !== 'none' && wAttr(kid(bdr, k), 'val') !== 'nil'; pBorder = has('top') && has('bottom') && has('left') ? 'box' : has('left') ? 'left' : has('top') ? 'top' : has('bottom') ? 'bottom' : null; }
    const indEl = kid(pPr, 'ind');
    if (indEl) {
      if (wAttr(indEl, 'firstLine')) firstLine = +wAttr(indEl, 'firstLine') / 20;
      if (wAttr(indEl, 'hanging')) firstLine = -(+wAttr(indEl, 'hanging') / 20);
      if (wAttr(indEl, 'right') || wAttr(indEl, 'end')) indRight = +(wAttr(indEl, 'right') || wAttr(indEl, 'end')) / 20;
    }
    let align = null; let lineHeight = null; let indent = 0; let numId = null; let ilvl = 0; let pageBreakBefore = false;
    const ext = { keepNext: false, keepLines: false, noWidow: false, bidi: false, distributed: false, tabs: null };
    for (const pp of pprChain) {
      if (kid(pp, 'keepNext')) ext.keepNext = onOff(kid(pp, 'keepNext'));
      if (kid(pp, 'keepLines')) ext.keepLines = onOff(kid(pp, 'keepLines'));
      if (kid(pp, 'widowControl')) ext.noWidow = !onOff(kid(pp, 'widowControl'));
      if (kid(pp, 'bidi')) ext.bidi = onOff(kid(pp, 'bidi'));
      const tb = kid(pp, 'tabs');
      if (tb) {
        const m = new Map((ext.tabs || []).map((t) => [t.pos, t]));
        for (const t of kids(tb, 'tab')) {
          const pos = Math.round(+(wAttr(t, 'pos') || 0) / 20); const v = wAttr(t, 'val');
          if (v === 'clear') { m.delete(pos); continue; }
          m.set(pos, { pos, type: { center: 'center', right: 'right', end: 'right', decimal: 'decimal', bar: 'bar' }[v] || 'left', leader: { dot: 'dots', middleDot: 'dots', hyphen: 'dashes', underscore: 'line', heavy: 'line' }[wAttr(t, 'leader')] || 'none' });
        }
        ext.tabs = [...m.values()].sort((a, b) => a.pos - b.pos);
      }
      const jc = wAttr(kid(pp, 'jc'), 'val');
      if (jc) ext.distributed = jc === 'distribute';
      if (jc) align = { both: 'justify', distribute: 'justify', center: 'center', right: 'right', end: 'right', left: 'left', start: 'left' }[jc] || null;
      const sp = kid(pp, 'spacing');
      if (sp && wAttr(sp, 'line') && (wAttr(sp, 'lineRule') || 'auto') === 'auto') lineHeight = (+wAttr(sp, 'line') / 240).toFixed(2).replace(/\.?0+$/, '');
      const ind = kid(pp, 'ind');
      if (ind && (wAttr(ind, 'left') != null || wAttr(ind, 'start') != null)) { const l = +(wAttr(ind, 'left') || wAttr(ind, 'start') || 0); indent = l / 20; }
      const np = kid(pp, 'numPr');
      if (np) { numId = wAttr(kid(np, 'numId'), 'val'); ilvl = +(wAttr(kid(np, 'ilvl'), 'val') || 0); }
      if (kid(pp, 'pageBreakBefore') && onOff(kid(pp, 'pageBreakBefore'))) pageBreakBefore = true;
    }
    if (numId === '0') numId = null;

    const state = { breaks: [], images: [] };
    let inner = await runsToHtml(p, base, state);

    const attrs = [];
    const css = [];
    if (align && align !== 'left') css.push(`text-align:${align}`);
    const inTbl = tblPPrStack.length ? tblPPrStack[tblPPrStack.length - 1] : null;
    // σε κελί πίνακα: προεπιλογές → στυλ πίνακα → στυλ παραγράφου (εκτός από το Κανονικό) → άμεση
    const spc = inTbl ? spacingOf([...(pPrDefault ? [pPrDefault] : []), ...(styleId && styleId !== defaultParaStyle ? [] : pChain(null).slice(pPrDefault ? 1 : 0)), ...inTbl, ...(styleId && styleId !== defaultParaStyle ? pChain(styleId).slice(pPrDefault ? 1 : 0) : []), ...(pPr ? [pPr] : [])]) : spacingOf([...pChain(styleId), ...(pPr ? [pPr] : [])]);
    const cellAll = !!inTbl;
    // μέγεθος γραμμής: σημάδι παραγράφου ή, αν όλα τα τμήματα έχουν ίδιο μέγεθος, αυτό
    { const mk = runProps(kid(pPr, 'rPr'), { ...base }).sz; const szs = new Set(); for (const r of p.getElementsByTagNameNS(W, 'r')) { if (!r.getElementsByTagNameNS(W, 't').length) continue; szs.add(runProps(kid(r, 'rPr'), { ...base }).sz || docSize); }
      const one = szs.size === 1 ? [...szs][0] : null; const ms = one || (kid(kid(pPr, 'rPr'), 'sz') ? mk : null);
      if (ms && Math.abs(ms - docSize) > 0.01 && !st.level) css.push(`font-size:${ms}pt`); }
    if (spc.line !== baseSp.line || cellAll) css.push(`line-height:${spc.line}`);
    if (indent && !numId) css.push(`margin-left:${indent}pt`);
    if (spc.before !== baseSp.before || st.level || cellAll) css.push(`margin-top:${spc.before}pt`);
    if (firstLine && !numId) css.push(`text-indent:${firstLine}pt`);
    if (indRight) css.push(`margin-right:${indRight}pt`);
    if (pShd) { attrs.push(`data-shading="${pShd}"`); }
    if (pBorder) attrs.push(`data-border="${pBorder}"`);
    { const prr = kid(kid(p, 'pPr'), 'rPr'); const rv = kid(prr, 'ins') || kid(prr, 'del'); if (rv) attrs.push(`data-tc-para='${JSON.stringify({ kind: rv.localName === 'ins' ? 'ins' : 'del', author: wAttr(rv, 'author') || '', date: wAttr(rv, 'date') || '' }).replace(/'/g, '&#39;').replace(/</g, '&lt;')}'`); }
    if (ext.keepNext && !st.level) attrs.push('data-keep-next=""');
    if (ext.keepLines) attrs.push('data-keep-lines=""');
    if (ext.noWidow) attrs.push('data-no-widow=""');
    if (ext.bidi) attrs.push('dir="rtl"');
    if (ext.distributed) attrs.push('data-distributed=""');
    if (ext.tabs?.length) attrs.push(`data-tabs="${esc(JSON.stringify(ext.tabs))}"`);
    if (styleId && st.type === 'paragraph' && !st.level && !st.title && !/^(Normal|Heading\d|Title|Subtitle|DefaultParagraphFont|TableNormal|NoList|Quote|IntenseQuote|ListParagraph|NoSpacing|Hyperlink)$/i.test(styleId)) attrs.push(`data-pstyle="${/^u_/.test(styleId) ? '' : 'w_'}${esc(styleId)}"`);
    if (spc.after !== baseSp.after || st.level || cellAll || (numId && !spc.ctx)) css.push(`margin-bottom:${spc.after}pt`);
    if (spc.ctx) attrs.push('data-contextual=""');
    if (css.length) attrs.push(`style="${css.join(';')}"`);
    let tag = 'p';
    if (st.level) tag = 'h' + Math.min(st.level, 6);
    if (st.title) attrs.push('class="doc-title-style"');
    const a = attrs.length ? ' ' + attrs.join(' ') : '';

    const blocks = [];
    if (pageBreakBefore) blocks.push({ html: '<div class="page-break"></div>' });
    for (const b of state.breaks) {
      if (b) blocks.push({ html: `<${tag}${a}>${b}</${tag}>` });
      blocks.push({ html: '<div class="page-break"></div>' });
    }
    for (const img of state.images) blocks.push({ html: img, isImage: true });
    if (inner || (!state.images.length && !state.breaks.length)) {
      blocks.push({
        html: `<${tag}${a}>${inner}</${tag}>`,
        list: numId && !st.level ? { type: (numbering[numId] || {})[ilvl] || 'ul', level: ilvl, numId } : null,
      });
    }
    if (state.colBreak) blocks.push({ html: '<div data-column-break></div>' });
    return blocks;
  }

  async function table(tbl) {
    const rows = kids(tbl, 'tr');
    const tsId = wAttr(kid(kid(tbl, 'tblPr'), 'tblStyle'), 'val'); const tsChain = []; { let t = styles[tsId]; let g = 0; while (t && g++ < 10) { if (t.pPr) tsChain.unshift(t.pPr); t = styles[t.basedOn]; } }
    tblPPrStack.push(tsChain);
    // compute grid with vertical merges
    const grid = [];
    for (const tr of rows) {
      const cells = [];
      for (const tc of kids(tr).flatMap((n) => (n.localName === 'tc' ? [n] : n.localName === 'sdt' ? kids(kid(n, 'sdtContent'), 'tc') : []))) {
        const tcPr = kid(tc, 'tcPr');
        const span = +(wAttr(kid(tcPr, 'gridSpan'), 'val') || 1);
        const vm = kid(tcPr, 'vMerge');
        const vMerge = vm ? (wAttr(vm, 'val') === 'restart' ? 'restart' : 'continue') : null;
        const shd = wAttr(kid(tcPr, 'shd'), 'fill');
        cells.push({ tc, span, vMerge, shd, rowspan: 1 });
      }
      grid.push(cells);
    }
    // resolve rowspans by column position
    const colPos = (row, idx) => row.slice(0, idx).reduce((s, c) => s + c.span, 0);
    for (let r = 0; r < grid.length; r++) {
      grid[r].forEach((cell, i) => {
        if (cell.vMerge !== 'restart') return;
        const col = colPos(grid[r], i);
        for (let k = r + 1; k < grid.length; k++) {
          const j = grid[k].findIndex((c, jj) => colPos(grid[k], jj) === col);
          if (j >= 0 && grid[k][j].vMerge === 'continue') { cell.rowspan++; grid[k][j].skip = true; } else break;
        }
      });
    }
    let html = '<table><tbody>';
    for (const [ri, row] of grid.entries()) {
      const trPr = kid(rows[ri], 'trPr'); const rv = kid(trPr, 'ins') || kid(trPr, 'del');
      html += rv ? `<tr data-tc-row='${JSON.stringify({ kind: rv.localName === 'ins' ? 'ins' : 'del', author: wAttr(rv, 'author') || '', date: wAttr(rv, 'date') || '' }).replace(/'/g, '&#39;').replace(/</g, '&lt;')}'>` : '<tr>';
      for (const c of row) {
        if (c.skip) continue;
        const inner = await blocksToHtml(c.tc);
        const at = [];
        if (c.span > 1) at.push(`colspan="${c.span}"`);
        if (c.rowspan > 1) at.push(`rowspan="${c.rowspan}"`);
        { const gc = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => +wAttr(g, 'w') || 0); const c0 = row.slice(0, row.indexOf(c)).reduce((a, x) => a + x.span, 0); const w = gc.slice(c0, c0 + c.span); if (w.length === c.span && w.every((x) => x > 0)) at.push(`colwidth="${w.map((x) => Math.round(x / 15)).join(',')}"`); }
        html += `<td${at.length ? ' ' + at.join(' ') : ''}>${inner || '<p></p>'}</td>`;
      }
      html += '</tr>';
    }
    tblPPrStack.pop();
    return html + '</tbody></table>';
  }

  function buildLists(blocks) {
    // blocks: [{html, list?}] → html string with nested lists
    let out = '';
    let stack = []; // [{type, level}]
    const closeTo = (lvl) => {
      while (stack.length && stack[stack.length - 1].level >= lvl) out += `</li></${stack.pop().type.split('|')[0]}>`;
    };
    const open = (t) => { const [tag, num] = t.split('|'); return num ? `<${tag} data-num="${num}">` : `<${tag}>`; };
    for (const b of blocks) {
      if (!b.list) { closeTo(0); out += b.html; continue; }
      const { type, level } = b.list;
      const top = stack[stack.length - 1];
      if (!top || level > top.level) {
        out += `${open(type)}<li>${b.html}`; stack.push({ type, level });
      } else {
        closeTo(level + 1);
        const t = stack[stack.length - 1];
        if (t && t.level === level && t.type === type) out += `</li><li>${b.html}`;
        else { closeTo(level); out += `${open(type)}<li>${b.html}`; stack.push({ type, level }); }
      }
    }
    closeTo(0);
    return out;
  }

  /** Block w:sdt: επαναλαμβανόμενη ενότητα (w15:repeatingSection) ή απλό περιεχόμενο. */
  async function blockSdt(n) {
    const pr = kid(n, 'sdtPr'); const isRep = pr && kids(pr).some((c) => c.localName === 'repeatingSection');
    const tagV = wAttr(kid(pr, 'tag'), 'val') || '';
    if (tagV.startsWith('DOC-subdoc:')) { const path = tagV.slice(11); return `<div data-subdoc="" data-path="${esc(path)}" data-name="${esc(wAttr(kid(pr, 'alias'), 'val') || path.split(/[\\/]/).pop())}">${(await blocksToHtml(kid(n, 'sdtContent'))) || '<p></p>'}</div>`; }
    if (!isRep) return blocksToHtml(kid(n, 'sdtContent'));
    const title = wAttr(kid(pr, 'alias'), 'val') || ''; const tag = wAttr(kid(pr, 'tag'), 'val') || '';
    let items = '';
    for (const it of kids(kid(n, 'sdtContent'))) {
      if (it.localName === 'sdt') items += `<div data-repeat-item="">${(await blocksToHtml(kid(it, 'sdtContent'))) || '<p></p>'}</div>`;
      else if (it.localName === 'p' || it.localName === 'tbl') { const h = it.localName === 'p' ? buildLists(await paragraph(it)) : await table(it); items += `<div data-repeat-item="">${h}</div>`; }
    }
    return `<div data-repeat-section=""${title ? ` data-title="${esc(title)}"` : ''}${tag ? ` data-tag="${esc(tag)}"` : ''}>${items || '<div data-repeat-item=""><p></p></div>'}</div>`;
  }
  async function blocksToHtml(container) {
    const blocks = [];
    for (const n of kids(container)) {
      if (n.localName === 'p') blocks.push(...(await paragraph(n)));
      else if (n.localName === 'tbl') blocks.push({ html: await table(n) });
      else if (n.localName === 'sdt') blocks.push({ html: await blockSdt(n) });
      else if (n.localName === 'customXml') blocks.push({ html: await blocksToHtml(n) });
    }
    return buildLists(blocks);
  }

  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  // ενότητες με στήλες
  const sectionsHtml = [];
  let segment = [];
  const colsOf = (sp) => +(wAttr(kid(sp, 'cols'), 'num') || 1);
  const flush = (cols) => {
    const h = buildLists(segment);
    segment = [];
    if (!h) return;
    sectionsHtml.push(cols > 1 ? `<div data-columns="${Math.min(cols, 4)}">${h}</div>` : h);
  };
  // όλες οι ιδιότητες ενοτήτων στη σειρά (η τελευταία είναι του body)
  const allSect = []; for (const n of kids(body)) { if (n.localName === 'p') { const sp = kid(kid(n, 'pPr'), 'sectPr'); if (sp) allSect.push(sp); } } const lastSp = kids(body, 'sectPr').pop(); if (lastSp) allSect.push(lastSp);
  const firstSz = kid(allSect[0], 'pgSz'); const baseDims = firstSz ? { w: +wAttr(firstSz, 'w'), h: +wAttr(firstSz, 'h'), landscape: wAttr(firstSz, 'orient') === 'landscape' } : null;
  let sectIdx = 0;
  for (const n of kids(body)) {
    if (n.localName === 'p') {
      segment.push(...(await paragraph(n)));
      const sp = kid(kid(n, 'pPr'), 'sectPr');
      if (sp) {
        flush(colsOf(sp)); sectIdx++;
        const nx = allSect[sectIdx]; const type = SECT_TYPE[wAttr(kid(nx, 'type'), 'val') || 'nextPage'] || 'nextPage';
        const sp2 = await sectProps(nx, baseDims); delete sp2.cols;
        sectionsHtml.push(`<div data-section="${type}"${Object.keys(sp2).length ? ` data-sect='${JSON.stringify(sp2).replace(/'/g, '&#39;')}'` : ''}></div>`);
      }
    } else if (n.localName === 'tbl') segment.push({ html: await table(n) });
    else if (n.localName === 'sdt') segment.push({ html: await blockSdt(n) });
    else if (n.localName === 'customXml') segment.push({ html: await blocksToHtml(n) });
  }
  flush(colsOf(kids(body, 'sectPr').pop()));
  const html = sectionsHtml.join('');

  // page setup
  const sect = kids(body, 'sectPr').pop();
  let page = null;
  if (sect) {
    const pgSz = kid(sect, 'pgSz');
    const pgMar = kid(sect, 'pgMar');
    page = {
      bodyFont: docFont, bodySize: docSize,
      pspace: `${baseSp.after}|${typeof baseSp.line === 'number' ? baseSp.line : 1}|${baseSp.before}`,
      w: pgSz ? +wAttr(pgSz, 'w') : 11906,
      h: pgSz ? +wAttr(pgSz, 'h') : 16838,
      landscape: wAttr(pgSz, 'orient') === 'landscape',
      margin: pgMar ? +(wAttr(pgMar, 'left') || 1440) : 1440,
      margins: pgMar ? { t: Math.abs(+(wAttr(pgMar, 'top') || 1440)), b: Math.abs(+(wAttr(pgMar, 'bottom') || 1440)), l: +(wAttr(pgMar, 'left') || 1440), r: +(wAttr(pgMar, 'right') || 1440) } : null,
      lineNumbers: !!kid(sect, 'lnNumType'),
      pageBorder: kid(sect, 'pgBorders') ? (wAttr(kid(kid(sect, 'pgBorders'), 'top'), 'val') === 'double' ? 'double' : (+wAttr(kid(kid(sect, 'pgBorders'), 'top'), 'sz') || 4) >= 18 ? 'thick' : 'thin') : '',
      pageColor: (() => { const bg = doc.getElementsByTagNameNS(W, 'background')[0]; const c = bg && wAttr(bg, 'color'); return c && c !== 'auto' && c.toUpperCase() !== 'FFFFFF' ? '#' + c : ''; })(),
      meta: await readDocProps(zip),
      stylesXml,
      header: await headerFooter(allSect[0], 'header'),
      footer: await headerFooter(allSect[0], 'footer'),
      first: await sectProps(allSect[0], null),
    };
  }
  return { html, page };
}
