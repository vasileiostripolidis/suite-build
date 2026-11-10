// Αρχεία: άνοιγμα, αποθήκευση, εξαγωγή, πρότυπα, πρόσφατα, Backstage, ανάκτηση.
import { $, $$, MARGINS, PAGE_SIZES, commands, defaultPage, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, setDirty, setDocName, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { getUpdateSettings } from '../core/updates.js';
import { fieldCtx } from '../editor/fields.js';
import { esc } from '../editor/util.js';
import { THEMES } from './design.js';
import { pageCount, refreshStatus } from './home.js';
import { loadOptions } from './options.js';
import { applyPage, pageDims } from './page.js';
import { refreshSides } from './panes.js';
import { renderPreview, printNow } from './print.js';
import { TEMPLATES, personalTemplates } from './templates.js';
import { addRecent, onBackstagePage, renderRecent, updateTitleFlags } from './backstage.js';
import { beforeSave, renderInfo, stampNewDoc } from './properties.js';
import * as P from '../core/platform.js';

/* ================= File operations ================= */
function mdToHtml(md) {
  const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
  const inline = (s) => esc(s).replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>').replace(/\*(.+?)\*/g, '<em>$1</em>')
    .replace(/`(.+?)`/g, '<code>$1</code>').replace(/\[(.+?)\]\((.+?)\)/g, '<a href="$2">$1</a>');
  const out = []; let list = null;
  for (const line of md.split(/\r?\n/)) {
    const h = line.match(/^(#{1,6})\s+(.*)/); const li = line.match(/^\s*[-*+]\s+(.*)/); const ol = line.match(/^\s*\d+[.)]\s+(.*)/);
    if ((li && list !== 'ul') || (ol && list !== 'ol') || (!li && !ol && list)) { if (list) out.push(`</${list}>`); list = null; }
    if (h) out.push(`<h${h[1].length}>${inline(h[2])}</h${h[1].length}>`);
    else if (li || ol) { if (!list) { list = li ? 'ul' : 'ol'; out.push(`<${list}>`); } out.push(`<li><p>${inline((li || ol)[1])}</p></li>`); }
    else if (/^\s*(---|\*\*\*)\s*$/.test(line)) out.push('<hr>');
    else if (/^>\s?/.test(line)) out.push(`<blockquote><p>${inline(line.replace(/^>\s?/, ''))}</p></blockquote>`);
    else if (line.trim()) out.push(`<p>${inline(line)}</p>`);
  }
  if (list) out.push(`</${list}>`);
  return out.join('');
}
function jsonToMd(doc) {
  const inl = (nodes = []) => nodes.map((n) => {
    if (n.type === 'hardBreak') return '  \n';
    if (n.type === 'footnote') return `[^${n.attrs.text}]`;
    if ((n.marks || []).some((m) => m.type === 'deletion')) return '';
    let t = n.text || '';
    for (const m of n.marks || []) {
      if (m.type === 'bold') t = `**${t}**`; else if (m.type === 'italic') t = `*${t}*`;
      else if (m.type === 'code') t = `\`${t}\``; else if (m.type === 'link') t = `[${t}](${m.attrs.href})`;
    }
    return t;
  }).join('');
  const blk = (n, depth = 0) => {
    switch (n.type) {
      case 'heading': return '#'.repeat(n.attrs.level) + ' ' + inl(n.content);
      case 'paragraph': return inl(n.content);
      case 'bulletList': case 'orderedList': case 'taskList':
        return (n.content || []).map((li, i) => (li.content || []).map((c, j) => (j === 0 ? '  '.repeat(depth) + (n.type === 'orderedList' ? `${i + 1}. ` : n.type === 'taskList' ? (li.attrs?.checked ? '- [x] ' : '- [ ] ') : '- ') + blk(c, depth + 1) : blk(c, depth + 1))).join('\n')).join('\n');
      case 'blockquote': return (n.content || []).map((c) => '> ' + blk(c)).join('\n');
      case 'codeBlock': return '```\n' + inl(n.content) + '\n```';
      case 'horizontalRule': case 'pageBreak': return '---';
      case 'columns': return (n.content || []).map((c) => blk(c)).join('\n\n');
      case 'table': return (n.content || []).map((r, ri) => '| ' + (r.content || []).map((c) => (c.content || []).map((x) => blk(x)).join(' ')).join(' | ') + ' |' + (ri === 0 ? '\n|' + (r.content || []).map(() => ' --- |').join('') : '')).join('\n');
      case 'image': return `![](${n.attrs.src.startsWith('data:') ? '' : n.attrs.src})`;
      default: return '';
    }
  };
  return (doc.content || []).map((n) => blk(n)).join('\n\n') + '\n';
}
/** Αφαιρεί εικόνες από εξωτερικούς διακομιστές όταν το έχει ζητήσει ο χρήστης (Επιλογές → Απόρρητο). */
function filterRemoteImages(html) {
  if (store.get('remoteImg', true) || typeof html !== 'string' || !/<img[^>]+src=["']?https?:/i.test(html)) return html;
  const d = new DOMParser().parseFromString(html, 'text/html');
  d.querySelectorAll('img').forEach((i) => { if (/^https?:/i.test(i.getAttribute('src') || '')) i.remove(); });
  return d.body.innerHTML;
}
export function setDocContent(html) {
  html = filterRemoteImages(html);
  const tc = editor.storage.trackChanges.enabled;
  editor.storage.trackChanges.enabled = false;
  // Τα δικά μας HTML (μία γραμμή) διατηρούν τα κενά/tab ώστε να μη χάνονται οι στηλοθέτες.
  const keepWs = !!html && html.includes('\t') && !/>\s*\n\s*</.test(html);
  editor.commands.setContent(html || '<p></p>', { emitUpdate: false, parseOptions: keepWs ? { preserveWhitespace: true } : undefined });
  editor.storage.trackChanges.enabled = tc;
  state.commentsClosedByUser = false;
  refreshSides();
}
export async function loadFile(f) {
  let ext = f.name.split('.').pop().toLowerCase();
  let pre = null;
  try {
    const conv = await (await import('./formats18.js')).preOpen(f, ext);
    if (conv === false) return;
    if (conv?.docx) { f = { ...f, data: conv.docx }; ext = 'docx'; } else if (conv?.html != null) pre = conv.html;
  } catch (e) { console.warn('preOpen', e); }
  try {
    state.page = defaultPage(); state.readOnly = false;
    if (pre != null) { setDocContent(pre); } else if (['docx', 'docm', 'dotx', 'dotm'].includes(ext)) {
      const { docxToHtml } = await import('../io/docx-import.js');
      const { html, page } = await docxToHtml(f.data);
      setDocContent(html);
      if (page) {
        state.page.orientation = page.landscape || page.w > page.h ? 'landscape' : 'portrait';
        const short = Math.min(page.w, page.h); const long = Math.max(page.w, page.h);
        state.page.size = Math.abs(short - 12240) < 100 ? (long > 18000 ? 'Legal' : 'Letter') : Math.abs(short - 8391) < 100 ? 'A5' : Math.abs(short - 16838) < 150 ? 'A3' : Math.abs(short - 11906) < 150 && Math.abs(long - 16838) < 150 ? 'A4' : Math.abs(short - 9978) < 150 ? 'B5' : Math.abs(short - 10440) < 150 ? 'Executive' : 'Custom';
        if (state.page.size === 'Custom') { PAGE_SIZES.Custom = [Math.round(short / 15), Math.round(long / 15), short, long]; state.page.paperW = Math.round(short / 56.69); state.page.paperH = Math.round(long / 56.69); }
        // περιθώρια: προκαθορισμένα αν ταιριάζουν, αλλιώς ακριβώς όπως στο αρχείο
        const mg = page.margins; const px = (tw) => Math.round((tw / 15) * 100) / 100;
        const side = (v, k) => (typeof v === 'number' ? v : v[k]) * 15;
        const preset = mg && Object.entries(MARGINS).find(([, v]) => ['t', 'b', 'l', 'r'].every((k) => Math.abs(mg[k] - side(v, k)) < 3));
        if (!mg) state.page.margins = 'normal';
        else if (preset) state.page.margins = preset[0];
        else { state.page.margins = 'custom'; state.page.custom = { t: px(mg.t), b: px(mg.b), l: px(mg.l), r: px(mg.r) }; }
        if (page.stylesXml) { try { const { importStylesXml } = await import('./styles.js'); importStylesXml(page.stylesXml); } catch (e) { console.warn('styles import', e); } }
        if (page.header) state.page.header = page.header;
        if (page.footer) state.page.footer = page.footer;
        if (page.first) {
          const f = page.first; const su = (state.page.setup = { ...(state.page.setup || {}) });
          if (f.pgStart != null || f.pgFmt) state.page.pageNum = { start: f.pgStart ?? 1, fmt: f.pgFmt || null };
          if (f.vAlign) su.vAlign = f.vAlign;
          if (f.firstDiff) { su.firstDiff = true; su.headerFirst = f.hf?.headerFirst || { left: '', right: '' }; su.footerFirst = f.hf?.footerFirst || { left: '', right: '' }; }
          if (f.hf?.headerEven || f.hf?.footerEven) { su.oddEven = true; su.headerEven = f.hf.headerEven || { left: '', right: '' }; su.footerEven = f.hf.footerEven || { left: '', right: '' }; }
        }
        if (page.pageColor) state.page.design.pageColor = page.pageColor;
        if (page.pageBorder) state.page.design.pageBorder = page.pageBorder;
        if (page.lineNumbers) state.page.design.lineNumbers = true;
        if (page.pspace) state.page.design.pspace = page.pspace;
        if (page.bodyFont) state.page.design.bodyFont = /^(Calibri)$/i.test(page.bodyFont) ? '' : page.bodyFont;
        if (page.bodySize) state.page.design.bodySize = page.bodySize;
        if (page.meta) {
          const mt = page.meta;
          state.page.props = { ...state.page.props, ...Object.fromEntries(Object.entries(mt.props).filter(([, v]) => v)) };
          state.page.stats = { ...mt.stats }; state.page.customProps = mt.customProps; state.page.paperSrc = mt.paperSrc;
          if (mt.sources?.length) state.page.sources = mt.sources;
          if (mt.docState && typeof mt.docState === 'object') {
            const ds = mt.docState;
            for (const k of ['setup', 'notes', 'sources', 'captionLabels', 'captionFmt', 'indexCfg', 'themeDefs', 'listDefs', 'docVars', 'sens', 'autoLinks', 'noSpell', 'pageNum', 'lineNumCfg', 'colsCfg', 'hyphenCfg', 'restrict', 'paperW', 'paperH', 'toaCats', 'signatures']) if (ds[k] != null) state.page[k] = ds[k];
            if (ds.design) { state.page.design = { ...state.page.design, ...ds.design }; const { normalizeTheme } = await import('../core/migrate.js'); state.page.design.theme = normalizeTheme(state.page.design.theme); }
            if (ds.styles) state.page.styles = { ...(state.page.styles || {}), ...ds.styles };
            if (Array.isArray(ds.objs) && ds.objs.length) {
              const imgs = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'image') imgs.push(pos); return true; });
              const tr = editor.state.tr; for (const o of ds.objs) { const pos = imgs[o.i]; const n = pos != null && tr.doc.nodeAt(pos); if (n) tr.setNodeMarkup(pos, undefined, { ...n.attrs, chart: o.chart || null, shape: o.shape || null, icon: o.icon || null, smartart: o.smartart || null, fx: o.fx || null, ink: o.ink || null, decorative: !!o.decorative, model3d: o.model3d || null, group: o.group || null, rot3d: o.rot3d || null, sigline: o.sigline || null }); }
              tr.setMeta('addToHistory', false); editor.view.dispatch(tr);
            }
            if (Array.isArray(ds.ccs) && ds.ccs.length) {
              const ccp = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'contentControl') ccp.push(pos); return true; });
              const tr = editor.state.tr; ds.ccs.forEach((cc, k) => { const pos = ccp[k]; if (pos != null) tr.setNodeMarkup(pos, undefined, { cc }); });
              tr.setMeta('addToHistory', false).setMeta('ccForce', true); editor.view.dispatch(tr);
            }
            if (ds.template) { state.page.template = ds.template; import('./developer.js').then((m) => m.afterOpen()); }
          }
        }
      }
      
    } else if (ext === 'pdf') {
      const ok = await dialog('Άνοιγμα PDF', '<p>Το DOC θα μετατρέψει το PDF σε επεξεργάσιμο έγγραφο. Το αποτέλεσμα μπορεί να μην είναι πανομοιότυπο με το αρχικό, ειδικά αν το PDF περιέχει πολλά γραφικά.</p><p class="muted small">Το αρχικό PDF δεν αλλάζει.</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
      if (ok !== 'ok') return;
      toast('Μετατροπή PDF…');
      const { pdfToDoc } = await import('../io/pdf-import.js');
      let lastT = 0; const r = await pdfToDoc(f.data, (i, n, pct) => { const now = Date.now(); if (pct != null) { if (now - lastT > 1500) { lastT = now; toast(`Αναγνώριση κειμένου (OCR): σελίδα ${i} από ${n}, ${pct}%…`); } } else if (n > 3) toast(`Μετατροπή PDF: σελίδα ${i} από ${n}…`); });
      if (r.ocr) toast('Το PDF ήταν σαρωμένο: το κείμενο αναγνωρίστηκε με OCR. Έλεγξέ το για τυχόν λάθη αναγνώρισης.');
      setDocContent(r.html); const pg = r.page;
      if (pg) {
        const short = Math.min(pg.w, pg.h); const long = Math.max(pg.w, pg.h); state.page.orientation = pg.landscape ? 'landscape' : 'portrait';
        state.page.size = Math.abs(short - 12240) < 100 ? (long > 18000 ? 'Legal' : 'Letter') : Math.abs(short - 11906) < 150 ? 'A4' : Math.abs(short - 8391) < 100 ? 'A5' : Math.abs(short - 16838) < 150 ? 'A3' : 'Custom';
        if (state.page.size === 'Custom') { PAGE_SIZES.Custom = [Math.round(short / 15), Math.round(long / 15), short, long]; state.page.paperW = Math.round(short / 56.69); state.page.paperH = Math.round(long / 56.69); }
        const mg = pg.margins; const px = (tw) => Math.round((tw / 15) * 100) / 100; state.page.margins = 'custom'; state.page.custom = { t: px(mg.t), b: px(mg.b), l: px(mg.l), r: px(mg.r) };
        if (pg.header) state.page.header = pg.header; if (pg.footer) state.page.footer = pg.footer;
        if (pg.bodySize) state.page.design.bodySize = pg.bodySize; if (pg.bodyFont && !/^(Calibri|Carlito)$/i.test(pg.bodyFont)) state.page.design.bodyFont = pg.bodyFont;
      }
      f = { ...f, name: f.name.replace(/\.pdf$/i, '.docx'), path: null };
    } else if (ext === 'doc' || ext === 'dot') {
      const { docToDoc } = await import('../io/doc-import.js');
      const r = await docToDoc(f.data); setDocContent(r.html);
      const pg = r.page;
      if (pg) {
        if (pg.w && pg.h) { state.page.orientation = pg.landscape || pg.w > pg.h ? 'landscape' : 'portrait'; const short = Math.min(pg.w, pg.h); const long = Math.max(pg.w, pg.h); state.page.size = Math.abs(short - 12240) < 100 ? (long > 18000 ? 'Legal' : 'Letter') : Math.abs(short - 11906) < 150 ? 'A4' : Math.abs(short - 8391) < 100 ? 'A5' : Math.abs(short - 16838) < 150 ? 'A3' : 'Custom'; if (state.page.size === 'Custom') { PAGE_SIZES.Custom = [Math.round(short / 15), Math.round(long / 15), short, long]; state.page.paperW = Math.round(short / 56.69); state.page.paperH = Math.round(long / 56.69); } }
        if (pg.margins) { const mg = pg.margins; const px = (tw) => Math.round((tw / 15) * 100) / 100; const side = (v, k) => (typeof v === 'number' ? v : v[k]) * 15; const preset = Object.entries(MARGINS).find(([, v]) => ['t', 'b', 'l', 'r'].every((k) => Math.abs(mg[k] - side(v, k)) < 3)); if (preset) state.page.margins = preset[0]; else { state.page.margins = 'custom'; state.page.custom = { t: px(mg.t), b: px(mg.b), l: px(mg.l), r: px(mg.r) }; } }
        if (pg.header) state.page.header = pg.header; if (pg.footer) state.page.footer = pg.footer;
        if (pg.first?.firstDiff) { const su = (state.page.setup = { ...(state.page.setup || {}) }); su.firstDiff = true; su.headerFirst = pg.first.hf?.headerFirst || { left: '', right: '' }; su.footerFirst = pg.first.hf?.footerFirst || { left: '', right: '' }; }
      }
    } else {
      const text = new TextDecoder('utf-8').decode(f.data);
      let html;
      if (ext === 'html' || ext === 'htm') {
        const d = new DOMParser().parseFromString(text, 'text/html');
        d.querySelectorAll('script,style,iframe,object,embed,link,meta').forEach((n) => n.remove());
        d.querySelectorAll('*').forEach((n) => [...n.attributes].forEach((a) => { if (/^on/i.test(a.name)) n.removeAttribute(a.name); }));
        html = d.body.innerHTML;
      } else if (ext === 'md') html = mdToHtml(text);
      else html = text.split(/\r?\n/).map((l) => `<p>${l.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</p>`).join('');
      setDocContent(html);
    }
    // .doc → αποθήκευση ως .docx
    const name = /\.(doc|dot|dotx|dotm)$/i.test(f.name) ? f.name.replace(/\.[^.]+$/, '.docx') : f.name;
    const keepPath = /\.(doc|dot|dotx|dotm)$/i.test(f.name) ? null : f.path;
    applyPage();
    state.fileSize = f.data?.byteLength || 0;
    setDocName(name, keepPath);
    setDirty(false);
    addRecent(f);
    refreshStatus();
    editor.commands.focus('start');
    $('#canvas').scrollTop = 0;
    closeBackstage();
    window.dispatchEvent(new CustomEvent('doc-opened', { detail: { path: f.path || null, name: f.name, data: f.data } }));
  } catch (e) {
    console.error(e);
    if (f.strict) throw e;
    toast(escHtml(e.message || 'Δεν ήταν δυνατό το άνοιγμα του αρχείου.') + '<br><small>Δοκίμασε Αρχείο → Άνοιγμα → «Άνοιγμα και επιδιόρθωση».</small>', null, true);
  }
}
export function pageForExport() {
  const d = pageDims();
  return { wTw: d.wTw, hTw: d.hTw, landscape: d.land, marginTw: d.ml * 15, margins: { t: d.mt * 15, b: d.mb * 15, l: d.ml * 15, r: d.mr * 15 }, contentWidthPx: d.w - d.ml - d.mr, header: state.page.header, footer: state.page.footer, design: state.page.design, theme: THEMES[state.page.design?.theme] || THEMES.doc, props: state.page.props, fieldValues: fieldCtx.values(), styles: state.page.styles, setup: state.page.setup || {}, notes: state.page.notes || null, pageNum: state.page.pageNum || null, gutterL: d.gutterL * 15, gutterT: d.gutterT * 15, gutter: d.gutter * 15, sizes: PAGE_SIZES, toaCats: state.page.toaCats || null, indexCfg: state.page.indexCfg || null };
}
/** Οι τύποι του «Αποθήκευση ως», με τη σειρά του Word. `read`: η εφαρμογή μπορεί να τον ξανανοίξει. */
export const SAVE_FORMATS = [
  { id: 'docx', ext: 'docx', name: 'Έγγραφο Word (*.docx)', desc: 'Η κανονική μορφή του Word. Κρατά όλη τη μορφοποίηση.', read: true },
  { id: 'docm', ext: 'docm', name: 'Έγγραφο Word με δυνατότητα μακροεντολών (*.docm)', desc: 'Όπως το .docx, για έγγραφα με μακροεντολές (το DOC δεν εκτελεί μακροεντολές).', read: true },
  { id: 'dotx', ext: 'dotx', name: 'Πρότυπο Word (*.dotx)', desc: 'Πρότυπο για νέα έγγραφα.', read: true },
  { id: 'dotm', ext: 'dotm', name: 'Πρότυπο Word με δυνατότητα μακροεντολών (*.dotm)', desc: 'Πρότυπο με μακροεντολές.', read: true },
  { id: 'doc', ext: 'doc', name: 'Έγγραφο Word 97-2003 (*.doc)', desc: 'Για πολύ παλιές εκδόσεις του Word. Κρατά κείμενο, μορφοποίηση, επικεφαλίδες, λίστες, πίνακες και εικόνες.', read: true },
  { id: 'xps', ext: 'xps', name: 'Έγγραφο XPS (*.xps)', desc: 'Σταθερή διάταξη σελίδων για το Πρόγραμμα προβολής XPS των Windows· φαίνεται όπως στην εκτύπωση.' },
  { id: 'pdf', ext: 'pdf', name: 'PDF (*.pdf)', desc: 'Για αποστολή και εκτύπωση· φαίνεται ίδιο σε κάθε υπολογιστή.' },
  { id: 'mht', ext: 'mht', name: 'Ιστοσελίδα μονού αρχείου (*.mht; *.mhtml)', desc: 'Η σελίδα και οι εικόνες της σε ένα αρχείο.', read: true },
  { id: 'html', ext: 'htm', name: 'Ιστοσελίδα (*.htm; *.html)', desc: 'Για δημοσίευση στο διαδίκτυο.', read: true },
  { id: 'htmlf', ext: 'htm', name: 'Ιστοσελίδα, φιλτραρισμένη (*.htm; *.html)', desc: 'Καθαρή HTML, χωρίς σχόλια, αλλαγές και ειδικές πληροφορίες της εφαρμογής.', read: true },
  { id: 'rtf', ext: 'rtf', read: true, name: 'Μορφή εμπλουτισμένου κειμένου (*.rtf)', desc: 'Ανοίγει σχεδόν σε κάθε επεξεργαστή κειμένου (WordPad, παλιές εκδόσεις Word).' },
  { id: 'txt', ext: 'txt', name: 'Απλό κείμενο (*.txt)', desc: 'Μόνο το κείμενο, χωρίς μορφοποίηση (επιλογή κωδικοποίησης στις Επιλογές αποθήκευσης).', read: true },
  { id: 'xml', ext: 'xml', name: 'Έγγραφο XML του Word (*.xml)', desc: 'Όλο το έγγραφο Word σε ένα αρχείο XML.', read: true },
  { id: 'xml2003', ext: 'xml', name: 'Έγγραφο XML του Word 2003 (*.xml)', desc: 'Η παλιά μορφή XML του Word 2003 (βασική μορφοποίηση).', read: true },
  { id: 'strict', ext: 'docx', name: 'Έγγραφο Strict Open XML (*.docx)', desc: 'Η αυστηρή εκδοχή του προτύπου ISO/IEC 29500.', read: true },
  { id: 'odt', ext: 'odt', name: 'Κείμενο OpenDocument (*.odt)', desc: 'Για LibreOffice, OpenOffice και Google Docs.', read: true },
  { id: 'md', ext: 'md', name: 'Markdown (*.md)', desc: 'Απλό κείμενο με σήμανση μορφοποίησης.', read: true },
];
const fmtByExt = (ext) => SAVE_FORMATS.find((f) => f.ext === ext || (ext === 'html' && f.id === 'html') || (ext === 'mhtml' && f.id === 'mht'));

if (typeof window !== 'undefined') window.__docSerialize = () => serialize((state.name || 'Έγγραφο').replace(/\.[^.]+$/, '') + '.docx');
export async function serialize(name, formatId) {
  window.__docPageInk?.commit();
  const ext = name.split('.').pop().toLowerCase();
  const id = formatId || fmtByExt(ext)?.id || 'docx';
  const title = name.replace(/\.[^.]+$/, '');
  commands.syncFields?.();
  const F = () => import('../io/formats.js');
  if (id === 'txt') { const { encodeText } = await import('../io/formats2.js'); return encodeText(editor.getText({ blockSeparator: '\n' }), store.get('txtEnc', 'utf-8'), { bom: store.get('txtBom', false), eol: store.get('txtEol', 'crlf') }); }
  if (id === 'xml2003') { const { jsonToWord2003 } = await import('../io/formats2.js'); return new TextEncoder().encode(jsonToWord2003(editor.getJSON(), state.page.props || {})); }
  if (id === 'doc') { const { jsonToDoc, prepareImages } = await import('../io/doc-export.js'); const json = editor.getJSON(); return jsonToDoc(json, pageForExport(), await prepareImages(json)); }
  if (id === 'md') return new TextEncoder().encode(jsonToMd(editor.getJSON()));
  if (id === 'html' || id === 'htmlf') { const enc = store.get('webEnc', 'utf-8'); let page = (await F()).htmlPage(editor.getHTML(), title, id === 'htmlf'); if (enc !== 'utf-8') page = page.replace(/charset=["']?utf-8["']?/i, `charset=${enc}`); if (store.get('webScreen', '')) page = page.replace('</head>', `<style>body{max-width:${store.get('webScreen')}px;margin:0 auto}</style></head>`); const { encodeText } = await import('../io/formats2.js'); return enc === 'utf-8' ? new TextEncoder().encode(page) : encodeText(page, enc, { eol: 'lf' }); }
  if (id === 'mht') { const f = await F(); return f.htmlToMht(f.htmlPage(editor.getHTML(), title)); }
  if (id === 'rtf') return (await F()).jsonToRtf(editor.getJSON(), pageForExport());
  if (id === 'odt') return (await F()).jsonToOdt(editor.getJSON(), pageForExport());
  if (id === 'xps') return (await import('../io/xps.js')).buildXps(editor, state.page.props || {});
  const { htmlDocToDocx } = await import('../io/docx-export.js');
  const blob = await htmlDocToDocx(editor.getJSON(), pageForExport());
  const { patchDocx } = await import('../io/docprops.js');
  const DOC_KEYS = ['design', 'setup', 'notes', 'sources', 'captionLabels', 'captionFmt', 'indexCfg', 'themeDefs', 'listDefs', 'docVars', 'styles', 'sens', 'autoLinks', 'noSpell', 'pageNum', 'lineNumCfg', 'colsCfg', 'hyphenCfg', 'paperW', 'paperH', 'restrict', 'toaCats', 'signatures'];
  const docState = Object.fromEntries(DOC_KEYS.filter((k) => state.page[k] != null).map((k) => [k, state.page[k]]));
  // επεξεργάσιμα δεδομένα αντικειμένων (γραφήματα, σχήματα, εικονίδια, SmartArt, εφέ εικόνας) ανά σειρά εικόνας
  const objs = []; let oi = 0; editor.state.doc.descendants((n) => { if (n.type.name === 'image') { const a = n.attrs; if (a.chart || a.shape || a.icon || a.smartart || a.fx || a.ink || a.decorative || a.model3d || a.group || a.rot3d || a.sigline) objs.push({ i: oi, chart: a.chart, shape: a.shape, icon: a.icon, smartart: a.smartart, fx: a.fx, ink: a.ink, decorative: a.decorative, model3d: a.model3d, group: a.group, rot3d: a.rot3d, sigline: a.sigline }); oi++; } return true; });
  if (objs.length) docState.objs = objs;
  const { lastCcs, lastRevs, lastRepeats, lastOles, lastAxs } = await import('../io/docx-export.js'); const { ccDisplay } = await import('../editor/contentcontrol.js');
  if (lastCcs.length) docState.ccs = lastCcs;
  if (state.page.template) docState.template = state.page.template;
  const docx = await patchDocx(new Uint8Array(await blob.arrayBuffer()), { props: state.page.props, stats: state.page.stats, customProps: state.page.customProps || [], paperSrc: state.page.paperSrc, setup: state.page.setup || {}, docState, sources: state.page.sources || null, ccs: lastCcs, ccText: ccDisplay, revs: lastRevs, repeats: lastRepeats, oles: lastOles, axs: lastAxs });
  let out = docx;
  try { out = await (await import('./formats18.js')).postDocx(out); } catch (e) { console.warn('postDocx', e); }
  if (id === 'xml') return (await F()).docxToFlatXml(out);
  if (id === 'strict') return (await import('../io/formats2.js')).transitionalToStrict(out);
  if (['docm', 'dotx', 'dotm'].includes(id)) out = await (await F()).docxAs(out, id);
  if (['docm', 'dotm'].includes(id)) { await (await import('../vba/macros.js')).beforeSave(id); out = await (await import('./partB6.js')).injectVba(out); }
  else if (['docx', 'dotx', 'strict'].includes(id)) (await import('../vba/macros.js')).beforeSave(id);
  return (await import('./sec20.js')).encryptIfNeeded(out);
}

/** PDF: στην εφαρμογή Windows γράφεται κατευθείαν σε αρχείο· στον browser μέσω εκτύπωσης. */
async function savePdf(path, name) {
  const B6 = await import('./partB6.js'); const opts = await B6.pdfOptions(); if (!opts) return null;
  if (!P.isDesktop) { printNow(); toast('Διάλεξε «Αποθήκευση ως PDF» στο παράθυρο εκτύπωσης.'); return null; }
  closeBackstage();
  await new Promise((r) => setTimeout(r, 200));
  const { invoke } = await import('@tauri-apps/api/core');
  const marks = B6.headingPages();
  const { printWysiwyg } = await import('../editor/pagelayout.js'); const undoWys = store.get('printWysiwyg', true) ? printWysiwyg(editor) : null;
  try { await invoke('print_to_pdf', { path }); } finally { undoWys?.(); }
  try { await B6.pdfPost(path, opts, marks); } catch (e) { console.warn('pdfPost', e); }
  return path || name;
}

/** Αποθήκευση με επιλεγμένο τύπο (Αποθήκευση ως). */
/** Αποθήκευση με επιλεγμένο τύπο. Με `copy`, γράφεται αντίγραφο και το τρέχον έγγραφο κρατά το όνομά του. */
export async function saveWithFormat(formatId, baseName, { copy = false } = {}) {
  const f = SAVE_FORMATS.find((x) => x.id === formatId) || SAVE_FORMATS[0];
  if (f.id === 'xps') copy = true; // εξαγωγή: το τρέχον έγγραφο κρατά το όνομα και τη μορφή του
  const name = `${(baseName || 'Έγγραφο').replace(/[\\/:*?"<>|]/g, '_')}.${f.ext}`;
  try {
    let path = null;
    if (P.isDesktop) {
      path = await (await import('@tauri-apps/plugin-dialog')).save({ defaultPath: name, filters: [{ name: f.name.replace(/\s*\(.*\)$/, ''), extensions: f.id === 'mht' ? ['mht', 'mhtml'] : f.ext === 'htm' ? ['htm', 'html'] : [f.ext] }] });
      if (!path) return false;
      if (!/\.[a-z0-9]{2,5}$/i.test(P.baseName(path))) path += '.' + f.ext;
      await backupBeforeWrite(path);
    }
    beforeSave();
    let saved;
    if (f.id === 'pdf') { saved = await savePdf(path, name); if (!saved) return false; }
    else saved = await P.saveFile(await serialize(path ? P.baseName(path) : name, f.id), { path, suggestedName: name });
    if (!saved) return false;
    if (copy) toast(`Αποθηκεύτηκε αντίγραφο: ${escHtml(P.baseName(saved))}`);
    else if (f.read) {
      // όπως στο Word: το έγγραφο συνεχίζει με το νέο όνομα
      setDocName(P.baseName(saved), P.isDesktop ? saved : null);
      setDirty(false); clearDraft();
      if (P.isDesktop) addRecent({ name: P.baseName(saved), path: saved });
    } else toast(`Αποθηκεύτηκε ως ${escHtml(f.name.replace(/\s*\(.*\)$/, ''))}: ${escHtml(P.baseName(saved))}`);
    closeBackstage();
    return true;
  } catch (e) {
    console.error(e);
    toast('Η αποθήκευση απέτυχε: ' + escHtml(e.message || e), null, true);
    return false;
  }
}

/** «Πάντα δημιουργία αντιγράφου ασφαλείας» (Επιλογές → Για προχωρημένους): κρατά την προηγούμενη έκδοση ως .wbk. */
async function backupBeforeWrite(path) {
  if (!P.isDesktop || !path || !store.get('backupCopy', false)) return;
  try { const { invoke } = await import('@tauri-apps/api/core'); await invoke('backup_file', { path }); } catch (e) { console.warn(e); }
}
const NATIVE = /\.(docx|docm|dotx|dotm|txt|html?|md)$/i;
export async function save(as = false) {
  if (as) { openBackstage('saveas'); return false; }
  if (!state.path) {
    const fmt = store.get('defaultFormat', 'docx');
    if (!P.isDesktop) return saveWithFormat(fmt === 'html' ? 'html' : fmt, state.name === 'Χωρίς τίτλο' ? 'Έγγραφο' : state.name.replace(/\.[^.]+$/, ''));
    return saveWithFormat(fmt, state.name === 'Χωρίς τίτλο' ? 'Έγγραφο' : state.name.replace(/\.[^.]+$/, ''));
  }
  if (!NATIVE.test(state.path)) return saveWithFormat('docx', P.baseName(state.path).replace(/\.[^.]+$/, ''));
  if (state.readOnly) { toast('Το έγγραφο άνοιξε μόνο για ανάγνωση. Αποθήκευσέ το με νέο όνομα.'); openBackstage('saveas'); return false; }
  try {
    await backupBeforeWrite(state.path);
    beforeSave();
    const bytes = await serialize(P.baseName(state.path));
    const saved = await P.saveFile(bytes, { path: state.path, suggestedName: P.baseName(state.path) });
    if (!saved) return false;
    setDocName(P.baseName(saved), saved);
    setDirty(false);
    window.dispatchEvent(new CustomEvent('doc-saved', { detail: { bytes, path: saved } }));
    clearDraft();
    addRecent({ name: P.baseName(saved), path: saved });
    return true;
  } catch (e) {
    console.error(e);
    toast('Η αποθήκευση απέτυχε: ' + escHtml(e.message || e), null, true);
    return false;
  }
}
export async function confirmDiscard() {
  if (!state.dirty) return true;
  const r = await dialog('Μη αποθηκευμένες αλλαγές', `<p>Θέλεις να αποθηκεύσεις τις αλλαγές στο «${escHtml(state.name)}»;</p>`, [
    { label: 'Άκυρο', value: 'cancel' }, { label: 'Χωρίς αποθήκευση', value: 'discard' }, { label: 'Αποθήκευση', value: 'save', primary: true },
  ]);
  if (r === 'save') return save();
  return r === 'discard';
}
export async function newDoc(tpl) {
  if (!(await confirmDiscard())) return;
  state.page = defaultPage();
  let html = '<p></p>';
  if (tpl?.startsWith('p:')) { const t = personalTemplates().find((x) => x.name === tpl.slice(2)); if (t) { html = t.html; if (t.page) state.page = { ...state.page, ...JSON.parse(JSON.stringify(t.page)) }; } }
  else if (TEMPLATES[tpl]) { html = TEMPLATES[tpl].html(); if (TEMPLATES[tpl].footer) state.page.footer = { ...TEMPLATES[tpl].footer }; }
  setDocContent(html);
  stampNewDoc();
  applyPage(); setDocName('Χωρίς τίτλο', null); setDirty(false); closeBackstage(); editor.commands.focus('start');
  window.dispatchEvent(new CustomEvent('doc-new'));
}
export async function openDoc() {
  if (!(await confirmDiscard())) return;
  const f = await P.openFile();
  if (f) loadFile(f);
}
export function openBackstage(page = 'home') {
  $('#backstage').hidden = false;
  $$('.bs-page').forEach((p) => (p.hidden = p.dataset.bsPage !== page));
  $$('.bs-nav [data-bs]').forEach((b) => b.classList.toggle('on', b.dataset.bs === page));
  if (page === 'home') {
    const h = new Date().getHours();
    $('#greeting').textContent = h < 12 ? 'Καλημέρα' : h < 18 ? 'Καλό απόγευμα' : 'Καλησπέρα';
    renderRecent();
  }
  if (page === 'settings') {
    const s = getUpdateSettings();
    $('#updFreq').value = s.freq; $('#updAuto').checked = s.auto;
    $('#updLast').textContent = s.last ? new Date(s.last).toLocaleString('el-GR') : 'Δεν έχει γίνει ακόμη';
    $('#autoSave').checked = store.get('autoSave', true);
    $('#spellSetting').checked = store.get('spell', true);
    $('#userName').value = store.get('user', 'Χρήστης');
    loadOptions();
  }
  if (page === 'info') renderInfo();
  if (page === 'print') setTimeout(renderPreview, 30);
  if (page === 'saveas') renderSaveAs();
  onBackstagePage(page);
}
function renderSaveAs() {
  const sel = $('#saType');
  if (!sel.options.length) sel.innerHTML = SAVE_FORMATS.map((f) => `<option value="${f.id}">${escHtml(f.name)}</option>`).join('');
  const ext = (state.path || state.name).split('.').pop().toLowerCase();
  sel.value = fmtByExt(ext)?.id || store.get('defaultFormat', 'docx');
  $('#saName').value = state.name === 'Χωρίς τίτλο' ? 'Έγγραφο' : state.name.replace(/\.[^.]+$/, '');
  $('#saDesc').textContent = SAVE_FORMATS.find((f) => f.id === sel.value)?.desc || '';
  $('#saFolder').textContent = state.path ? state.path.replace(/[\\/][^\\/]+$/, '') : (P.isDesktop ? 'Θα επιλέξεις φάκελο στο επόμενο βήμα' : 'Λήψεις του browser');
  setTimeout(() => { $('#saName').focus(); $('#saName').select(); }, 30);
}
export function closeBackstage() { $('#backstage').hidden = true; }
/* ================= Updates UI ================= */
export const updateUI = {
  notify: toast,
  status: (text, onClick) => { const el = $('#stUpdate'); el.hidden = !text; el.textContent = text; el.onclick = onClick || null; },
  isDirty: () => state.dirty,
  confirm: (m) => P.confirmBox(m),
};
/* ================= Autosave & draft recovery ================= */
// Το αντίγραφο ανάκτησης γράφεται μόνο όταν άλλαξε το έγγραφο από την τελευταία φορά.
let docVersion = 0;
 let draftVersion = 0;
export function noteChange() { docVersion++; }
export function clearDraft() { draftVersion = docVersion; store.set('draft', null); }
/* ---------- Αρχείο: πληροφορίες, εξαγωγή, κλείσιμο ---------- */
export async function exportAs(ext) {
  return saveWithFormat(ext === 'html' ? 'html' : ext, state.name.replace(/\.[^.]+$/, '') || 'Έγγραφο');
}
export function refreshUser() {
  const u = store.get('user', 'Χρήστης');
  $('#userAvatar').textContent = (store.get('initials', '') || u.trim()[0] || 'Χ').toUpperCase().slice(0, 2);
  $('#userAvatar').title = u;
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  $('#saType').addEventListener('change', (e) => { $('#saDesc').textContent = SAVE_FORMATS.find((f) => f.id === e.target.value)?.desc || ''; });
  $('#saName').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); commands.saveAsGo(); } });
  commands.saveAsGo = () => saveWithFormat($('#saType').value, $('#saName').value.trim() || 'Έγγραφο').then((ok) => { if (ok) { state.readOnly = false; updateTitleFlags(); } });
  commands.saveCopyGo = () => saveWithFormat($('#saType').value, $('#saName').value.trim() || 'Έγγραφο', { copy: true });
  /* ================= Drag & drop ================= */
  document.addEventListener('dragover', (e) => { if (e.dataTransfer?.types.includes('Files')) e.preventDefault(); });
  document.addEventListener('drop', async (e) => {
    const f = e.dataTransfer?.files?.[0];
    if (!f || f.type.startsWith('image/')) return;
    if (!/\.(docx|docm|dotx|dotm|doc|txt|html?|md|rtf|odt|xml|mht|mhtml)$/i.test(f.name)) return;
    e.preventDefault();
    if (!(await confirmDiscard())) return;
    loadFile({ name: f.name, path: null, data: await f.arrayBuffer() });
  });
  setInterval(() => {
    if (!state.dirty || docVersion === draftVersion || !store.get('recovery', true)) return;
    draftVersion = docVersion;
    if (location.search.includes('docview=')) return;
    store.set('draft', { html: editor.getHTML(), name: state.name, path: state.path, page: state.page, at: Date.now() });
  }, 5000);
  commands.saveDraftNow = () => { if (state.dirty) store.set('draft', { html: editor.getHTML(), name: state.name, path: state.path, page: state.page, at: Date.now() }); };
  commands.closeDoc = () => newDoc();
  /* ---------- Γραμμή τίτλου ---------- */
  $('#autoSaveTop').checked = store.get('autoSave', true);
  $('#autoSaveTop').addEventListener('change', (e) => { store.set('autoSave', e.target.checked); if (e.target.checked && !state.path && P.isDesktop) save(); });
  refreshUser();
}
