// Αρχεία: άνοιγμα, αποθήκευση, εξαγωγή, πρότυπα, πρόσφατα, Backstage, ανάκτηση.
import { $, $$, MARGINS, commands, defaultPage, escHtml, state, store } from '../app/context.js';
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
  editor.commands.setContent(html || '<p></p>', { emitUpdate: false });
  editor.storage.trackChanges.enabled = tc;
  state.commentsClosedByUser = false;
  refreshSides();
}
export async function loadFile(f) {
  const ext = f.name.split('.').pop().toLowerCase();
  try {
    state.page = defaultPage();
    if (['docx', 'docm', 'dotx', 'dotm'].includes(ext)) {
      const { docxToHtml } = await import('../io/docx-import.js');
      const { html, page } = await docxToHtml(f.data);
      setDocContent(html);
      if (page) {
        state.page.orientation = page.landscape || page.w > page.h ? 'landscape' : 'portrait';
        const short = Math.min(page.w, page.h); const long = Math.max(page.w, page.h);
        state.page.size = Math.abs(short - 12240) < 100 ? (long > 18000 ? 'Legal' : 'Letter') : Math.abs(short - 8391) < 100 ? 'A5' : Math.abs(short - 16838) < 150 ? 'A3' : 'A4';
        // περιθώρια: προκαθορισμένα αν ταιριάζουν, αλλιώς ακριβώς όπως στο αρχείο
        const mg = page.margins; const px = (tw) => Math.round(tw / 15);
        const side = (v, k) => (typeof v === 'number' ? v : v[k]) * 15;
        const preset = mg && Object.entries(MARGINS).find(([, v]) => ['t', 'b', 'l', 'r'].every((k) => Math.abs(mg[k] - side(v, k)) < 30));
        if (!mg) state.page.margins = 'normal';
        else if (preset) state.page.margins = preset[0];
        else { state.page.margins = 'custom'; state.page.custom = { t: px(mg.t), b: px(mg.b), l: px(mg.l), r: px(mg.r) }; }
        if (page.header) state.page.header = page.header;
        if (page.footer) state.page.footer = page.footer;
        if (page.pageColor) state.page.design.pageColor = page.pageColor;
        if (page.pageBorder) state.page.design.pageBorder = page.pageBorder;
        if (page.lineNumbers) state.page.design.lineNumbers = true;
        if (page.props) state.page.props = { ...state.page.props, ...page.props };
      }
      if (ext === 'docm' || ext === 'dotm') toast('Το αρχείο περιέχει μακροεντολές. Για την ασφάλειά σου, οι μακροεντολές δεν εκτελούνται.');
    } else if (ext === 'doc' || ext === 'dot') {
      const { docToHtml } = await import('../io/doc-import.js');
      setDocContent(docToHtml(f.data));
      toast('Το παλιό αρχείο .doc άνοιξε μόνο με το κείμενό του. Αποθήκευσέ το ως .docx για να κρατάει όλη τη μορφοποίηση από εδώ και πέρα.');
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
    setDocName(name, keepPath);
    setDirty(false);
    addRecent(f);
    refreshStatus();
    editor.commands.focus('start');
    $('#canvas').scrollTop = 0;
    closeBackstage();
  } catch (e) {
    console.error(e);
    toast(escHtml(e.message || 'Δεν ήταν δυνατό το άνοιγμα του αρχείου.'), null, true);
  }
}
function pageForExport() {
  const d = pageDims();
  return { wTw: d.wTw, hTw: d.hTw, landscape: d.land, marginTw: d.ml * 15, margins: { t: d.mt * 15, b: d.mb * 15, l: d.ml * 15, r: d.mr * 15 }, contentWidthPx: d.w - d.ml - d.mr, header: state.page.header, footer: state.page.footer, design: state.page.design, theme: THEMES[state.page.design?.theme] || THEMES.grafida, props: state.page.props, fieldValues: fieldCtx.values() };
}
/** Οι τύποι του «Αποθήκευση ως», με τη σειρά του Word. `read`: η εφαρμογή μπορεί να τον ξανανοίξει. */
export const SAVE_FORMATS = [
  { id: 'docx', ext: 'docx', name: 'Έγγραφο Word (*.docx)', desc: 'Η κανονική μορφή του Word. Κρατά όλη τη μορφοποίηση.', read: true },
  { id: 'docm', ext: 'docm', name: 'Έγγραφο Word με δυνατότητα μακροεντολών (*.docm)', desc: 'Όπως το .docx, για έγγραφα με μακροεντολές (το DOC δεν εκτελεί μακροεντολές).', read: true },
  { id: 'dotx', ext: 'dotx', name: 'Πρότυπο Word (*.dotx)', desc: 'Πρότυπο για νέα έγγραφα.', read: true },
  { id: 'dotm', ext: 'dotm', name: 'Πρότυπο Word με δυνατότητα μακροεντολών (*.dotm)', desc: 'Πρότυπο με μακροεντολές.', read: true },
  { id: 'pdf', ext: 'pdf', name: 'PDF (*.pdf)', desc: 'Για αποστολή και εκτύπωση· φαίνεται ίδιο σε κάθε υπολογιστή.' },
  { id: 'mht', ext: 'mht', name: 'Ιστοσελίδα μονού αρχείου (*.mht; *.mhtml)', desc: 'Η σελίδα και οι εικόνες της σε ένα αρχείο.' },
  { id: 'html', ext: 'htm', name: 'Ιστοσελίδα (*.htm; *.html)', desc: 'Για δημοσίευση στο διαδίκτυο.', read: true },
  { id: 'htmlf', ext: 'htm', name: 'Ιστοσελίδα, φιλτραρισμένη (*.htm; *.html)', desc: 'Καθαρή HTML, χωρίς σχόλια, αλλαγές και ειδικές πληροφορίες της εφαρμογής.', read: true },
  { id: 'rtf', ext: 'rtf', name: 'Μορφή εμπλουτισμένου κειμένου (*.rtf)', desc: 'Ανοίγει σχεδόν σε κάθε επεξεργαστή κειμένου (WordPad, παλιές εκδόσεις Word).' },
  { id: 'txt', ext: 'txt', name: 'Απλό κείμενο (*.txt)', desc: 'Μόνο το κείμενο, χωρίς μορφοποίηση (UTF-8).', read: true },
  { id: 'xml', ext: 'xml', name: 'Έγγραφο XML του Word (*.xml)', desc: 'Όλο το έγγραφο Word σε ένα αρχείο XML.' },
  { id: 'odt', ext: 'odt', name: 'Κείμενο OpenDocument (*.odt)', desc: 'Για LibreOffice, OpenOffice και Google Docs.' },
  { id: 'md', ext: 'md', name: 'Markdown (*.md)', desc: 'Απλό κείμενο με σήμανση μορφοποίησης.', read: true },
];
const fmtByExt = (ext) => SAVE_FORMATS.find((f) => f.ext === ext || (ext === 'html' && f.id === 'html') || (ext === 'mhtml' && f.id === 'mht'));

export async function serialize(name, formatId) {
  const ext = name.split('.').pop().toLowerCase();
  const id = formatId || fmtByExt(ext)?.id || 'docx';
  const title = name.replace(/\.[^.]+$/, '');
  const F = () => import('../io/formats.js');
  if (id === 'txt') return new TextEncoder().encode(editor.getText({ blockSeparator: '\n' }));
  if (id === 'md') return new TextEncoder().encode(jsonToMd(editor.getJSON()));
  if (id === 'html' || id === 'htmlf') return new TextEncoder().encode((await F()).htmlPage(editor.getHTML(), title, id === 'htmlf'));
  if (id === 'mht') { const f = await F(); return f.htmlToMht(f.htmlPage(editor.getHTML(), title)); }
  if (id === 'rtf') return (await F()).jsonToRtf(editor.getJSON(), pageForExport());
  if (id === 'odt') return (await F()).jsonToOdt(editor.getJSON(), pageForExport());
  const { htmlDocToDocx } = await import('../io/docx-export.js');
  const blob = await htmlDocToDocx(editor.getJSON(), pageForExport());
  const docx = new Uint8Array(await blob.arrayBuffer());
  if (id === 'xml') return (await F()).docxToFlatXml(docx);
  if (['docm', 'dotx', 'dotm'].includes(id)) return (await F()).docxAs(docx, id);
  return docx;
}

/** PDF: στην εφαρμογή Windows γράφεται κατευθείαν σε αρχείο· στον browser μέσω εκτύπωσης. */
async function savePdf(path, name) {
  if (!P.isDesktop) { printNow(); toast('Διάλεξε «Αποθήκευση ως PDF» στο παράθυρο εκτύπωσης.'); return null; }
  closeBackstage();
  await new Promise((r) => setTimeout(r, 200));
  const { invoke } = await import('@tauri-apps/api/core');
  await invoke('print_to_pdf', { path });
  return path || name;
}

/** Αποθήκευση με επιλεγμένο τύπο (Αποθήκευση ως). */
export async function saveWithFormat(formatId, baseName) {
  const f = SAVE_FORMATS.find((x) => x.id === formatId) || SAVE_FORMATS[0];
  const name = `${(baseName || 'Έγγραφο').replace(/[\\/:*?"<>|]/g, '_')}.${f.ext}`;
  try {
    let path = null;
    if (P.isDesktop) {
      path = await (await import('@tauri-apps/plugin-dialog')).save({ defaultPath: name, filters: [{ name: f.name.replace(/\s*\(.*\)$/, ''), extensions: f.id === 'mht' ? ['mht', 'mhtml'] : f.ext === 'htm' ? ['htm', 'html'] : [f.ext] }] });
      if (!path) return false;
      if (!/\.[a-z0-9]{2,5}$/i.test(P.baseName(path))) path += '.' + f.ext;
    }
    let saved;
    if (f.id === 'pdf') { saved = await savePdf(path, name); if (!saved) return false; }
    else saved = await P.saveFile(await serialize(path ? P.baseName(path) : name, f.id), { path, suggestedName: name });
    if (!saved) return false;
    if (f.read) {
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

const NATIVE = /\.(docx|docm|dotx|dotm|txt|html?|md)$/i;
export async function save(as = false) {
  if (as) { openBackstage('saveas'); return false; }
  if (!state.path) {
    const fmt = store.get('defaultFormat', 'docx');
    if (!P.isDesktop) return saveWithFormat(fmt === 'html' ? 'html' : fmt, state.name === 'Χωρίς τίτλο' ? 'Έγγραφο' : state.name.replace(/\.[^.]+$/, ''));
    return saveWithFormat(fmt, state.name === 'Χωρίς τίτλο' ? 'Έγγραφο' : state.name.replace(/\.[^.]+$/, ''));
  }
  if (!NATIVE.test(state.path)) return saveWithFormat('docx', P.baseName(state.path).replace(/\.[^.]+$/, ''));
  try {
    const bytes = await serialize(P.baseName(state.path));
    const saved = await P.saveFile(bytes, { path: state.path, suggestedName: P.baseName(state.path) });
    if (!saved) return false;
    setDocName(P.baseName(saved), saved);
    setDirty(false);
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
const TEMPLATES = {
  letter: () => `<p style="text-align:right">${new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' })}</p><p><strong>Προς:</strong> Όνομα παραλήπτη<br>Διεύθυνση</p><p><strong>Θέμα:</strong> </p><p>Αγαπητέ/ή κύριε/κυρία,</p><p>Γράψε εδώ το κείμενο της επιστολής σου.</p><p>Με εκτίμηση,</p><p>Το όνομά σου</p>`,
  report: () => `<p class="doc-title-style">Τίτλος αναφοράς</p><p>Υπότιτλος · ${new Date().toLocaleDateString('el-GR')}</p><div data-toc></div><h1>Εισαγωγή</h1><p>Περίγραψε τον σκοπό της αναφοράς.</p><h1>Ευρήματα</h1><h2>Πρώτο εύρημα</h2><p>Κείμενο…</p><h2>Δεύτερο εύρημα</h2><p>Κείμενο…</p><h1>Συμπεράσματα</h1><p>Κείμενο…</p>`,
  invoice: () => `<p class="doc-title-style">ΤΙΜΟΛΟΓΙΟ</p><p><strong>Αριθμός:</strong> 0001 · <strong>Ημερομηνία:</strong> ${new Date().toLocaleDateString('el-GR')}</p><table><tbody><tr><td><p><strong>Εκδότης</strong></p><p>Επωνυμία</p><p>ΑΦΜ · ΔΟΥ</p><p>Διεύθυνση</p></td><td><p><strong>Πελάτης</strong></p><p>Επωνυμία</p><p>ΑΦΜ · ΔΟΥ</p><p>Διεύθυνση</p></td></tr></tbody></table><p></p><table data-tstyle="banded"><tbody><tr><th><p>Περιγραφή</p></th><th><p>Ποσότητα</p></th><th><p>Τιμή μονάδας (€)</p></th><th><p>Σύνολο (€)</p></th></tr><tr><td><p>Υπηρεσία ή προϊόν</p></td><td><p>1</p></td><td><p>0,00</p></td><td><p>0,00</p></td></tr><tr><td><p></p></td><td><p></p></td><td><p></p></td><td><p></p></td></tr></tbody></table><p style="text-align:right">Καθαρή αξία: 0,00 €</p><p style="text-align:right">ΦΠΑ 24%: 0,00 €</p><p style="text-align:right"><strong>Σύνολο πληρωμής: 0,00 €</strong></p><p>Τρόπος πληρωμής: Τραπεζική κατάθεση · IBAN: </p>`,
  notes: () => `<p class="doc-title-style">Σημειώσεις σύσκεψης</p><p><strong>Ημερομηνία:</strong> ${new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' })} · <strong>Ώρα:</strong> · <strong>Τοποθεσία:</strong> </p><h2>Συμμετέχοντες</h2><ul><li><p>Όνομα</p></li></ul><h2>Θέματα συζήτησης</h2><ol><li><p>Θέμα</p></li></ol><h2>Αποφάσεις</h2><ul><li><p>Απόφαση</p></li></ul><h2>Ενέργειες</h2><ul data-type="taskList"><li data-type="taskItem" data-checked="false"><p>Ενέργεια — Υπεύθυνος — Προθεσμία</p></li></ul><h2>Επόμενη σύσκεψη</h2><p></p>`,
  cv: () => `<p class="doc-title-style">Ονοματεπώνυμο</p><p>Email · Τηλέφωνο · Πόλη</p><h1>Προφίλ</h1><p>Σύντομη περιγραφή του εαυτού σου.</p><h1>Εμπειρία</h1><h3>Θέση — Εταιρεία (2022–σήμερα)</h3><ul><li><p>Βασικό επίτευγμα</p></li></ul><h1>Σπουδές</h1><h3>Πτυχίο — Ίδρυμα (Έτος)</h3><h1>Δεξιότητες</h1><ul><li><p>Δεξιότητα</p></li></ul>`,
};
export async function newDoc(tpl) {
  if (!(await confirmDiscard())) return;
  state.page = defaultPage();
  if (tpl === 'report') state.page.footer = { left: '', right: 'Σελίδα {page} από {total}' };
  setDocContent(TEMPLATES[tpl]?.() || '<p></p>');
  applyPage(); setDocName('Χωρίς τίτλο', null); setDirty(false); closeBackstage(); editor.commands.focus('start');
}
export async function openDoc() {
  if (!(await confirmDiscard())) return;
  const f = await P.openFile();
  if (f) loadFile(f);
}
function addRecent(f) {
  if (!f.path) return;
  const list = store.get('recent', []).filter((r) => r.path !== f.path);
  list.unshift({ name: f.name, path: f.path, at: Date.now() });
  store.set('recent', list.slice(0, Math.max(0, +store.get('recentN', 12) || 0)));
}
function renderRecent() {
  const ul = $('#recentList');
  const list = store.get('recent', []).slice(0, Math.max(0, +store.get('recentN', 12) || 0));
  ul.innerHTML = list.length ? '' : `<li class="empty">${P.isDesktop ? 'Δεν υπάρχουν πρόσφατα αρχεία.' : 'Τα πρόσφατα αρχεία εμφανίζονται στην εφαρμογή Windows.'}</li>`;
  for (const r of list) {
    const li = document.createElement('li');
    li.innerHTML = `<i data-lucide="file-text"></i><span></span><small></small>`;
    li.querySelector('span').textContent = r.name;
    li.querySelector('small').textContent = r.path.replace(/[\\/][^\\/]+$/, '');
    li.onclick = async () => {
      if (!(await confirmDiscard())) return;
      try { loadFile(await P.readPath(r.path)); } catch { toast('Το αρχείο δεν βρέθηκε.', null, true); store.set('recent', list.filter((x) => x.path !== r.path)); renderRecent(); }
    };
    ul.appendChild(li);
  }
  icons();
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
function renderInfo() {
  const p = state.page.props || (state.page.props = defaultPage().props);
  const cc = editor.storage.characterCount;
  const field = (k, label) => `<span>${label}</span><input data-prop="${k}" value="${escHtml(p[k] || '')}">`;
  $('#infoGrid').innerHTML = field('title', 'Τίτλος') + field('subject', 'Θέμα') + field('author', 'Συντάκτης') + field('keywords', 'Λέξεις-κλειδιά') + field('description', 'Σχόλια')
    + `<span>Σελίδες</span><b>${pageCount()}</b><span>Λέξεις</span><b>${cc.words().toLocaleString('el-GR')}</b><span>Χαρακτήρες</span><b>${cc.characters().toLocaleString('el-GR')}</b>`
    + `<span>Τοποθεσία</span><b>${escHtml(state.path || '(δεν έχει αποθηκευτεί)')}</b>`;
  $$('#infoGrid [data-prop]').forEach((i) => i.addEventListener('change', () => { p[i.dataset.prop] = i.value; setDirty(true); }));
}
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
  commands.saveAsGo = () => saveWithFormat($('#saType').value, $('#saName').value.trim() || 'Έγγραφο');
  /* ================= Drag & drop ================= */
  document.addEventListener('dragover', (e) => { if (e.dataTransfer?.types.includes('Files')) e.preventDefault(); });
  document.addEventListener('drop', async (e) => {
    const f = e.dataTransfer?.files?.[0];
    if (!f || f.type.startsWith('image/')) return;
    if (!/\.(docx|docm|dotx|dotm|doc|txt|html?|md)$/i.test(f.name)) return;
    e.preventDefault();
    if (!(await confirmDiscard())) return;
    loadFile({ name: f.name, path: null, data: await f.arrayBuffer() });
  });
  setInterval(() => {
    if (!state.dirty || docVersion === draftVersion || !store.get('recovery', true)) return;
    draftVersion = docVersion;
    store.set('draft', { html: editor.getHTML(), name: state.name, path: state.path, page: state.page, at: Date.now() });
  }, 5000);
  commands.closeDoc = () => newDoc();
  /* ---------- Γραμμή τίτλου ---------- */
  $('#autoSaveTop').checked = store.get('autoSave', true);
  $('#autoSaveTop').addEventListener('change', (e) => { store.set('autoSave', e.target.checked); if (e.target.checked && !state.path && P.isDesktop) save(); });
  refreshUser();
}
