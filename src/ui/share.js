// Αποστολή με email (ως Word ή PDF) και εξαγωγή σε παρουσίαση PowerPoint.
import { commands, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { toast } from '../app/ui.js';
import { closeBackstage, serialize } from './file.js';
import { THEMES } from './design.js';
import * as P from '../core/platform.js';

const base = () => state.name.replace(/\.[^.]+$/, '') || 'Έγγραφο';
async function tempPath(name) {
  const { invoke } = await import('@tauri-apps/api/core');
  const dir = await invoke('temp_dir'); const sep = dir.includes('\\') ? '\\' : '/';
  return `${dir}${sep}${name}`;
}
const write = async (path, bytes) => (await import('@tauri-apps/api/core')).invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(path) } });
function download(bytes, name, type) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([bytes], { type })); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}

/** Αποστολή αντιγράφου του εγγράφου ως συνημμένου (Word ή PDF). */
async function sendMail(kind) {
  const subject = base();
  if (!P.isDesktop) {
    if (kind === 'pdf') return toast('Η αποστολή ως PDF λειτουργεί στην εφαρμογή Windows.');
    download(await serialize(base() + '.docx', 'docx'), base() + '.docx');
    window.location.href = `mailto:?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent('Επισυνάπτεται το έγγραφο «' + base() + '».')}`;
    return toast('Το αρχείο κατέβηκε· επισύναψέ το στο μήνυμα που άνοιξε.');
  }
  closeBackstage();
  try {
    const { invoke } = await import('@tauri-apps/api/core');
    const path = await tempPath(`${base()}.${kind === 'pdf' ? 'pdf' : 'docx'}`);
    if (kind === 'pdf') { await new Promise((r) => setTimeout(r, 200)); await invoke('print_to_pdf', { path }); }
    else await write(path, await serialize(base() + '.docx', 'docx'));
    try { await invoke('send_mail', { path, subject }); }
    catch (e) {
      // χωρίς πρόγραμμα email: εμφάνιση του αρχείου για επισύναψη με το χέρι
      const { revealItemInDir } = await import('@tauri-apps/plugin-opener'); await revealItemInDir(path).catch(() => {});
      await P.openUrl(`mailto:?subject=${encodeURIComponent(subject)}`);
      toast(`${escHtml(String(e))}<br>Άνοιξε ο φάκελος με το αρχείο· σύρε το στο μήνυμα για να το επισυνάψεις.`);
    }
  } catch (e) { toast('Η αποστολή απέτυχε: ' + escHtml(String(e.message || e)), null, true); }
}

/* ---------- Εξαγωγή σε PowerPoint ---------- */
const text = (n) => (n.content || []).map((c) => (c.type === 'text' ? c.text : c.type === 'hardBreak' ? ' ' : c.content ? text(c) : '')).join('');
function sections(doc) {
  const out = []; let cur = null; let title = '';
  const top = (doc.content || []).some((n) => n.type === 'heading' && n.attrs.level === 1) ? 1 : 2;
  const push = (item) => { if (!cur) { cur = { title: title || base(), items: [], images: [] }; out.push(cur); } cur.items.push(item); };
  const walk = (n, depth = 0) => {
    if (n.type === 'heading' && n.attrs.level <= top) { cur = { title: text(n), items: [], images: [] }; out.push(cur); return; }
    if (n.type === 'paragraph' && n.attrs?.titleStyle && !title) { title = text(n); return; }
    if (n.type === 'heading') return push({ t: text(n), bold: true, depth });
    if (n.type === 'paragraph') { const t = text(n).trim(); if (t) push({ t, depth }); (n.content || []).filter((c) => c.type === 'image').forEach((c) => (cur || push({ t: '' }), cur.images.push(c.attrs))); return; }
    if (n.type === 'image') { if (!cur) push({ t: '' }); cur.images.push(n.attrs); return; }
    if (['bulletList', 'orderedList', 'taskList'].includes(n.type)) { (n.content || []).forEach((li) => (li.content || []).forEach((c) => walk(c, depth + 1))); return; }
    if (n.type === 'table') { push({ table: (n.content || []).map((r) => (r.content || []).map((c) => text({ content: c.content?.flatMap((x) => x.content || []) || [] }))) }); return; }
    (n.content || []).forEach((c) => walk(c, depth));
  };
  (doc.content || []).forEach((n) => walk(n));
  return { title: title || state.page.props?.title || base(), out };
}
async function exportPptx() {
  const PptxGenJS = (await import('pptxgenjs')).default;
  const pptx = new PptxGenJS(); pptx.layout = 'LAYOUT_WIDE';
  const th = THEMES[state.page.design?.theme] || THEMES.grafida; const accent = th.h1.replace('#', ''); const font = state.page.design?.bodyFont || 'Calibri';
  const { title, out } = sections(editor.getJSON());
  const s0 = pptx.addSlide(); s0.background = { color: accent };
  s0.addText(title, { x: 0.8, y: 2.4, w: 11.7, h: 1.4, fontSize: 40, bold: true, color: 'FFFFFF', fontFace: font });
  s0.addText([state.page.props?.author, new Date().toLocaleDateString('el-GR')].filter(Boolean).join(' · '), { x: 0.8, y: 3.9, w: 11.7, h: 0.6, fontSize: 18, color: 'FFFFFF', fontFace: font });
  for (const sec of out) {
    const rest = [...sec.items]; let first = true;
    while (rest.length || first) {
      const slide = pptx.addSlide();
      slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.12, fill: { color: accent } });
      slide.addText(sec.title + (first ? '' : ' (συνέχεια)'), { x: 0.6, y: 0.35, w: 12, h: 0.9, fontSize: 30, bold: true, color: accent, fontFace: font });
      const img = first ? sec.images[0] : null; const tw = img ? 7.4 : 12;
      const tbl = rest[0]?.table ? rest.shift() : null;
      if (tbl) slide.addTable(tbl.table.slice(0, 12).map((r, i) => r.slice(0, 7).map((c) => ({ text: c, options: { bold: i === 0, fill: i === 0 ? { color: 'E8EEF9' } : undefined } }))), { x: 0.6, y: 1.5, w: 12, fontSize: 14, fontFace: font, border: { type: 'solid', color: 'BBBBBB', pt: 0.5 } });
      else {
        const items = rest.splice(0, 8).filter((x) => x.t);
        if (items.length) slide.addText(items.map((x) => ({ text: x.t.length > 220 ? x.t.slice(0, 217) + '…' : x.t, options: { bullet: true, bold: !!x.bold, indentLevel: Math.min(3, x.depth || 0), breakLine: true } })), { x: 0.6, y: 1.45, w: tw, h: 5.6, fontSize: 20, fontFace: font, color: '222222', valign: 'top', paraSpaceAfter: 6 });
      }
      if (img?.src) slide.addImage({ data: img.src, x: 8.3, y: 1.6, w: 4.4, h: Math.min(5, 4.4 * ((img.height || 3) / (img.width || 4))) });
      first = false;
    }
  }
  const bytes = await pptx.write({ outputType: 'uint8array' });
  const name = base() + '.pptx';
  if (P.isDesktop) {
    const path = await (await import('@tauri-apps/plugin-dialog')).save({ defaultPath: name, filters: [{ name: 'Παρουσίαση PowerPoint', extensions: ['pptx'] }] });
    if (!path) return;
    await write(path, bytes); toast(`Η παρουσίαση δημιουργήθηκε: ${escHtml(P.baseName(path))}`);
  } else { download(bytes, name, 'application/vnd.openxmlformats-officedocument.presentationml.presentation'); }
}

export function init() {
  Object.assign(commands, {
    mailDocx: () => sendMail('docx'), mailPdf: () => sendMail('pdf'),
    exportPptx: () => exportPptx().catch((e) => toast('Η εξαγωγή απέτυχε: ' + escHtml(String(e.message || e)), null, true)),
  });
}
