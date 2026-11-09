// Ενσωματωμένα αντικείμενα (OLE) όπως στο Word: φύλλα Excel, έγγραφα Word, παρουσιάσεις PowerPoint μέσα στο έγγραφο.
// Διπλό κλικ: ανοίγει το αντικείμενο στην εφαρμογή των Windows· όταν το αποθηκεύσεις εκεί, ενημερώνεται και στο έγγραφο.
import { commands, escHtml } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, setDirty, toast } from '../app/ui.js';
import * as P from '../core/platform.js';

export const OLE_TYPES = {
  xlsx: { progId: 'Excel.Sheet.12', label: 'Φύλλο εργασίας του Microsoft Excel', color: '#1d6f42' },
  xlsm: { progId: 'Excel.SheetMacroEnabled.12', label: 'Φύλλο εργασίας του Microsoft Excel με μακροεντολές', color: '#1d6f42' },
  docx: { progId: 'Word.Document.12', label: 'Έγγραφο του Microsoft Word', color: '#2b579a' },
  docm: { progId: 'Word.DocumentMacroEnabled.12', label: 'Έγγραφο του Microsoft Word με μακροεντολές', color: '#2b579a' },
  pptx: { progId: 'PowerPoint.Show.12', label: 'Παρουσίαση του Microsoft PowerPoint', color: '#b7472a' },
  pptm: { progId: 'PowerPoint.ShowMacroEnabled.12', label: 'Παρουσίαση του Microsoft PowerPoint', color: '#b7472a' },
};
const SAFE_EXT = /^(xlsx|xlsm|xls|docx|docm|doc|pptx|pptm|ppt|pdf|csv|txt|odt|ods|odp|rtf|png|jpe?g|gif|bmp|vsdx|vsd|bin)$/i;
const b64 = (bytes) => { let s = ''; for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
export function iconSvg(name, ext) {
  const t = OLE_TYPES[ext] || { color: '#5a6371' }; const label = escHtml(name.length > 28 ? name.slice(0, 25) + '…' : name);
  return 'data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="96" height="84" viewBox="0 0 96 84"><path d="M30 4h26l12 12v42H30z" fill="#fff" stroke="#9aa6b8"/><path d="M56 4v12h12" fill="#e9edf3" stroke="#9aa6b8"/><rect x="22" y="22" width="28" height="22" rx="2" fill="${t.color}"/><text x="36" y="38" text-anchor="middle" font-family="Segoe UI, sans-serif" font-size="12" font-weight="700" fill="#fff">${escHtml((ext || '?').slice(0, 1).toUpperCase())}</text><text x="48" y="76" text-anchor="middle" font-family="Segoe UI, sans-serif" font-size="9" fill="#222">${label}</text></svg>`)));
}
/** Εισαγωγή αρχείου Office ως ενσωματωμένο αντικείμενο. Επιστρέφει true αν έγινε. */
export function insertOle(f) {
  const ext = (f.name.split('.').pop() || '').toLowerCase(); const t = OLE_TYPES[ext]; if (!t) return false;
  const bytes = new Uint8Array(f.data);
  editor.chain().focus().insertContent({ type: 'image', attrs: { src: iconSvg(f.name, ext), width: 96, height: 84, alt: t.label, ole: { progId: t.progId, type: 'Embed', name: f.name, b64: b64(bytes) } } }).run();
  setDirty(true); return true;
}
const watchers = new Map();
async function openOle(pos) {
  const n = editor.state.doc.nodeAt(pos); let o = n?.attrs.ole; if (!o) return;
  if (o.activex) return toast('Τα στοιχεία ελέγχου ActiveX εμφανίζονται και διατηρούνται, αλλά δεν εκτελούνται (όπως όταν το Word τα έχει απενεργοποιημένα).');
  if (o.link && !o.b64) return P.openUrl(o.link);
  if (!o.b64) return toast('Το αντικείμενο δεν έχει περιεχόμενο για άνοιγμα.');
  const name = o.name || 'αντικείμενο.bin'; const ext = (name.split('.').pop() || '').toLowerCase();
  if (!SAFE_EXT.test(ext)) return toast('Για λόγους ασφαλείας, αυτός ο τύπος αρχείου δεν ανοίγει από το έγγραφο.', null, true);
  const bytes = unb64(o.b64);
  if (!P.isDesktop) { await P.saveFile(bytes, { suggestedName: name.replace(/^doc_ole\d+_/, '') }); return; }
  try {
    const { invoke } = await import('@tauri-apps/api/core'); const dir = (await invoke('temp_dir')).replace(/[\\/]$/, ''); const sep = dir.includes('\\') ? '\\' : '/';
    const path = `${dir}${sep}DOC-${Date.now().toString(36)}-${name.replace(/^doc_ole\d+_/, '').replace(/[\\/:*?"<>|]/g, '_')}`;
    await invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(path) } });
    const [, , mt0] = await invoke('file_info', { path });
    const { openPath } = await import('@tauri-apps/plugin-opener'); await openPath(path);
    toast(`Το αντικείμενο άνοιξε στην εφαρμογή του. Όταν το αποθηκεύσεις εκεί, θα ενημερωθεί και στο έγγραφο.`);
    // παρακολούθηση αλλαγών για 30 λεπτά
    clearInterval(watchers.get(path)); let last = mt0; let ticks = 0;
    const id = setInterval(async () => {
      if (++ticks > 900) { clearInterval(id); watchers.delete(path); return; }
      try { const [, , mt] = await invoke('file_info', { path }); if (mt && mt !== last) { last = mt; const f = await P.readPath(path); let at = null; editor.state.doc.descendants((x, p) => { if (at == null && x.type.name === 'image' && x.attrs.ole === o) at = p; }); if (at == null) { clearInterval(id); return; } const cur = editor.state.doc.nodeAt(at); const nu = { ...o, b64: b64(new Uint8Array(f.data)) }; editor.view.dispatch(editor.state.tr.setNodeMarkup(at, undefined, { ...cur.attrs, ole: nu })); o = nu; setDirty(true); toast('Το ενσωματωμένο αντικείμενο ενημερώθηκε.'); } } catch { /* */ }
    }, 2000);
    watchers.set(path, id);
  } catch (e) { toast(escHtml(String(e)), null, true); }
}
export function init() {
  editor.view.dom.addEventListener('dblclick', (e) => {
    const img = e.target.closest?.('img[data-ole]'); if (!img) return;
    e.preventDefault(); e.stopPropagation(); let pos; try { pos = editor.view.posAtDOM(img.closest('[data-resize-container]') || img, 0); } catch { return; }
    openOle(pos);
  }, true);
  commands.oleOpen = () => { const s = editor.state.selection; if (s.node?.attrs?.ole) openOle(s.from); };
  void dialog;
}
