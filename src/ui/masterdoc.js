// Κύρια και δευτερεύοντα έγγραφα (Προβολή διάρθρωσης → Κύριο έγγραφο): ένα δευτερεύον έγγραφο είναι τμήμα του
// κύριου που αποθηκεύεται και σε δικό του αρχείο .docx. Επεξεργάζεται επιτόπου· στην αποθήκευση του κύριου γράφεται
// και το αρχείο του. Στο .docx του κύριου εμφανίζεται ως στοιχείο ελέγχου με ετικέτα «DOC-subdoc:διαδρομή».
import { $, commands, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast } from '../app/ui.js';
import * as P from '../core/platform.js';

const baseName = (p) => String(p || '').split(/[\\/]/).pop();
const dirName = (p) => String(p || '').replace(/[\\/][^\\/]*$/, '');
const sep = (p) => (String(p).includes('\\') ? '\\' : '/');

function subdocAt() { const $p = editor.state.selection.$from; for (let d = $p.depth; d > 0; d--) if ($p.node(d).type.name === 'subdocument') return { node: $p.node(d), pos: $p.before(d) }; return null; }
function setAttrs(pos, patch) { const n = editor.state.doc.nodeAt(pos); editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...patch })); }

/** Δημιουργία: η επιλογή (ή η ενότητα της τρέχουσας επικεφαλίδας) γίνεται δευτερεύον έγγραφο. */
function createSubdoc() {
  closeMenus();
  const { state: st } = editor; let { from, to } = st.selection;
  const $f = st.doc.resolve(from); let start = $f.before(1); let end;
  if (st.selection.empty) {
    // από την επικεφαλίδα μέχρι την επόμενη επικεφαλίδα ίδιου ή υψηλότερου επιπέδου
    const h = $f.node(1); if (h?.type.name !== 'heading') return toast('Τοποθέτησε τον κέρσορα σε επικεφαλίδα ή επίλεξε το τμήμα.');
    const lvl = h.attrs.level; end = st.doc.content.size; let passed = false;
    st.doc.forEach((n, pos) => { if (pos === start) { passed = true; return; } if (passed && end === st.doc.content.size && n.type.name === 'heading' && n.attrs.level <= lvl) end = pos; });
  } else end = st.doc.resolve(to).after(1);
  const slice = st.doc.slice(start, end).content; const title = (slice.firstChild?.textContent || 'Δευτερεύον').trim().slice(0, 60);
  const name = title.replace(/[\\/:*?"<>|]+/g, '_') + '.docx';
  const node = editor.schema.nodes.subdocument.create({ name, path: state.path ? dirName(state.path) + sep(state.path) + name : '' }, slice);
  editor.view.dispatch(st.tr.replaceWith(start, end, node));
  toast(`Δημιουργήθηκε δευτερεύον έγγραφο «${escHtml(name)}». Θα αποθηκευτεί σε δικό του αρχείο μαζί με το κύριο έγγραφο.`);
}
/** Εισαγωγή υπάρχοντος αρχείου ως δευτερεύον έγγραφο. */
async function insertSubdoc() {
  closeMenus();
  const f = await P.openFile(); if (!f) return;
  if (!/\.(docx|docm|dotx|odt|rtf|txt|md|html?)$/i.test(f.name)) return toast('Επίλεξε έγγραφο (.docx, .odt, .rtf…).', null, true);
  let html = '';
  try {
    if (/\.docx|\.docm|\.dotx$/i.test(f.name)) html = (await (await import('../io/docx-import.js')).docxToHtml(f.data)).html;
    else if (/\.odt$/i.test(f.name)) { const F = await import('../io/formats.js'); html = (await F.odtToHtml?.(f.data))?.html || ''; }
    else if (/\.rtf$/i.test(f.name)) { const F = await import('../io/formats2.js'); html = F.rtfToHtml ? F.rtfToHtml(new TextDecoder('latin1').decode(f.data)) : ''; }
    else html = new TextDecoder().decode(f.data).split(/\r?\n/).map((l) => `<p>${escHtml(l)}</p>`).join('');
  } catch (e) { return toast('Δεν διαβάστηκε το αρχείο: ' + escHtml(e.message || ''), null, true); }
  const path = f.path || f.name;
  editor.chain().focus().insertContent(`<div data-subdoc="" data-path="${escHtml(path)}" data-name="${escHtml(f.name)}">${html || '<p></p>'}</div>`).run();
}
function unlinkSubdoc() {
  const s = subdocAt(); if (!s) return toast('Τοποθέτησε τον κέρσορα μέσα σε δευτερεύον έγγραφο.');
  editor.view.dispatch(editor.state.tr.replaceWith(s.pos, s.pos + s.node.nodeSize, s.node.content));
  toast('Το δευτερεύον έγγραφο έγινε μέρος του κύριου.');
}
function toggleLock() { const s = subdocAt() || firstSubdoc(); if (!s) return; setAttrs(s.pos, { locked: !s.node.attrs.locked }); }
function firstSubdoc() { let r = null; editor.state.doc.descendants((n, pos) => { if (!r && n.type.name === 'subdocument') r = { node: n, pos }; return !r; }); return r; }
function toggleCollapseAll() {
  const tr = editor.state.tr; let any = false; let want = null;
  editor.state.doc.descendants((n, pos) => { if (n.type.name === 'subdocument') { if (want == null) want = !n.attrs.collapsed; tr.setNodeMarkup(pos, undefined, { ...n.attrs, collapsed: want }); any = true; return false; } return true; });
  if (any) editor.view.dispatch(tr); else toast('Δεν υπάρχουν δευτερεύοντα έγγραφα.');
}
async function openSubdoc() {
  const s = subdocAt() || firstSubdoc(); if (!s?.node.attrs.path) return toast('Το δευτερεύον έγγραφο δεν έχει αποθηκευτεί ακόμη.');
  if (!P.isDesktop) return toast('Το άνοιγμα σε ξεχωριστό παράθυρο γίνεται στην εφαρμογή Windows.');
  try { const f = await P.readPath(s.node.attrs.path); const { WebviewWindow } = await import('@tauri-apps/api/webviewWindow'); void f; new WebviewWindow('doc-' + Date.now(), { url: 'index.html?open=' + encodeURIComponent(s.node.attrs.path), title: 'DOC', width: 1200, height: 820, decorations: false, center: true }); }
  catch (e) { toast(escHtml(String(e.message || e)), null, true); }
}

/** Μετά την αποθήκευση του κύριου: γράφει κάθε δευτερεύον έγγραφο στο δικό του αρχείο (εφαρμογή Windows). */
export async function saveSubdocs(masterPath) {
  const subs = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'subdocument') { subs.push({ n, pos }); return false; } return true; });
  if (!subs.length) return 0;
  if (!P.isDesktop) { toast('Τα δευτερεύοντα έγγραφα αποθηκεύονται σε ξεχωριστά αρχεία μόνο στην εφαρμογή Windows· εδώ περιέχονται στο κύριο.'); return 0; }
  const { htmlDocToDocx } = await import('../io/docx-export.js'); const { pageForExport } = await import('./file.js'); let n = 0; const tr = editor.state.tr;
  for (const { n: node, pos } of subs) {
    if (node.attrs.locked) continue;
    let path = node.attrs.path; if (!path) { path = dirName(masterPath) + sep(masterPath) + (node.attrs.name || 'Δευτερεύον.docx'); tr.setNodeMarkup(pos, undefined, { ...node.attrs, path }); }
    try { const blob = await htmlDocToDocx({ type: 'doc', content: node.toJSON().content }, pageForExport()); await P.saveFile(new Uint8Array(await blob.arrayBuffer()), { path }); n++; } catch (e) { console.warn('subdoc save', e); }
  }
  if (tr.docChanged) editor.view.dispatch(tr.setMeta('addToHistory', false));
  return n;
}

export function init() {
  window.addEventListener('doc-saved', (e) => { const p = e.detail?.path; if (p && /\.(docx|docm)$/i.test(p)) saveSubdocs(p).then((n) => { if (n) toast(`Αποθηκεύτηκαν και ${n} δευτερεύοντα έγγραφα.`); }); });
  Object.assign(commands, { subdocCreate: createSubdoc, subdocInsert: insertSubdoc, subdocUnlink: unlinkSubdoc, subdocLock: toggleLock, subdocCollapse: toggleCollapseAll, subdocOpen: openSubdoc });
  // μπάρα της διάρθρωσης: ομάδα «Κύριο έγγραφο»
  new MutationObserver(() => {
    const bar = $('#outlineBar'); if (!bar || bar.querySelector('.md-group')) return;
    bar.insertAdjacentHTML('beforeend', `<span class="sep"></span><span class="md-group"><b>Κύριο έγγραφο:</b>
      <button class="btn sm" data-cmd="subdocCreate" title="Δημιουργία δευτερεύοντος εγγράφου από την ενότητα της επικεφαλίδας">Δημιουργία</button>
      <button class="btn sm" data-cmd="subdocInsert" title="Εισαγωγή υπάρχοντος εγγράφου ως δευτερεύον">Εισαγωγή</button>
      <button class="btn sm" data-cmd="subdocUnlink" title="Κατάργηση σύνδεσης: το περιεχόμενο γίνεται μέρος του κύριου">Κατάργηση σύνδεσης</button>
      <button class="btn sm" data-cmd="subdocCollapse" title="Σύμπτυξη/ανάπτυξη δευτερευόντων εγγράφων">Σύμπτυξη</button>
      <button class="btn sm" data-cmd="subdocLock" title="Κλείδωμα (μόνο για ανάγνωση)">Κλείδωμα</button>
      <button class="btn sm" data-cmd="subdocOpen" title="Άνοιγμα σε ξεχωριστό παράθυρο">Άνοιγμα</button></span>`);
  }).observe(document.body, { childList: true, subtree: true });
}
