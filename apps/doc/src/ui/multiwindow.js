// «Νέο παράθυρο» (Προβολή → Νέο παράθυρο): δεύτερη προβολή του ίδιου εγγράφου σε άλλο παράθυρο, με επεξεργασία και στα δύο.
// Το αρχικό παράθυρο είναι η «αρχή» (authority) του prosemirror-collab: δέχεται βήματα από κάθε παράθυρο, τα εφαρμόζει
// με σειρά και τα μεταδίδει σε όλα. Μεταφορά μηνυμάτων με BroadcastChannel (ίδιο origin, και στα παράθυρα της εφαρμογής).
import { collab, getVersion, receiveTransaction, sendableSteps } from 'prosemirror-collab';
import { Step } from '@tiptap/pm/transform';
import { $, commands, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, setDocName, toast } from '../app/ui.js';
import * as P from '../core/platform.js';

const params = new URLSearchParams(location.search);
export const viewKey = params.get('docview');
export const isSecondary = !!viewKey;
let ch = null; let authority = null; let clientID = Math.random().toString(36).slice(2); let collabOn = false; let windows = 1; let applyingPage = false;

function enableCollab(version) {
  if (collabOn) return; collabOn = true;
  editor.registerPlugin(collab({ version, clientID }));
  editor.on('transaction', ({ transaction }) => { if (transaction.docChanged && !transaction.getMeta('remoteSync')) queueMicrotask(sendLocal); });
}
function sendLocal() {
  const s = sendableSteps(editor.state); if (!s) return;
  const msg = { type: 'submit', version: s.version, steps: s.steps.map((x) => x.toJSON()), clientID: String(s.clientID) };
  if (authority) authorityReceive(msg); else ch?.postMessage(msg);
}
function onNew(m) {
  if (!collabOn) return;
  const v = getVersion(editor.state); if (m.version !== v) { if (!isSecondary) return; ch.postMessage({ type: 'resync', from: v }); return; }
  try {
    const tr = receiveTransaction(editor.state, m.steps.map((j) => Step.fromJSON(editor.schema, j)), m.clientIDs);
    tr.setMeta('remoteSync', true).setMeta('preventTrack', true).setMeta('addToHistory', false);
    editor.view.dispatch(tr);
  } catch (e) { console.warn('sync', e); }
  queueMicrotask(sendLocal); // ό,τι δεν επιβεβαιώθηκε ξαναστέλνεται πάνω στη νέα έκδοση
}
/* ---------- αρχή (αρχικό παράθυρο) ---------- */
function authorityReceive(m) {
  if (m.version !== authority.steps.length) return; // παλιό· ο πελάτης θα ξαναστείλει μετά την ενημέρωση
  let doc = authority.doc; const steps = [];
  for (const j of m.steps) { const st = Step.fromJSON(editor.schema, j); const r = st.apply(doc); if (r.failed) return; doc = r.doc; steps.push(j); }
  const start = authority.steps.length; authority.doc = doc;
  for (const j of steps) { authority.steps.push(j); authority.clientIDs.push(m.clientID); }
  const msg = { type: 'new', version: start, steps, clientIDs: steps.map(() => m.clientID) };
  ch.postMessage(msg); onNew(msg);
}
function ensureAuthority() {
  if (authority) return;
  authority = { doc: editor.state.doc, steps: [], clientIDs: [], key: Math.random().toString(36).slice(2, 10) };
  ch = new BroadcastChannel('doc-view-' + authority.key);
  enableCollab(0);
  ch.onmessage = (ev) => {
    const m = ev.data || {};
    if (m.type === 'hello') { windows++; ch.postMessage({ type: 'init', doc: authority.doc.toJSON(), version: authority.steps.length, page: JSON.parse(JSON.stringify(state.page)), name: state.name, n: windows }); retitle(); }
    else if (m.type === 'submit') authorityReceive(m);
    else if (m.type === 'resync') { const from = Math.max(0, m.from); ch.postMessage({ type: 'new', version: from, steps: authority.steps.slice(from), clientIDs: authority.clientIDs.slice(from) }); }
    else if (m.type === 'page') applyRemotePage(m.page, true);
    else if (m.type === 'save') commands.save?.();
    else if (m.type === 'bye') { windows = Math.max(1, windows - 1); retitle(); }
  };
  window.addEventListener('beforeunload', () => ch?.postMessage({ type: 'closed' }));
}
function retitle() { const base = (state.name || 'Χωρίς τίτλο').replace(/:\d+$/, ''); if (windows > 1 || isSecondary) document.title = `${base}:${isSecondary ? params.get('n') || 2 : 1} — DOC`; }
/* ---------- αλλαγές διάταξης σελίδας ---------- */
async function applyRemotePage(page, rebroadcast) {
  applyingPage = true;
  try { Object.assign(state.page, page); (await import('./page.js')).applyPage(); } finally { applyingPage = false; }
  if (rebroadcast) ch?.postMessage({ type: 'page', page });
}
export function notifyPageChange() { if (!ch || applyingPage || !collabOn) return; ch.postMessage({ type: 'page', page: JSON.parse(JSON.stringify(state.page)) }); }

/** Άνοιγμα δεύτερου παραθύρου του ίδιου εγγράφου. */
export async function openSameWindow() {
  closeMenus();
  if (isSecondary) return ch?.postMessage({ type: 'openAnother' });
  ensureAuthority();
  const url = `index.html?docview=${authority.key}&n=${windows + 1}`;
  if (P.isDesktop) {
    try { const { WebviewWindow } = await import('@tauri-apps/api/webviewWindow'); new WebviewWindow('doc-' + Date.now(), { url, title: 'DOC', width: 1200, height: 820, decorations: false, center: true }); }
    catch (e) { toast(String(e), null, true); }
  } else window.open(location.pathname + '?' + url.split('?')[1], '_blank');
}

/** Εκκίνηση δευτερεύοντος παραθύρου: λήψη του εγγράφου από το αρχικό. */
export function initSecondary() {
  if (!isSecondary) return;
  document.body.classList.add('doc-secondary');
  ch = new BroadcastChannel('doc-view-' + viewKey);
  let ready = false;
  ch.onmessage = async (ev) => {
    const m = ev.data || {};
    if (m.type === 'init' && !ready) {
      ready = true;
      editor.commands.setContent(m.doc, { emitUpdate: false });
      Object.assign(state.page, m.page); (await import('./page.js')).applyPage();
      setDocName(m.name || 'Χωρίς τίτλο', null); enableCollab(m.version); retitle();
      toast('Δεύτερο παράθυρο του ίδιου εγγράφου: οι αλλαγές εμφανίζονται και στα δύο. Η αποθήκευση γίνεται από το αρχικό παράθυρο.');
    } else if (m.type === 'new') onNew(m);
    else if (m.type === 'page') applyRemotePage(m.page, false);
    else if (m.type === 'closed') { toast('Το αρχικό παράθυρο έκλεισε· αυτό το παράθυρο συνεχίζει ως ανεξάρτητο αντίγραφο.'); ch.close(); ch = null; }
  };
  ch.postMessage({ type: 'hello' });
  const retry = setInterval(() => { if (ready) clearInterval(retry); else ch?.postMessage({ type: 'hello' }); }, 700);
  window.addEventListener('beforeunload', () => ch?.postMessage({ type: 'bye' }));
  // αποθήκευση: από το αρχικό παράθυρο
  const save0 = commands.save; commands.save = () => (ch ? ch.postMessage({ type: 'save' }) : save0?.());
  window.addEventListener('keydown', (e) => { if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.code === 'KeyS' && ch) { e.preventDefault(); e.stopImmediatePropagation(); ch.postMessage({ type: 'save' }); toast('Αποθηκεύτηκε από το αρχικό παράθυρο.'); } }, true);
}

export function init() {
  window.__docNotifyPage = notifyPageChange;
  commands.newWindowSame = openSameWindow; commands.newWindow = openSameWindow;
  initSecondary();
  void $;
}
