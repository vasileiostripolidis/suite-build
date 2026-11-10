// Άνοιγμα ενός νέου, ανεξάρτητου εγγράφου σε δικό του παράθυρο (π.χ. αποτέλεσμα μετάφρασης ή σύγκρισης).
import { state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { setDirty, setDocName, toast } from '../app/ui.js';
import * as P from '../core/platform.js';

const params = new URLSearchParams(location.search);
const pending = new Map();

/** Ανοίγει νέο παράθυρο με το έγγραφο { doc (JSON ProseMirror), page, name }. */
export async function openDocWindow(payload) {
  const key = Math.random().toString(36).slice(2);
  pending.set(key, JSON.parse(JSON.stringify(payload)));
  const ch = new BroadcastChannel('doc-new-' + key);
  ch.onmessage = (ev) => { if (ev.data?.type === 'hello') { ch.postMessage({ type: 'doc', ...pending.get(key) }); setTimeout(() => { ch.close(); pending.delete(key); }, 4000); } };
  const url = `index.html?newdoc=${key}`;
  if (P.isDesktop) {
    try { const { WebviewWindow } = await import('@tauri-apps/api/webviewWindow'); new WebviewWindow('doc-' + Date.now(), { url, title: 'DOC', width: 1200, height: 820, decorations: false, center: true }); return true; }
    catch (e) { toast(String(e), null, true); return false; }
  }
  return !!window.open(location.pathname + '?newdoc=' + key, '_blank');
}

export function init() {
  const key = params.get('newdoc'); if (!key) return;
  const ch = new BroadcastChannel('doc-new-' + key); let done = false;
  ch.onmessage = async (ev) => {
    const m = ev.data || {}; if (m.type !== 'doc' || done) return; done = true;
    editor.commands.setContent(m.doc, { emitUpdate: false });
    if (m.page) { Object.assign(state.page, m.page); (await import('./page.js')).applyPage(); }
    setDocName(m.name || 'Χωρίς τίτλο', null); setDirty(true); ch.close();
    history.replaceState(null, '', location.pathname);
  };
  const ping = () => { if (!done) { ch.postMessage({ type: 'hello' }); setTimeout(ping, 500); } };
  ping();
}
