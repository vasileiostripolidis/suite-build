// Επικοινωνία με το λειτουργικό (Tauri) με εναλλακτική λειτουργία μέσα σε browser.
export const isDesktop = typeof window !== 'undefined' && !!window.__TAURI_INTERNALS__;

let tauri = null;
async function T() {
  if (!tauri) {
    const [core, dialog, win, app] = await Promise.all([
      import('@tauri-apps/api/core'),
      import('@tauri-apps/plugin-dialog'),
      import('@tauri-apps/api/window'),
      import('@tauri-apps/api/app'),
    ]);
    tauri = { core, dialog, win, app };
  }
  return tauri;
}

const FILTERS = [
  { name: 'Όλα τα υποστηριζόμενα', extensions: ['docx', 'docm', 'dotx', 'dotm', 'doc', 'dot', 'txt', 'html', 'htm', 'md', 'rtf', 'odt', 'xml', 'mht', 'mhtml', 'pdf'] },
  { name: 'PDF (.pdf)', extensions: ['pdf'] },
  { name: 'Έγγραφο Word (.docx)', extensions: ['docx', 'docm', 'dotx', 'dotm'] },
  { name: 'Έγγραφο Word 97-2003 (.doc)', extensions: ['doc'] },
  { name: 'Κείμενο (.txt)', extensions: ['txt'] },
  { name: 'Ιστοσελίδα (.html)', extensions: ['html', 'htm'] },
  { name: 'Markdown (.md)', extensions: ['md'] },
  { name: 'Μορφή εμπλουτισμένου κειμένου (.rtf)', extensions: ['rtf'] },
  { name: 'Κείμενο OpenDocument (.odt)', extensions: ['odt'] },
  { name: 'Έγγραφο XML του Word (.xml)', extensions: ['xml'] },
  { name: 'Ιστοσελίδα μονού αρχείου (.mht)', extensions: ['mht', 'mhtml'] },
  { name: 'Όλα τα αρχεία (*.*)', extensions: ['*'] },
];

export const baseName = (p) => (p || '').split(/[\\/]/).pop();

export async function readPath(path) {
  const { core } = await T();
  const buf = await core.invoke('read_file', { path });
  return { name: baseName(path), path, data: buf instanceof ArrayBuffer ? buf : new Uint8Array(buf).buffer };
}

/** Ανοίγει διάλογο επιλογής αρχείου. Επιστρέφει {name, path, data:ArrayBuffer} ή null. */
export async function openFile(defaultPath) {
  if (isDesktop) {
    const { dialog } = await T();
    const path = await dialog.open({ multiple: false, filters: FILTERS, ...(defaultPath ? { defaultPath } : {}) });
    if (!path) return null;
    return readPath(path);
  }
  return new Promise((resolve) => {
    const inp = document.getElementById('fileInput');
    inp.value = '';
    inp.onchange = async () => {
      const f = inp.files[0];
      if (!f) return resolve(null);
      resolve({ name: f.name, path: null, data: await f.arrayBuffer() });
    };
    inp.click();
  });
}

/** Αποθηκεύει bytes. Αν δεν δοθεί path, ρωτά τον χρήστη. Επιστρέφει το path (ή όνομα). */
export async function saveFile(bytes, { path, suggestedName }) {
  if (isDesktop) {
    const { dialog, core } = await T();
    if (!path) {
      path = await dialog.save({ defaultPath: suggestedName, filters: FILTERS.slice(1) });
      if (!path) return null;
    }
    await core.invoke('write_file', bytes, { headers: { 'x-path': encodeURIComponent(path) } });
    return path;
  }
  const blob = new Blob([bytes]);
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = suggestedName || 'Έγγραφο.docx';
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  return suggestedName;
}

export async function pickImage() {
  return new Promise((resolve) => {
    const inp = document.getElementById('imgInput');
    inp.value = '';
    inp.onchange = () => {
      const f = inp.files[0];
      if (!f) return resolve(null);
      const r = new FileReader();
      r.onload = () => resolve(r.result);
      r.readAsDataURL(f);
    };
    inp.click();
  });
}

export async function startupFile() {
  if (!isDesktop) return null;
  const { core } = await T();
  const p = await core.invoke('startup_file');
  return p ? readPath(p) : null;
}

/** Αρχεία που ανοίγουν ενώ η εφαρμογή τρέχει ήδη (διπλό κλικ σε .docx). */
export async function onOpenFileRequest(handler) {
  if (!isDesktop) return;
  const { listen } = await import('@tauri-apps/api/event');
  listen('open-file', async (e) => { try { handler(await readPath(e.payload)); } catch (err) { console.warn(err); } });
}

export async function setWindowTitle(t) {
  if (isDesktop) { const { win } = await T(); win.getCurrentWindow().setTitle(t); }
  document.title = t;
}

/** Ανοίγει μια διεύθυνση στον προεπιλεγμένο browser του υπολογιστή. */
export async function openUrl(url) {
  if (!/^(https?:|mailto:|tel:)/i.test(url)) return;
  if (isDesktop) { const { openUrl: open } = await import('@tauri-apps/plugin-opener'); return open(url); }
  window.open(url, '_blank', 'noopener');
}

/** Αν το παράθυρο είναι μεγαλύτερο από την οθόνη (π.χ. μετά από αλλαγή οθόνης/κλίμακας), το μεγιστοποιεί. */
export async function fitWindowToScreen() {
  if (!isDesktop) return;
  try {
    const { getCurrentWindow, currentMonitor } = await import('@tauri-apps/api/window');
    const w = getCurrentWindow(); const m = await currentMonitor(); if (!m) return;
    const area = m.workArea?.size || m.size; const s = await w.outerSize();
    if (s.width > area.width + 16 || s.height > area.height + 16) await w.maximize();
  } catch (e) { console.warn(e); }
}

export async function appVersion() {
  if (!isDesktop) return 'web';
  const { app } = await T();
  return app.getVersion();
}

export async function confirmBox(message, title = 'DOC') {
  if (isDesktop) {
    const { dialog } = await T();
    return dialog.ask(message, { title, kind: 'warning', okLabel: 'Ναι', cancelLabel: 'Όχι' });
  }
  return window.confirm(message);
}

/** Καλείται πριν κλείσει το παράθυρο· ο handler επιστρέφει true για να επιτραπεί το κλείσιμο. */
export async function onCloseRequested(handler) {
  if (isDesktop) {
    const { win } = await T();
    const w = win.getCurrentWindow();
    w.onCloseRequested(async (e) => {
      e.preventDefault();
      if (await handler()) await w.destroy();
    });
  } else {
    window.addEventListener('beforeunload', (e) => { if (window.__dirty) { e.preventDefault(); e.returnValue = ''; } });
  }
}
