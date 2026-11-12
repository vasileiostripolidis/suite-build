// Αναθεώρηση: σχόλια, παρακολούθηση αλλαγών, σύγκριση, μετάφραση, προστασία.
import { $, $$, commands, debounce, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, fmtDate, gotoPos, selectTab, setDirty, setDocName, toast, wordAtCursor } from '../app/ui.js';
import { listComments, updateComment } from '../editor/comments.js';
import { listChanges } from '../editor/track-changes.js';
import { diffWords } from '../io/diff.js';
import { callClaude } from './claude.js';
import { confirmDiscard, setDocContent } from './file.js';
import { renderComments } from './panes.js';
import * as P from '../core/platform.js';

/* ---------- Αναθεώρηση ---------- */
function commentList() { return listComments(editor.state.doc); }
export function setMode(m) {
  state.mode = m;
  editor.setEditable(m !== 'view');
  const tc = editor.storage.trackChanges;
  if (m === 'review' && !tc.enabled) commands.trackToggle();
  if (m === 'edit' && tc.enabled) commands.trackToggle();
  document.body.classList.toggle('readonly', m === 'view');
  $('#modeLabel').textContent = { edit: 'Επεξεργασία', review: 'Αναθεώρηση', view: 'Προβολή' }[m];
  $('#stProtect').hidden = m !== 'view';
  $$('[data-cmd="protect"]').forEach((b) => b.classList.toggle('on', m === 'view'));
  const pl = $('#protectBtn span'); if (pl) pl.textContent = m === 'view' ? 'Κατάργηση περιορισμού' : 'Περιορισμός επεξεργασίας';
}
function renderReviewPane() {
  const ch2 = listChanges(editor.state.doc); const cm = listComments(editor.state.doc);
  const ins = ch2.filter((x) => x.type === 'insertion').length; const del = ch2.filter((x) => x.type === 'deletion').length; const fm = ch2.length - ins - del;
  $('#reviewSummary').textContent = `${ch2.length + cm.length} αναθεωρήσεις · ${ins} εισαγωγές · ${del} διαγραφές${fm ? ` · ${fm} μορφοποιήσεις` : ''} · ${cm.length} σχόλια`;
  const items = [...ch2.map((c) => ({ ...c, cls: c.type === 'insertion' ? 'ins' : c.type === 'deletion' ? 'del' : 'fmt', label: c.type === 'insertion' ? 'Εισαγωγή' : c.type === 'deletion' ? 'Διαγραφή' : 'Μορφοποίηση', text: editor.state.doc.textBetween(c.from, c.to, ' ') })),
    ...cm.map((c) => ({ ...c, cls: 'com', label: 'Σχόλιο', text: c.text }))].sort((a, b) => a.from - b.from);
  const box = $('#reviewList'); box.innerHTML = items.length ? '' : '<div class="empty">Δεν υπάρχουν αναθεωρήσεις.</div>';
  for (const it of items) { const d = document.createElement('div'); d.className = 'rv-item ' + it.cls; d.innerHTML = `<b></b> <small></small><div></div>`; d.querySelector('b').textContent = it.label; d.querySelector('small').textContent = `${it.author || ''} ${fmtDate(it.date)}`; d.querySelector('div').textContent = it.text.slice(0, 140); d.onclick = () => gotoPos(it.from); box.appendChild(d); }
}
export const renderReviewPaneSoon = debounce(() => { if (!$('#reviewPane').hidden) renderReviewPane(); }, 300);

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  Object.assign(commands, {
    deleteComment: () => {
      const m = editor.state.selection.$from.marks().find((x) => x.type.name === 'comment');
      const id = m?.attrs.id || state.activeComment;
      if (!id) return toast('Τοποθέτησε τον κέρσορα σε σχολιασμένο κείμενο.');
      updateComment(editor, id, null); state.activeComment = null; renderComments();
    },
    nextComment: () => { const l = commentList(); if (!l.length) return toast('Δεν υπάρχουν σχόλια.'); const p = editor.state.selection.to; const c = l.find((x) => x.from > p) || l[0]; state.activeComment = c.id; $('#commentsPane').hidden = false; gotoPos(c.from); renderComments(); },
    prevComment: () => { const l = commentList(); if (!l.length) return toast('Δεν υπάρχουν σχόλια.'); const p = editor.state.selection.from; const c = [...l].reverse().find((x) => x.to < p) || l[l.length - 1]; state.activeComment = c.id; $('#commentsPane').hidden = false; gotoPos(c.from); renderComments(); },
    accessibility: () => {
      const issues = [];
      let lastLevel = 0; let imgs = 0;
      editor.state.doc.descendants((n, pos) => {
        if (n.type.name === 'image') { imgs++; if (!n.attrs.alt) issues.push({ pos, text: `Η εικόνα ${imgs} δεν έχει εναλλακτικό κείμενο.` }); }
        if (n.type.name === 'heading') {
          if (!n.textContent.trim()) issues.push({ pos, text: 'Κενή επικεφαλίδα.' });
          if (n.attrs.level > lastLevel + 1) issues.push({ pos, text: `Παράλειψη επιπέδου επικεφαλίδας (από ${lastLevel || '—'} σε ${n.attrs.level}).` });
          lastLevel = n.attrs.level;
        }
        if (n.type.name === 'table') { const first = n.firstChild; if (first && !first.firstChild?.type.name.includes('Header')) issues.push({ pos, text: 'Πίνακας χωρίς γραμμή κεφαλίδων.' }); }
        if (n.isText && n.marks.some((m) => m.type.name === 'link') && /^(εδώ|here|πατήστε εδώ|click here)$/i.test(n.text.trim())) issues.push({ pos, text: `Σύνδεσμος με μη περιγραφικό κείμενο: «${n.text}».` });
      });
      dialog('Έλεγχος προσβασιμότητας', `<div class="issues">${issues.length ? issues.map((i, k) => `<div class="issue" data-goto="${i.pos}">${k + 1}. ${escHtml(i.text)}</div>`).join('') : '<div class="issue ok">✓ Δεν βρέθηκαν προβλήματα προσβασιμότητας.</div>'}</div>`, [{ label: 'Κλείσιμο', value: 'ok', primary: true }],
        (d) => d.querySelectorAll('[data-goto]').forEach((x) => x.addEventListener('click', () => { d.close(); gotoPos(+x.dataset.goto + 1); })));
    },
    compare: async () => {
      const r = await dialog('Σύγκριση εγγράφων', '<p>Διάλεξε την <b>αναθεωρημένη</b> έκδοση. Οι διαφορές από το τρέχον έγγραφο θα εμφανιστούν ως παρακολουθούμενες αλλαγές σε νέο έγγραφο.</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Επιλογή αρχείου…', value: 'ok', primary: true }]);
      if (r !== 'ok') return;
      const f = await P.openFile(); if (!f) return;
      let html;
      const ext = f.name.split('.').pop().toLowerCase();
      if (['docx', 'docm', 'dotx'].includes(ext)) html = (await (await import('./../io/docx-import.js')).docxToHtml(f.data)).html;
      else if (ext === 'doc') html = await (await import('../io/doc-import.js')).docToHtml(f.data);
      else html = new TextDecoder().decode(f.data).split(/\r?\n/).map((l) => `<p>${escHtml(l)}</p>`).join('');
      const tmp = document.createElement('div'); tmp.innerHTML = html;
      const paras = (root) => [...root.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li')].filter((e) => !e.querySelector('p')).map((e) => e.textContent);
      const A = editor.getText({ blockSeparator: '\n' }); const B = paras(tmp).join('\n');
      const parts = diffWords(A, B);
      const author = escHtml(P.baseName(f.name));
      const out = [];
      let line = '';
      for (const part of parts) {
        const segs = part.s.split('\n');
        segs.forEach((seg, i) => {
          if (i > 0) { out.push(`<p>${line}</p>`); line = ''; }
          if (!seg) return;
          const t = escHtml(seg);
          line += part.t === 'eq' ? t : part.t === 'ins' ? `<ins data-track data-author="${author}">${t}</ins>` : `<del data-track data-author="Αρχικό">${t}</del>`;
        });
      }
      if (line) out.push(`<p>${line}</p>`);
      if (!(await confirmDiscard())) return;
      setDocContent(out.join('')); setDocName('Σύγκριση.docx', null); setDirty(true);
      const n = listChanges(editor.state.doc).length;
      toast(`Η σύγκριση ολοκληρώθηκε: ${n} αλλαγές. Χρησιμοποίησε «Αποδοχή» / «Απόρριψη» για να τις επεξεργαστείς.`);
      selectTab('review');
    },
    protect: () => setMode(editor.isEditable ? 'view' : 'edit'),
  });
  /* ---------- Αναθεώρηση ---------- */
  Object.assign(commands, {
    thesaurus: async () => {
      const { from, to, empty, $from } = editor.state.selection;
      let a = from; let b = to;
      if (empty) ({ from: a, to: b } = wordAtCursor() || { from, to });
      const word = editor.state.doc.textBetween(a, b, ' ').trim();
      if (!word) return toast('Τοποθέτησε τον κέρσορα σε μια λέξη.');
      toast(`Αναζήτηση συνωνύμων για «${escHtml(word)}»…`);
      try {
        const out = await callClaude('Δώσε συνώνυμα. Απάντησε ΜΟΝΟ με JSON πίνακα από έως 12 λέξεις/φράσεις στην ίδια γλώσσα και γραμματικό τύπο με τη λέξη.', [{ role: 'user', content: `Λέξη: «${word}»\nΠρόταση: «${$from.parent.textContent.slice(0, 300)}»` }], 400);
        const list = JSON.parse(out.slice(out.indexOf('['), out.lastIndexOf(']') + 1));
        const r = await dialog(`Θησαυρός: «${word}»`, `<div class="chips">${list.map((w, i) => `<button type="button" class="pill" data-syn="${i}">${escHtml(w)}</button>`).join('')}</div><p class="muted small">Κάνε κλικ σε ένα συνώνυμο για αντικατάσταση.</p>`, [{ label: 'Κλείσιμο', value: 'cancel' }],
          (d) => d.querySelectorAll('[data-syn]').forEach((x) => x.addEventListener('click', () => { d.close(); editor.chain().focus().insertContentAt({ from: a, to: b }, list[+x.dataset.syn]).run(); })));
        return r;
      } catch (e) { toast(escHtml(e.message), null, true); }
    },
    deleteAllComments: async () => {
      if (!listComments(editor.state.doc).length) return toast('Δεν υπάρχουν σχόλια.');
      const r = await dialog('Διαγραφή όλων των σχολίων', '<p>Θέλεις να διαγραφούν όλα τα σχόλια του εγγράφου;</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Διαγραφή', value: 'ok', danger: true }]);
      if (r !== 'ok') return;
      const tr = editor.state.tr; tr.removeMark(0, editor.state.doc.content.size, editor.schema.marks.comment); editor.view.dispatch(tr); renderComments();
    },
    reviewPane: () => { const p = $('#reviewPane'); p.hidden = !p.hidden; if (!p.hidden) renderReviewPane(); },
    combine: () => commands.compare(),
    macros: () => dialog('Μακροεντολές', '<p>Για την ασφάλειά σου, το DOC δεν εκτελεί μακροεντολές (VBA). Τα αρχεία με μακροεντολές ανοίγουν κανονικά χωρίς τον κώδικά τους.</p><p class="muted">Για αυτοματοποιήσεις μπορείς να χρησιμοποιήσεις τον βοηθό <b>Claude</b> από την Κεντρική.</p>', [{ label: 'OK', value: 'ok', primary: true }]),
    newWindow: async () => {
      if (!P.isDesktop) return window.open(location.href, '_blank');
      try { const { WebviewWindow } = await import('@tauri-apps/api/webviewWindow'); new WebviewWindow('doc-' + Date.now(), { url: 'index.html', title: 'DOC', width: 1200, height: 820, decorations: false, center: true }); }
      catch (e) { toast(escHtml(String(e)), null, true); }
    },
  });
  document.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-translate]'); if (!b) return;
    closeMenus();
    let [scope, lang] = b.dataset.translate.split('|');
    if (lang === 'custom') {
      const r = await dialog('Μετάφραση', '<label>Γλώσσα προορισμού</label><input type="text" id="trL" value="Italiano">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
      if (r !== 'ok') return; lang = $('#trL').value.trim();
    }
    const { from, to, empty } = editor.state.selection;
    if (scope === 'sel' && empty) return toast('Επίλεξε πρώτα το κείμενο.');
    toast('Μετάφραση με το Claude…');
    try {
      const html = scope === 'sel' ? editor.state.doc.textBetween(from, to, '\n') : editor.getHTML();
      const out = await callClaude(`Μετάφρασε στα ${lang}. ${scope === 'sel' ? 'Επέστρεψε μόνο το μεταφρασμένο κείμενο.' : 'Κράτα ακριβώς την HTML δομή και επέστρεψε ΜΟΝΟ το μεταφρασμένο HTML.'}`, [{ role: 'user', content: html }]);
      if (scope === 'sel') editor.chain().focus().insertContentAt({ from, to }, out.trim()).run();
      else { if (!(await confirmDiscard())) return; editor.commands.setContent(out.replace(/^```html?|```$/g, '').trim()); setDocName(state.name.replace(/(\.[^.]+)?$/, ` (${lang})$1`), null); setDirty(true); }
    } catch (err) { toast(escHtml(err.message), null, true); }
  });
  $('#mkComments').addEventListener('change', (e) => document.body.classList.toggle('hide-comments', !e.target.checked));
  $('#mkIns').addEventListener('change', (e) => document.body.classList.toggle('markup-final', !e.target.checked));
  $('#mkHl').addEventListener('change', (e) => document.body.classList.toggle('hide-field-hl', !e.target.checked));
  $('#markupView').addEventListener('change', (e) => { document.body.classList.toggle('markup-final', e.target.value === 'final'); document.body.classList.toggle('markup-simple', e.target.value === 'simple'); });
}
