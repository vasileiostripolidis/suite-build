// Πλαϊνά παράθυρα: περιήγηση και σχόλια.
import { $, $$, debounce, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { fmtDate, gotoPos } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { listComments, updateComment } from '../editor/comments.js';

/* ================= Side panes ================= */
export const refreshSidesSoon = debounce(() => refreshSides(), 200);
export function refreshSides() {
  if (!$('#navPane').hidden) renderNav();
  if (!$('#commentsPane').hidden) renderComments();
  else if (listComments(editor.state.doc).length && !state.commentsClosedByUser) { $('#commentsPane').hidden = false; renderComments(); }
}
export function renderNav() {
  const items = [];
  editor.state.doc.descendants((n, pos) => { if (n.type.name === 'heading' && n.attrs.level <= 3 && n.textContent.trim()) items.push({ level: n.attrs.level, text: n.textContent, pos }); });
  const box = $('#navList');
  box.innerHTML = items.length ? '' : '<div class="empty">Οι επικεφαλίδες του εγγράφου θα εμφανίζονται εδώ. Χρησιμοποίησε τα στυλ «Επικεφαλίδα 1–3».</div>';
  for (const it of items) {
    const a = document.createElement('a');
    a.className = 'l' + it.level; a.textContent = it.text;
    a.onclick = () => gotoPos(it.pos + 1);
    box.appendChild(a);
  }
}
export function renderComments() {
  const list = listComments(editor.state.doc);
  const box = $('#commentList');
  if (box.contains(document.activeElement) && document.activeElement.tagName === 'TEXTAREA') return; // μην χαλάς την πληκτρολόγηση
  box.innerHTML = list.length ? '' : '<div class="empty">Δεν υπάρχουν σχόλια. Επίλεξε κείμενο και πάτησε «Νέο σχόλιο».</div>';
  for (const c of list) {
    const card = document.createElement('div');
    card.className = 'ccard' + (c.id === state.activeComment ? ' active' : '');
    card.innerHTML = `<div class="ch"><div class="av"></div><div><div class="who"></div><div class="when"></div></div></div>
      <div class="quote"></div><textarea rows="2" placeholder="Γράψε σχόλιο…"></textarea>
      <div class="cact"><button class="btn sm" title="Επίλυση / διαγραφή"><i data-lucide="check"></i></button></div>`;
    card.querySelector('.av').textContent = (c.author || '?').trim()[0]?.toUpperCase() || '?';
    card.querySelector('.who').textContent = c.author || 'Χρήστης';
    card.querySelector('.when').textContent = fmtDate(c.date);
    card.querySelector('.quote').textContent = editor.state.doc.textBetween(c.from, c.to, ' ');
    const ta = card.querySelector('textarea');
    ta.value = c.text;
    ta.addEventListener('change', () => updateComment(editor, c.id, { text: ta.value }));
    card.querySelector('.cact button').onclick = (e) => { e.stopPropagation(); updateComment(editor, c.id, null); renderComments(); };
    card.onclick = (e) => { if (e.target === ta) return; state.activeComment = c.id; gotoPos(c.from); renderComments(); };
    box.appendChild(card);
  }
  icons();
}
export function highlightActiveComment() {
  const m = editor.state.selection.$from.marks().find((x) => x.type.name === 'comment');
  const id = m?.attrs.id || null;
  $$('.ProseMirror .comment-mark.active').forEach((e) => e.classList.remove('active'));
  if (id) {
    $$(`.ProseMirror .comment-mark[data-comment-id="${CSS.escape(id)}"]`).forEach((e) => e.classList.add('active'));
    if (id !== state.activeComment) { state.activeComment = id; if ($('#commentsPane').hidden) $('#commentsPane').hidden = false; renderComments(); }
  }
}
