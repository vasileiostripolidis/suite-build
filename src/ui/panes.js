// Πλαϊνά παράθυρα: περιήγηση και σχόλια.
import { $, $$, debounce, state, store } from '../app/context.js';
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
export const commentView = { mode: 'list', authors: null, showResolved: true };
export function renderComments() {
  const all = listComments(editor.state.doc);
  const list = all.filter((c) => (!commentView.authors || commentView.authors.has(c.author || '')) && (commentView.showResolved || !c.resolved));
  const box = $('#commentList');
  if (box.contains(document.activeElement) && document.activeElement.tagName === 'TEXTAREA') return; // μην χαλάς την πληκτρολόγηση
  box.classList.toggle('ctx-view', commentView.mode === 'ctx');
  box.innerHTML = list.length ? '' : '<div class="empty">Δεν υπάρχουν σχόλια. Επίλεξε κείμενο και πάτησε «Νέο σχόλιο».</div>';
  const me = store.get('user', 'Χρήστης');
  for (const c of list) {
    const card = document.createElement('div');
    card.className = 'ccard' + (c.id === state.activeComment ? ' active' : '') + (c.resolved ? ' resolved' : '');
    card.dataset.cid = c.id;
    card.innerHTML = `<div class="ch"><div class="av"></div><div><div class="who"></div><div class="when"></div></div><div class="c-tools"><button class="btn sm" data-ca="resolve" title="${c.resolved ? 'Εκ νέου άνοιγμα' : 'Επίλυση νήματος'}"><i data-lucide="${c.resolved ? 'rotate-ccw' : 'check'}"></i></button><button class="btn sm" data-ca="del" title="Διαγραφή νήματος"><i data-lucide="trash-2"></i></button></div></div>
      <div class="quote"></div><textarea class="c-main" rows="2" placeholder="Γράψε σχόλιο…"></textarea><div class="replies"></div>
      ${c.resolved ? '<div class="c-res">Επιλύθηκε</div>' : '<textarea class="c-reply" rows="1" placeholder="Απάντηση… (Ctrl+Enter για δημοσίευση)"></textarea>'}`;
    card.querySelector('.av').textContent = (c.author || '?').trim()[0]?.toUpperCase() || '?';
    card.querySelector('.who').textContent = c.author || 'Χρήστης';
    card.querySelector('.when').textContent = fmtDate(c.date);
    card.querySelector('.quote').textContent = editor.state.doc.textBetween(c.from, c.to, ' ');
    const ta = card.querySelector('.c-main');
    ta.value = c.text; ta.readOnly = !!c.resolved;
    ta.addEventListener('change', () => updateComment(editor, c.id, { text: ta.value }));
    const rp = card.querySelector('.replies');
    (c.replies || []).forEach((r, i) => {
      const d = document.createElement('div'); d.className = 'reply';
      d.innerHTML = '<div class="ch"><div class="av sm"></div><div><div class="who"></div><div class="when"></div></div><button class="btn sm" title="Διαγραφή απάντησης"><i data-lucide="x"></i></button></div><div class="rtext"></div>';
      d.querySelector('.av').textContent = (r.author || '?')[0].toUpperCase(); d.querySelector('.who').textContent = r.author; d.querySelector('.when').textContent = fmtDate(r.date); d.querySelector('.rtext').textContent = r.text;
      d.querySelector('button').onclick = (e) => { e.stopPropagation(); updateComment(editor, c.id, { replies: (c.replies || []).filter((_, k) => k !== i) }); renderComments(); };
      rp.appendChild(d);
    });
    const reply = card.querySelector('.c-reply');
    reply?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && reply.value.trim()) { e.preventDefault(); updateComment(editor, c.id, { replies: [...(c.replies || []), { author: me, date: new Date().toISOString(), text: reply.value.trim() }] }); reply.value = ''; reply.blur(); renderComments(); }
    });
    ta.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); ta.blur(); } });
    card.querySelector('[data-ca="resolve"]').onclick = (e) => { e.stopPropagation(); updateComment(editor, c.id, { resolved: !c.resolved }); renderComments(); };
    card.querySelector('[data-ca="del"]').onclick = (e) => { e.stopPropagation(); updateComment(editor, c.id, null); renderComments(); };
    card.onclick = (e) => { if (e.target.tagName === 'TEXTAREA') return; state.activeComment = c.id; gotoPos(c.from); renderComments(); };
    box.appendChild(card);
  }
  icons();
  if (commentView.mode === 'ctx') positionCards(list);
}
/** Προβολή «Δίπλα στο κείμενο»: κάθε κάρτα στο ύψος του σχολιασμένου κειμένου, χωρίς επικαλύψεις. */
function positionCards(list) {
  const box = $('#commentList'); const top0 = box.getBoundingClientRect().top - box.scrollTop; let last = 0;
  for (const c of list) {
    const card = box.querySelector(`[data-cid="${CSS.escape(c.id)}"]`); if (!card) continue;
    let y = 0; try { y = editor.view.coordsAtPos(c.from).top - top0; } catch { /* */ }
    y = Math.max(y, last); card.style.top = y + 'px'; last = y + card.offsetHeight + 8;
  }
  box.style.setProperty('--ctx-h', last + 'px');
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
