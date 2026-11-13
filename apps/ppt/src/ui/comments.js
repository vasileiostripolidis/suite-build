// Σχόλια σε διαφάνειες (Αναθεώρηση): νέο σχόλιο, απαντήσεις, επίλυση, διαγραφή, προηγούμενο/επόμενο,
// δείκτες πάνω στη διαφάνεια και τμήμα σχολίων. comment = { id, author, text, date, x, y, done?, replies:[{ id, author, text, date }] }
import { S, $, $$, on, emit, slide, selected, commands, toast, esc } from './state.js';
import { uid } from '../core/model.js';
import { registerMenu } from './menus.js';
import { dialog } from './dialogs.js';
import { icons } from './icons.js';
import { goTo } from './thumbs.js';

const change = (label, fn) => S.hist.change(label, fn);
let focusId = null; // σχόλιο σε εστίαση στο τμήμα
const NAME_KEY = 'suite.userName';
async function userName() {
  let n = localStorage.getItem(NAME_KEY);
  if (!n) {
    const r = await dialog({ title: 'Το όνομά σας', body: '<p>Με αυτό το όνομα θα εμφανίζονται τα σχόλιά σας.</p><label class="fld">Όνομα<input name="n" class="sel" style="width:300px;height:30px" required></label>', ok: 'OK' });
    n = r?.n?.trim(); if (!n) return null; localStorage.setItem(NAME_KEY, n.slice(0, 60));
  }
  return n;
}
const when = (d) => { try { return new Date(d).toLocaleString('el-GR', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }); } catch { return ''; } };
const initials = (n) => String(n || '?').split(/\s+/).map((w) => w[0]).join('').slice(0, 2).toUpperCase();
const all = () => S.pres.slides.flatMap((sl, i) => (sl.comments || []).map((c) => ({ sl, i, c })));

async function newComment() {
  const sl = slide(); if (!sl) return; const name = await userName(); if (!name) return;
  const s = selected()[0]; const x = s ? Math.min(S.pres.size.w - 20, s.x + s.w) : 12; const y = s ? s.y : 12;
  const c = { id: uid('cm'), author: name, text: '', date: new Date().toISOString(), x, y, replies: [] };
  change('Νέο σχόλιο', () => { (sl.comments ||= []).push(c); });
  focusId = c.id; showPane(true); setTimeout(() => $(`#cmPane [data-id="${c.id}"] textarea`)?.focus(), 0);
}
function remove(id) {
  const sl = S.pres.slides.find((x) => x.comments?.some((c) => c.id === id)); if (!sl) return;
  change('Διαγραφή σχολίου', () => { sl.comments = sl.comments.filter((c) => c.id !== id); if (!sl.comments.length) delete sl.comments; });
  if (focusId === id) focusId = null; render();
}
function step(d) {
  const list = all(); if (!list.length) { toast('Δεν υπάρχουν σχόλια στην παρουσίαση.'); return; }
  let i = list.findIndex((x) => x.c.id === focusId);
  if (i < 0) { i = d > 0 ? list.findIndex((x) => x.i >= S.cur) : list.map((x) => x.i <= S.cur).lastIndexOf(true); if (i < 0) i = d > 0 ? 0 : list.length - 1; } else i = (i + d + list.length) % list.length;
  const t = list[i]; focusId = t.c.id; if (t.i !== S.cur) goTo(t.i); showPane(true);
  $(`#cmPane [data-id="${t.c.id}"]`)?.scrollIntoView({ block: 'nearest' });
}
function showPane(on = true) { const p = $('#cmPane'); p.hidden = !on; $$('[data-cmd="showComments"]').forEach((b) => b.classList.toggle('on', on)); render(); emit('layout'); }

/* ---------- τμήμα σχολίων ---------- */
function render() {
  const p = $('#cmPane'); if (!p || p.hidden) { emit('commentsChanged'); return; }
  const sl = slide(); const list = sl?.comments || [];
  p.querySelector('.cm-list').innerHTML = list.length ? list.map((c) => `<div class="cm-card${c.id === focusId ? ' on' : ''}${c.done ? ' done' : ''}" data-id="${c.id}">
      <div class="cm-h"><span class="cm-av">${esc(initials(c.author))}</span><b>${esc(c.author)}</b><small>${when(c.date)}</small><span class="grow"></span>
        <button class="cm-b" data-a="done" title="${c.done ? 'Επανενεργοποίηση' : 'Επίλυση νήματος'}"><i data-lucide="${c.done ? 'rotate-ccw' : 'check'}"></i></button><button class="cm-b" data-a="del" title="Διαγραφή νήματος"><i data-lucide="trash-2"></i></button></div>
      ${c.text || c.id !== focusId ? `<div class="cm-t">${esc(c.text) || '<i>(κενό)</i>'}</div>` : ''}
      ${!c.text && c.id === focusId ? '<textarea class="cm-in" placeholder="Γράψτε ένα σχόλιο… (Ctrl+Enter για δημοσίευση)"></textarea><div class="cm-acts"><button class="pbtn primary" data-a="post">Δημοσίευση</button></div>' : ''}
      ${(c.replies || []).map((r) => `<div class="cm-r"><div class="cm-h"><span class="cm-av s">${esc(initials(r.author))}</span><b>${esc(r.author)}</b><small>${when(r.date)}</small></div><div class="cm-t">${esc(r.text)}</div></div>`).join('')}
      ${c.text && !c.done ? '<input class="cm-reply" placeholder="Απάντηση…">' : ''}${c.done ? '<div class="cm-done">Επιλύθηκε</div>' : ''}
    </div>`).join('') : '<div class="ap-empty">Δεν υπάρχουν σχόλια σε αυτή τη διαφάνεια. Πατήστε «Νέο σχόλιο».</div>';
  p.querySelector('.cm-count').textContent = all().length ? `${all().length} συνολικά` : '';
  icons(p); emit('commentsChanged');
}
async function post(card) {
  const id = card.dataset.id; const sl = slide(); const c = sl.comments.find((x) => x.id === id); const t = card.querySelector('textarea')?.value.trim(); if (!t) return;
  change('Σχόλιο', () => { c.text = t; c.date = new Date().toISOString(); }); render();
}
async function reply(card, text) {
  const id = card.dataset.id; const sl = slide(); const c = sl.comments.find((x) => x.id === id); if (!text.trim()) return; const name = await userName(); if (!name) return;
  change('Απάντηση σε σχόλιο', () => { (c.replies ||= []).push({ id: uid('cr'), author: name, text: text.trim(), date: new Date().toISOString() }); }); focusId = id; render();
}

/** Δείκτες σχολίων πάνω στη διαφάνεια (επικάλυψη της περιοχής επεξεργασίας). */
export function commentMarkers(ov, z) {
  const sl = slide(); if (!sl?.comments?.length || S.hideCommentMarks) return;
  for (const c of sl.comments) {
    const m = document.createElement('div'); m.className = 'cm-mark' + (c.id === focusId ? ' on' : '') + (c.done ? ' done' : ''); m.dataset.cm = c.id; m.title = `${c.author}: ${c.text}`;
    m.style.left = 40 + c.x * z + 'px'; m.style.top = 40 + c.y * z + 'px'; m.innerHTML = '<svg viewBox="0 0 24 24"><path d="M4 4h16v11H9l-5 4z"/></svg>'; ov.appendChild(m);
  }
}

Object.assign(commands, {
  newComment, prevComment: () => step(-1), nextComment: () => step(1),
  showComments: () => showPane($('#cmPane').hidden),
  deleteComment: () => { if (focusId) remove(focusId); else toast('Επιλέξτε ένα σχόλιο στο τμήμα σχολίων.'); },
});
registerMenu('deleteCommentMenu', () => [
  { label: 'Διαγραφή σχολίου', icon: 'message-square-x', disabled: !focusId, fn: () => remove(focusId) },
  { label: 'Διαγραφή όλων των σχολίων της διαφάνειας', icon: 'trash', disabled: !slide()?.comments?.length, fn: () => { const sl = slide(); change('Διαγραφή σχολίων', () => { delete sl.comments; }); focusId = null; render(); } },
  { label: 'Διαγραφή όλων των σχολίων της παρουσίασης', icon: 'trash-2', disabled: !all().length, fn: () => { change('Διαγραφή όλων των σχολίων', () => { for (const sl of S.pres.slides) delete sl.comments; }); focusId = null; render(); } },
]);

export function initComments() {
  const p = $('#cmPane');
  p.addEventListener('click', (e) => {
    const card = e.target.closest('.cm-card'); const a = e.target.closest('[data-a]')?.dataset.a;
    if (e.target.closest('[data-a="close"]')) { showPane(false); return; }
    if (e.target.closest('[data-a="new"]')) { newComment(); return; }
    if (!card) return; const id = card.dataset.id;
    if (a === 'del') { remove(id); return; }
    if (a === 'done') { const c = slide().comments.find((x) => x.id === id); change(c.done ? 'Επανενεργοποίηση σχολίου' : 'Επίλυση σχολίου', () => { c.done = !c.done || undefined; }); render(); return; }
    if (a === 'post') { post(card); return; }
    if (focusId !== id) { focusId = id; render(); }
  });
  p.addEventListener('keydown', (e) => {
    const card = e.target.closest('.cm-card'); if (!card) return; e.stopPropagation();
    if (e.target.matches('textarea') && e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); post(card); }
    if (e.target.matches('.cm-reply') && e.key === 'Enter') { e.preventDefault(); reply(card, e.target.value); }
  });
  document.addEventListener('pointerdown', (e) => { const m = e.target.closest('.cm-mark'); if (!m) return; e.stopPropagation(); e.preventDefault(); focusId = m.dataset.cm; showPane(true); }, true);
  on('slide', () => render()); on('changed', () => render());
}
