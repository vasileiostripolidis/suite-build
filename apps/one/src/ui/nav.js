// Πλοήγηση: σημειωματάρια, ενότητες (με χρώματα), σελίδες και υποσελίδες, πολλαπλή επιλογή σελίδων (Ctrl/Shift),
// μεταφορά-απόθεση, μενού περιβάλλοντος, κάδος σημειωματαρίου και αποτελέσματα αναζήτησης.
import { S, $, $$, emit, on, commands, toast, esc } from './state.js';
import { newPage, newSection, normalizePage, pageTitle, pageText, SECTION_COLORS, NOTEBOOK_COLORS, uid } from '../core/model.js';
import { showMenu } from './menus.js';
import { dialog, confirmBox } from './dialogs.js';
import { icons } from './icons.js';
import { norm } from './page.js';
import { isLocked, isProtected } from '../core/protect.js';

let touchBook = () => {};
export function initNav({ onBookChange }) {
  touchBook = onBookChange;
  $('#bookBtn').addEventListener('click', () => bookMenu());
  wireList($('#sections'), 'section'); wireList($('#pages'), 'page');
  $('#pages').addEventListener('keydown', pagesKey);
  $('#sections').addEventListener('keydown', (e) => { if (e.key === 'Delete') { e.preventDefault(); deleteSection(S.sec); } if (e.key === 'F2') { e.preventDefault(); renameSection(S.sec); } });
}
const LAST = 'one.last';
const nb = () => S.book?.nb;

/* ---------- απόδοση ---------- */
export function renderNav() {
  const b = nb();
  $('#bookName').textContent = b ? b.name : 'Χωρίς σημειωματάριο';
  $('#bookIc').style.background = b?.color || '#999';
  renderSections(); renderPages();
}
function renderSections() {
  const el = $('#sections'); el.textContent = '';
  for (const s of nb()?.sections || []) {
    const d = document.createElement('div'); d.className = 'item sec' + (s === S.sec ? ' on' : ''); d.dataset.id = s.id; d.draggable = true;
    d.innerHTML = `<span class="sw" style="background:${esc(s.color)}"></span><span class="nm">${esc(s.name)}</span>${isProtected(s) ? `<i data-lucide="${isLocked(s) ? 'lock' : 'lock-open'}" class="sec-lock"></i>` : ''}`; d.title = s.name;
    el.appendChild(d);
  }
  icons(el);
}
export function renderPages() {
  const el = $('#pages'); el.textContent = '';
  if (S.search) { renderResults(el); return; }
  $('#pagesTitle').textContent = S.sec ? S.sec.name : 'Σελίδες';
  if (isLocked(S.sec)) { el.innerHTML = '<div class="empty">Κλειδωμένη ενότητα</div>'; return; }
  for (const p of S.sec?.pages || []) {
    const d = document.createElement('div'); d.className = 'item pg' + (p === S.page ? ' on' : '') + (S.pageSel.includes(p.id) && p !== S.page ? ' msel' : '') + (p.level ? ' sub' : ''); d.dataset.id = p.id; d.draggable = true;
    const prev = pageText(p).split('\n').filter((l) => l.trim())[p.title.trim() ? 0 : 1] || '';
    d.innerHTML = `<b>${esc(pageTitle(p))}</b><small>${esc(prev.slice(0, 80)) || new Date(p.modified).toLocaleDateString('el-GR')}</small>`;
    el.appendChild(d);
  }
}
on('pageTitle', () => { const d = $(`#pages [data-id="${S.page?.id}"] b`); if (d) d.textContent = pageTitle(S.page); refreshTitle(); });
function refreshTitle() { emit('title'); }

/* ---------- μετάβαση ---------- */
export function openPage(p, { keepSel = false } = {}) {
  if (!p) { S.page = null; emit('page'); renderPages(); return; }
  for (const s of nb()?.sections || []) if (s.pages.includes(p)) S.sec = s;
  S.page = p; if (!keepSel) S.pageSel = [p.id];
  try { localStorage.setItem(LAST, JSON.stringify({ book: nb()?.id, sec: S.sec?.id, page: p.id })); } catch { /* */ }
  emit('page'); renderSections(); renderPages();
  $(`#pages [data-id="${p.id}"]`)?.scrollIntoView({ block: 'nearest' });
}
export function openSection(s) { S.sec = s; const p = s.pages.find((x) => x.id === s.lastPage) || s.pages[0]; if (p) openPage(p); else { S.page = null; emit('page'); renderSections(); renderPages(); } }
export function openBook(entry, loc) {
  S.book = entry; S.search = null; const b = entry?.nb;
  if (!b) { S.sec = null; S.page = null; renderNav(); emit('page'); return; }
  purgeTrash(b);
  const sec = b.sections.find((s) => s.id === loc?.sec) || b.sections[0];
  S.sec = sec || null; renderNav();
  const p = sec?.pages.find((x) => x.id === loc?.page) || sec?.pages[0];
  if (p) openPage(p); else { S.page = null; emit('page'); }
  emit('title');
}
export const lastLocation = () => { try { return JSON.parse(localStorage.getItem(LAST) || 'null'); } catch { return null; } };
on('page', () => { if (S.sec && S.page) S.sec.lastPage = S.page.id; });

/* ---------- σημειωματάρια ---------- */
function bookMenu() {
  const items = [{ header: 'Σημειωματάρια' }];
  for (const e of S.books) items.push({ label: e.nb.name, swatch: `<span class="book-ic" style="background:${esc(e.nb.color)}"></span>`, checked: e === S.book, fn: () => openBook(e) });
  items.push('-', { label: 'Νέο σημειωματάριο…', icon: 'book-plus', cmd: 'newNotebook' }, { label: 'Άνοιγμα σημειωματαρίου…', icon: 'folder-open', cmd: 'openNotebook' });
  if (S.book) items.push('-', { label: 'Μετονομασία…', icon: 'pencil', fn: () => renameBook() }, { label: 'Χρώμα', icon: 'palette', sub: () => NOTEBOOK_COLORS.map((c) => ({ label: c, html: `<span class="sw-l" style="background:${c}"></span>`, fn: () => { nb().color = c; touchBook(); renderNav(); } })) }, { label: 'Κλείσιμο αυτού του σημειωματαρίου', icon: 'x', cmd: 'closeNotebook' });
  showMenu(0, 0, items, { anchor: $('#bookBtn') });
}
async function renameBook() {
  const r = await dialog({ title: 'Μετονομασία σημειωματαρίου', body: `<label class="fld">Όνομα<input name="n" value="${esc(nb().name)}" class="sel" style="width:300px;height:30px"></label>` });
  if (r?.n?.trim()) { nb().name = r.n.trim().slice(0, 80); touchBook(); renderNav(); emit('title'); }
}

/* ---------- ενότητες ---------- */
export function addSection() {
  const b = nb(); if (!b) return;
  const used = new Set(b.sections.map((s) => s.color)); const color = SECTION_COLORS.find((c) => !used.has(c)) || SECTION_COLORS[b.sections.length % SECTION_COLORS.length];
  let n = 1; while (b.sections.some((s) => s.name === `Νέα ενότητα ${n}`)) n++;
  const s = newSection(`Νέα ενότητα ${n}`, color); const i = b.sections.indexOf(S.sec);
  b.sections.splice(i < 0 ? b.sections.length : i + 1, 0, s); touchBook(); openSection(s); renameSection(s);
}
export async function renameSection(s) {
  if (!s) return;
  const r = await dialog({ title: 'Μετονομασία ενότητας', body: `<label class="fld">Όνομα<input name="n" value="${esc(s.name)}" class="sel" style="width:300px;height:30px"></label>` });
  if (r?.n?.trim()) { s.name = r.n.trim().slice(0, 80); touchBook(); renderNav(); }
}
export async function deleteSection(s) {
  const b = nb(); if (!s || !b) return;
  if (!(await confirmBox(`Να διαγραφεί η ενότητα «${esc(s.name)}» με ${s.pages.length} ${s.pages.length === 1 ? 'σελίδα' : 'σελίδες'}; Θα μπορείτε να την επαναφέρετε από τον Κάδο σημειωματαρίου.`, 'Διαγραφή', 'Διαγραφή ενότητας'))) return;
  const i = b.sections.indexOf(s); b.sections.splice(i, 1);
  b.trash.push({ id: uid(), kind: 'section', item: s, at: i, deleted: Date.now() });
  touchBook(); const next = b.sections[Math.min(i, b.sections.length - 1)];
  if (next) openSection(next); else { S.sec = null; S.page = null; renderNav(); emit('page'); }
  toast('Η ενότητα μεταφέρθηκε στον Κάδο σημειωματαρίου.');
}
function sectionMenu(s, x, y) {
  const b = nb(); const i = b.sections.indexOf(s);
  showMenu(x, y, [
    { label: 'Μετονομασία', icon: 'pencil', kbd: 'F2', fn: () => renameSection(s) },
    { label: 'Χρώμα ενότητας', icon: 'palette', sub: () => SECTION_COLORS.map((c) => ({ label: c, html: `<span class="sw-l" style="background:${c}"></span>`, fn: () => { s.color = c; touchBook(); renderSections(); } })) },
    '-',
    { label: 'Μετακίνηση επάνω', icon: 'arrow-up', disabled: i <= 0, fn: () => { b.sections.splice(i, 1); b.sections.splice(i - 1, 0, s); touchBook(); renderSections(); } },
    { label: 'Μετακίνηση κάτω', icon: 'arrow-down', disabled: i >= b.sections.length - 1, fn: () => { b.sections.splice(i, 1); b.sections.splice(i + 1, 0, s); touchBook(); renderSections(); } },
    S.books.length > 1 ? { label: 'Μετακίνηση σε σημειωματάριο', icon: 'book-open', sub: () => S.books.filter((e) => e !== S.book).map((e) => ({ label: e.nb.name, fn: () => moveSectionToBook(s, e) })) } : null,
    '-',
    isProtected(s) ? { label: 'Αλλαγή κωδικού…', icon: 'key-round', disabled: isLocked(s), fn: () => commands.protectSection(s) } : { label: 'Προστασία με κωδικό…', icon: 'lock-keyhole', fn: () => commands.protectSection(s) },
    isProtected(s) ? { label: 'Κατάργηση κωδικού', icon: 'lock-open', disabled: isLocked(s), fn: () => commands.removeProtection(s) } : null,
    '-',
    { label: 'Νέα ενότητα', icon: 'plus', kbd: 'Ctrl+T', fn: addSection },
    { label: 'Διαγραφή ενότητας', icon: 'trash-2', fn: () => deleteSection(s) },
  ]);
}
function moveSectionToBook(s, e) {
  const b = nb(); b.sections.splice(b.sections.indexOf(s), 1); e.nb.sections.push(s);
  touchBook(e); touchBook(); toast(`Η ενότητα μετακινήθηκε στο «${e.nb.name}».`);
  if (S.sec === s) { const n = b.sections[0]; if (n) openSection(n); else { S.sec = null; S.page = null; emit('page'); } }
  renderNav();
}

/* ---------- σελίδες ---------- */
/** Η σελίδα με τις υποσελίδες της (οι υποσελίδες ακολουθούν την κύρια). */
function withSubs(sec, p) { const i = sec.pages.indexOf(p); const out = [p]; if (!p.level) for (let j = i + 1; j < sec.pages.length && sec.pages[j].level; j++) out.push(sec.pages[j]); return out; }
export function selectedPages() { const set = new Set([...S.pageSel, S.page?.id]); return (S.sec?.pages || []).filter((p) => set.has(p.id)); }
export function addPage({ sub = false, title = '', blocks } = {}) {
  if (!S.sec) { if (!nb()) return; if (!nb().sections.length) { addSection(); return; } S.sec = nb().sections[0]; }
  const sec = S.sec; const cur = S.page && sec.pages.includes(S.page) ? S.page : null;
  const p = newPage(title, sub || cur?.level ? 1 : 0); if (blocks) p.blocks = blocks;
  // νέα σελίδα: μετά την τρέχουσα (και τις υποσελίδες της)
  let i = cur ? sec.pages.indexOf(cur) + 1 : sec.pages.length;
  if (cur && !sub) while (i < sec.pages.length && sec.pages[i].level && !cur.level) i++;
  sec.pages.splice(i, 0, p); touchBook(); openPage(p);
  setTimeout(() => { const t = $('#pageTitle'); t.focus(); }, 0);
  return p;
}
export async function deletePages(list = selectedPages()) {
  const sec = S.sec; if (!sec || !list.length) return;
  const all = [...new Set(list.flatMap((p) => withSubs(sec, p)))];
  if (isProtected(sec) && !(await confirmBox(`Η ενότητα προστατεύεται με κωδικό, οπότε οι σελίδες της δεν μπαίνουν στον κάδο. Να διαγραφούν οριστικά ${all.length === 1 ? 'η σελίδα' : `${all.length} σελίδες`};`, 'Διαγραφή', 'Οριστική διαγραφή'))) return;
  const b = nb(); const first = sec.pages.indexOf(all[0]);
  for (const p of all) { const i = sec.pages.indexOf(p); sec.pages.splice(i, 1); if (isProtected(sec)) continue; b.trash.push({ id: uid(), kind: 'page', item: p, sec: sec.id, secName: sec.name, at: i, deleted: Date.now() }); }
  touchBook(); S.pageSel = [];
  const next = sec.pages[Math.min(first, sec.pages.length - 1)];
  openPage(next || null);
  toast(isProtected(sec) ? 'Η διαγραφή ολοκληρώθηκε.' : all.length === 1 ? 'Η σελίδα μεταφέρθηκε στον Κάδο σημειωματαρίου.' : `${all.length} σελίδες μεταφέρθηκαν στον Κάδο σημειωματαρίου.`);
}
export function duplicatePages(list = selectedPages()) {
  const sec = S.sec; let last = null;
  for (const p of list) { const c = normalizePage(JSON.parse(JSON.stringify(p))); c.id = uid(); c.created = c.modified = Date.now(); c.title = p.title ? `${p.title} (αντίγραφο)` : ''; for (const bl of c.blocks) bl.id = uid(); const at = sec.pages.indexOf(withSubs(sec, p).at(-1)) + 1; sec.pages.splice(at, 0, c); last = c; }
  touchBook(); if (last) openPage(last);
}
export function setLevel(list, level) { for (const p of list) if (S.sec.pages.indexOf(p) > 0 || !level) p.level = level; touchBook(); renderPages(); }
export function movePagesToSection(list, target, book = S.book) {
  const sec = S.sec; const all = [...new Set(list.flatMap((p) => withSubs(sec, p)))];
  for (const p of all) sec.pages.splice(sec.pages.indexOf(p), 1);
  if (all[0]) all[0].level = 0; target.pages.push(...all);
  touchBook(); if (book !== S.book) touchBook(book);
  toast(all.length === 1 ? `Η σελίδα μετακινήθηκε στην ενότητα «${target.name}».` : `${all.length} σελίδες μετακινήθηκαν στην ενότητα «${target.name}».`);
  S.pageSel = []; openPage(sec.pages[0] || null);
}
function pageMenu(x, y) {
  const list = selectedPages(); const n = list.length; const sec = S.sec;
  const targets = () => S.books.flatMap((e) => [{ header: e.nb.name }, ...e.nb.sections.filter((s) => s !== sec).map((s) => ({ label: s.name, swatch: `<span class="sw-l" style="background:${esc(s.color)}"></span>`, fn: () => movePagesToSection(list, s, e) }))]);
  showMenu(x, y, [
    { label: 'Νέα σελίδα', icon: 'file-plus-2', kbd: 'Ctrl+N', fn: () => addPage() },
    { label: 'Νέα υποσελίδα', icon: 'file-plus', kbd: 'Ctrl+Alt+Shift+N', fn: () => addPage({ sub: true }) },
    '-',
    { label: n > 1 ? `Υποσελίδες (${n})` : 'Δημιουργία υποσελίδας', icon: 'indent-increase', kbd: 'Ctrl+Alt+]', disabled: sec.pages.indexOf(list[0]) === 0, fn: () => setLevel(list, 1) },
    { label: 'Προαγωγή υποσελίδας', icon: 'indent-decrease', kbd: 'Ctrl+Alt+[', disabled: !list.some((p) => p.level), fn: () => setLevel(list, 0) },
    '-',
    { label: n > 1 ? `Διπλότυπο (${n})` : 'Διπλότυπο σελίδας', icon: 'copy-plus', fn: () => duplicatePages(list) },
    { label: n > 1 ? `Μετακίνηση ${n} σελίδων σε` : 'Μετακίνηση σε', icon: 'folder-input', sub: targets },
    { label: n > 1 ? `Διαγραφή ${n} σελίδων` : 'Διαγραφή σελίδας', icon: 'trash-2', kbd: 'Delete', fn: () => deletePages(list) },
  ]);
}
function pagesKey(e) {
  const sec = S.sec; if (!sec || S.search) return;
  const i = sec.pages.indexOf(S.page); const ctrl = e.ctrlKey || e.metaKey;
  if (e.key === 'Delete') { e.preventDefault(); deletePages(); return; }
  if (ctrl && e.key.toLowerCase() === 'a') { e.preventDefault(); S.pageSel = sec.pages.map((p) => p.id); renderPages(); return; }
  if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
    e.preventDefault(); const j = Math.max(0, Math.min(sec.pages.length - 1, i + (e.key === 'ArrowDown' ? 1 : -1))); if (j === i) return;
    if (e.shiftKey) { if (!anchor) anchor = S.page.id; const a = sec.pages.findIndex((p) => p.id === anchor); const [lo, hi] = [Math.min(a, j), Math.max(a, j)]; S.pageSel = sec.pages.slice(lo, hi + 1).map((p) => p.id); openPage(sec.pages[j], { keepSel: true }); }
    else { anchor = null; openPage(sec.pages[j]); }
    $('#pages').focus(); return;
  }
  if (e.key === 'Enter') { e.preventDefault(); $('#pageTitle').focus(); }
}

/* ---------- κλικ, μενού, μεταφορά-απόθεση ---------- */
let anchor = null; let drag = null;
function wireList(el, kind) {
  el.addEventListener('mousedown', (e) => {
    const it = e.target.closest('.item'); if (!it || e.button !== 0) return;
    if (kind === 'section') { const s = nb().sections.find((x) => x.id === it.dataset.id); if (s && s !== S.sec) { S.search = null; openSection(s); } return; }
    if (S.search) { openResult(it.dataset.id); return; }
    const sec = S.sec; const p = sec.pages.find((x) => x.id === it.dataset.id); if (!p) return;
    if (e.ctrlKey || e.metaKey) { // Ctrl: προσθήκη/αφαίρεση από την επιλογή
      const set = new Set(selectedPages().map((x) => x.id)); if (set.has(p.id) && set.size > 1) { set.delete(p.id); S.pageSel = [...set]; if (p === S.page) openPage(sec.pages.find((x) => set.has(x.id)), { keepSel: true }); else renderPages(); } else { set.add(p.id); S.pageSel = [...set]; openPage(p, { keepSel: true }); }
      anchor = p.id; return;
    }
    if (e.shiftKey) { const a = sec.pages.findIndex((x) => x.id === (anchor || S.page?.id)); const j = sec.pages.indexOf(p); const [lo, hi] = [Math.min(a, j), Math.max(a, j)]; S.pageSel = sec.pages.slice(lo, hi + 1).map((x) => x.id); openPage(p, { keepSel: true }); return; }
    anchor = p.id;
    if (selectedPages().length > 1 && S.pageSel.includes(p.id)) { pendingSingle = p; return; } // ίσως σύρσιμο πολλών
    openPage(p);
  });
  el.addEventListener('mouseup', (e) => { if (pendingSingle && e.target.closest('.item')?.dataset.id === pendingSingle.id) openPage(pendingSingle); pendingSingle = null; });
  el.addEventListener('dblclick', (e) => { const it = e.target.closest('.item'); if (!it) return; if (kind === 'section') renameSection(nb().sections.find((x) => x.id === it.dataset.id)); else if (!S.search) $('#pageTitle').focus(); });
  el.addEventListener('contextmenu', (e) => {
    e.preventDefault(); const it = e.target.closest('.item');
    if (kind === 'section') { if (it) sectionMenu(nb().sections.find((x) => x.id === it.dataset.id), e.clientX, e.clientY); else showMenu(e.clientX, e.clientY, [{ label: 'Νέα ενότητα', icon: 'plus', fn: addSection }]); return; }
    if (S.search) return;
    if (!it) { showMenu(e.clientX, e.clientY, [{ label: 'Νέα σελίδα', icon: 'file-plus-2', fn: () => addPage() }]); return; }
    const p = S.sec.pages.find((x) => x.id === it.dataset.id); if (p && !selectedPages().includes(p)) openPage(p);
    pageMenu(e.clientX, e.clientY);
  });
  el.addEventListener('dragstart', (e) => {
    const it = e.target.closest('.item'); if (!it || S.search) { e.preventDefault(); return; }
    pendingSingle = null;
    if (kind === 'section') drag = { kind, id: it.dataset.id };
    else { const p = S.sec.pages.find((x) => x.id === it.dataset.id); const list = selectedPages().includes(p) ? selectedPages() : [p]; drag = { kind, ids: list.map((x) => x.id) }; }
    e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/x-one', '1');
  });
  el.addEventListener('dragover', (e) => {
    if (!drag) return; const it = e.target.closest('.item');
    if (drag.kind === 'page' && kind === 'section') { if (it) { e.preventDefault(); mark(it, 'drop-in'); } return; }
    if (drag.kind !== kind) return; e.preventDefault();
    if (!it) { mark(null); return; } const r = it.getBoundingClientRect(); mark(it, e.clientY < r.top + r.height / 2 ? 'drop-before' : 'drop-after');
  });
  el.addEventListener('dragleave', (e) => { if (!el.contains(e.relatedTarget)) mark(null); });
  el.addEventListener('drop', (e) => {
    if (!drag) return; e.preventDefault(); const it = e.target.closest('.item'); const how = it?.classList.contains('drop-before') ? 'before' : 'after'; mark(null);
    const d = drag; drag = null; if (!it) return;
    if (d.kind === 'page' && kind === 'section') { const t = nb().sections.find((x) => x.id === it.dataset.id); if (t && t !== S.sec) movePagesToSection(S.sec.pages.filter((p) => d.ids.includes(p.id)), t); return; }
    if (kind === 'section') { const arr = nb().sections; const s = arr.find((x) => x.id === d.id); const t = arr.find((x) => x.id === it.dataset.id); if (s === t) return; arr.splice(arr.indexOf(s), 1); arr.splice(arr.indexOf(t) + (how === 'after' ? 1 : 0), 0, s); touchBook(); renderSections(); return; }
    const sec = S.sec; const moving = [...new Set(sec.pages.filter((p) => d.ids.includes(p.id)).flatMap((p) => withSubs(sec, p)))];
    const t = sec.pages.find((x) => x.id === it.dataset.id); if (moving.includes(t)) return;
    for (const p of moving) sec.pages.splice(sec.pages.indexOf(p), 1);
    let at = sec.pages.indexOf(t) + (how === 'after' ? 1 : 0); if (how === 'after' && !t.level) while (at < sec.pages.length && sec.pages[at].level) at++;
    if (at === 0 && moving[0].level) moving[0].level = 0;
    sec.pages.splice(at, 0, ...moving); touchBook(); renderPages();
  });
  el.addEventListener('dragend', () => { drag = null; mark(null); });
}
let pendingSingle = null;
function mark(it, cls) { $$('.drop-before, .drop-after, .drop-in').forEach((x) => x.classList.remove('drop-before', 'drop-after', 'drop-in')); if (it && cls) it.classList.add(cls); }

/* ---------- κάδος ---------- */
const DAYS60 = 60 * 86400000;
function purgeTrash(b) { const n = b.trash.length; b.trash = b.trash.filter((t) => Date.now() - t.deleted < DAYS60); if (b.trash.length !== n) touchBook(); }
export async function showTrash() {
  const b = nb(); if (!b) return;
  const rows = [...b.trash].reverse();
  const body = rows.length ? `<div class="trash">${rows.map((t) => `<label class="trash-row"><input type="checkbox" name="t:${t.id}"><i data-lucide="${t.kind === 'section' ? 'folder' : 'file-text'}"></i><span><b>${esc(t.kind === 'section' ? t.item.name : pageTitle(t.item))}</b><small>${t.kind === 'section' ? `Ενότητα · ${t.item.pages.length} σελίδες` : `Σελίδα · από «${esc(t.secName)}»`} · ${new Date(t.deleted).toLocaleString('el-GR', { dateStyle: 'short', timeStyle: 'short' })}</small></span></label>`).join('')}</div><p class="fc-note">Τα στοιχεία διαγράφονται οριστικά μετά από 60 ημέρες.</p>` : '<p>Ο κάδος είναι άδειος.</p>';
  const r = await dialog({ title: 'Κάδος σημειωματαρίου', body, ok: rows.length ? 'Επαναφορά' : 'OK', cancel: rows.length ? 'Άκυρο' : null, width: '560px', onOpen: (d) => { icons(d); if (rows.length) { const f = d.querySelector('.dlg-f'); const x = document.createElement('button'); x.type = 'button'; x.className = 'pbtn'; x.textContent = 'Οριστική διαγραφή'; x.style.marginRight = 'auto'; x.onclick = async () => { const ids = [...d.querySelectorAll('input:checked')].map((i) => i.name.slice(2)); if (!ids.length) return; b.trash = b.trash.filter((t) => !ids.includes(t.id)); touchBook(); d.close(); toast('Διαγράφηκαν οριστικά.'); }; f.prepend(x); } } });
  if (!r || !rows.length) return;
  const ids = Object.keys(r).filter((k) => k.startsWith('t:') && r[k]).map((k) => k.slice(2)); if (!ids.length) return;
  let lastPage = null;
  for (const id of ids) {
    const t = b.trash.find((x) => x.id === id); if (!t) continue;
    if (t.kind === 'section') { b.sections.splice(Math.min(t.at, b.sections.length), 0, t.item); }
    else { let sec = b.sections.find((s) => s.id === t.sec); if (!sec) { sec = newSection(t.secName || 'Ανακτημένες σελίδες'); sec.pages = []; b.sections.push(sec); } sec.pages.splice(Math.min(t.at, sec.pages.length), 0, t.item); lastPage = t.item; }
    b.trash = b.trash.filter((x) => x !== t);
  }
  touchBook(); renderNav(); if (lastPage) openPage(lastPage);
  toast(ids.length === 1 ? 'Έγινε επαναφορά.' : `Έγινε επαναφορά ${ids.length} στοιχείων.`);
}

/* ---------- αναζήτηση σε όλα τα σημειωματάρια ---------- */
export function searchAll(q) {
  const nq = norm(q.trim()); if (!nq) { S.search = null; renderPages(); return 0; }
  const results = [];
  for (const e of S.books) for (const s of e.nb.sections) for (const p of s.pages) {
    const title = pageTitle(p); const text = pageText(p); const nt = norm(text); const inTitle = norm(title).includes(nq); const at = nt.indexOf(nq);
    if (!inTitle && at < 0) continue;
    const snip = at >= 0 ? text.slice(Math.max(0, at - 30), at + nq.length + 50).replace(/\s+/g, ' ') : '';
    results.push({ book: e, sec: s, page: p, title, snip, score: (inTitle ? 2 : 0) + (at >= 0 ? 1 : 0) });
  }
  results.sort((a, b) => b.score - a.score || b.page.modified - a.page.modified);
  S.search = { q, results }; renderPages(); return results.length;
}
function renderResults(el) {
  const { q, results } = S.search;
  $('#pagesTitle').textContent = `Αποτελέσματα (${results.length})`;
  const hl = (t) => { const nt = norm(t); const nq = norm(q.trim()); const i = nt.indexOf(nq); return i < 0 ? esc(t) : `${esc(t.slice(0, i))}<mark>${esc(t.slice(i, i + nq.length))}</mark>${esc(t.slice(i + nq.length))}`; };
  if (!results.length) { el.innerHTML = '<div class="empty">Δεν βρέθηκαν αποτελέσματα.</div>'; return; }
  for (const r of results) {
    const d = document.createElement('div'); d.className = 'item pg res' + (r.page === S.page ? ' on' : ''); d.dataset.id = r.page.id;
    d.innerHTML = `<b>${hl(r.title)}</b><small class="where"><span class="sw-l" style="background:${esc(r.sec.color)}"></span>${esc(r.book.nb.name)} › ${esc(r.sec.name)}</small>${r.snip ? `<small>…${hl(r.snip)}…</small>` : ''}`;
    el.appendChild(d);
  }
}
function openResult(id) {
  const r = S.search.results.find((x) => x.page.id === id); if (!r) return;
  if (r.book !== S.book) { S.book = r.book; renderNav(); emit('title'); }
  openPage(r.page); emit('searchOpen', S.search.q);
}
export function closeSearch() { if (!S.search) return; S.search = null; renderPages(); }
