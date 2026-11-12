// Εντολές της κορδέλας: μορφοποίηση κειμένου, στυλ, ετικέτες, πίνακες, εικόνες, σύνδεσμοι, χρονικές σημάνσεις,
// πένες, εμφάνιση σελίδας, πρόχειρο, εύρεση, σύνοψη ετικετών, πρόσφατες αλλαγές, πρότυπα σελίδας.
import { S, $, $$, on, emit, commands, toast, esc } from './state.js';
import { TAGS, PAGE_COLORS, RULES, pageTitle, htmlText, newBlock } from '../core/model.js';
import { sanitize } from '../core/sanitize.js';
import { registerMenu, showMenu } from './menus.js';
import { dialog } from './dialogs.js';
import { icons } from './icons.js';
import { activeBody, lastActiveBody, addBlock, freeSpot, deleteBlock, touch, renderPage, pushUndo, setTool, findInPage, findStep, clearFind, findState, applyZoom, drawInk } from './page.js';
import { openPage, addPage, deletePages, selectedPages } from './nav.js';

const FONTS = ['Calibri', 'Segoe UI', 'Arial', 'Cambria', 'Times New Roman', 'Georgia', 'Verdana', 'Tahoma', 'Consolas', 'Courier New'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
const STD = ['#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0', '#000000', '#595959', '#7f7f7f', '#bfbfbf', '#ffffff'];
const HL = ['#ffff00', '#00ff00', '#00ffff', '#ff00ff', '#ffc000', '#ff7f7f', '#bdd7ee', '#d9d9d9'];

/* ---------- βοηθητικά ---------- */
/** Επιστρέφει το πλαίσιο με την επιλογή· αν η εστίαση έφυγε (π.χ. σε λίστα της κορδέλας), την επαναφέρει. */
let savedRange = null;
document.addEventListener('selectionchange', () => { const b = activeBody(); const s = getSelection(); if (b && s.rangeCount) savedRange = s.getRangeAt(0).cloneRange(); });
function body({ restore = true } = {}) {
  let b = activeBody(); if (b) return b;
  b = lastActiveBody(); if (!b || !restore) return null;
  b.focus(); if (savedRange && b.contains(savedRange.startContainer)) { const s = getSelection(); s.removeAllRanges(); s.addRange(savedRange); }
  return b;
}
const commit = (b) => b?.dispatchEvent(new Event('input', { bubbles: true }));
function exec(cmd, val = null, css = true) {
  const b = body(); if (!b) { toast('Κάντε κλικ μέσα σε ένα πλαίσιο σημειώσεων πρώτα.'); return null; }
  document.execCommand('styleWithCSS', false, css); document.execCommand(cmd, false, val); commit(b); emit('selection'); return b;
}
/** Οι παράγραφοι (μπλοκ στοιχεία) που καλύπτει η επιλογή μέσα στο πλαίσιο. */
function paragraphs(b) {
  const s = getSelection(); if (!s.rangeCount) return [];
  const r = s.getRangeAt(0); const blocks = $$('p, li, h1, h2, h3, blockquote, pre, div', b).filter((el) => !el.querySelector('p, li, h1, h2, h3, blockquote, pre, div, table') && r.intersectsNode(el));
  if (blocks.length) return blocks;
  let n = r.startContainer; n = n.nodeType === 1 ? n : n.parentElement; const p = n.closest('p, li, h1, h2, h3, blockquote, pre, div'); return p && b.contains(p) && p !== b ? [p] : [];
}
const fmtDate = (d = new Date()) => d.toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' });
const fmtTime = (d = new Date()) => d.toLocaleTimeString('el-GR', { hour: '2-digit', minute: '2-digit' });
function insertHtml(html) {
  const b = body(); if (b) { document.execCommand('insertHTML', false, sanitize(html)); commit(b); return; }
  const p = freeSpot(); addBlock(p.x, p.y, html, { focus: false });
}
function insertText(t) { const b = body(); if (b) { document.execCommand('insertText', false, t); commit(b); return; } const p = freeSpot(); addBlock(p.x, p.y, `<p>${esc(t)}</p>`, { focus: false }); }

/* ---------- κείμενο ---------- */
Object.assign(commands, {
  bold: () => exec('bold'), italic: () => exec('italic'), underline: () => exec('underline'), strike: () => exec('strikeThrough'),
  subscript: () => exec('subscript', null, false), superscript: () => exec('superscript', null, false),
  bullets: () => exec('insertUnorderedList'), numbering: () => exec('insertOrderedList'),
  indent: () => exec('indent'), outdent: () => exec('outdent'),
  alignLeft: () => exec('justifyLeft'), alignCenter: () => exec('justifyCenter'), alignRight: () => exec('justifyRight'),
  clearFormat: () => { const b = exec('removeFormat'); if (b) { for (const p of paragraphs(b)) if (/^H\d|BLOCKQUOTE|PRE$/.test(p.tagName)) document.execCommand('formatBlock', false, 'p'); commit(b); } },
  highlightLast: () => exec('hiliteColor', S.hlColor || '#ffff00'), fontColorLast: () => exec('foreColor', S.fcColor || '#c00000'),
  selectAll: () => { const b = activeBody(); if (b) { const r = document.createRange(); r.selectNodeContents(b); const s = getSelection(); s.removeAllRanges(); s.addRange(r); } else { $('#pages').focus(); S.pageSel = (S.sec?.pages || []).map((p) => p.id); emit('pagesSel'); } },
  copy: () => document.execCommand('copy'), cut: () => { document.execCommand('cut'); commit(activeBody()); },
  paste: async () => {
    try {
      const items = await navigator.clipboard.read();
      for (const it of items) {
        const img = it.types.find((t) => t.startsWith('image/')); if (img) { await insertImageBlob(await it.getType(img)); return; }
        if (it.types.includes('text/html')) { insertHtml(await (await it.getType('text/html')).text()); return; }
        if (it.types.includes('text/plain')) { insertPlain(await (await it.getType('text/plain')).text()); return; }
      }
    } catch { toast('Για επικόλληση πατήστε Ctrl+V.'); }
  },
  deleteAny: () => {
    const b = activeBody(); const s = getSelection();
    if (b && s.rangeCount && !s.isCollapsed) { document.execCommand('delete'); commit(b); return; }
    if (b) { deleteBlock(b); return; }
    if (S.page) deletePages(selectedPages());
  },
});
function insertPlain(t) { const html = t.replace(/\r\n?/g, '\n').split('\n').map((l) => `<p>${esc(l) || '<br>'}</p>`).join(''); insertHtml(html); }
function setFontSize(pt) {
  const b = body(); if (!b) return;
  document.execCommand('styleWithCSS', false, false); document.execCommand('fontSize', false, '7');
  for (const f of $$('font[size="7"]', b)) { const sp = document.createElement('span'); sp.style.fontSize = pt + 'pt'; sp.append(...f.childNodes); f.replaceWith(sp); }
  commit(b);
}

/* ---------- στυλ και ετικέτες ---------- */
const STYLES = [['h1', 'Επικεφαλίδα 1', 'Ctrl+Alt+1'], ['h2', 'Επικεφαλίδα 2', 'Ctrl+Alt+2'], ['h3', 'Επικεφαλίδα 3', 'Ctrl+Alt+3'], ['p', 'Κανονικό', 'Ctrl+Shift+N'], ['blockquote', 'Παράθεση', ''], ['pre', 'Κώδικας', '']];
commands.setStyle = (tag) => exec('formatBlock', tag);
export function toggleTag(id) {
  const b = body(); if (!b) { toast('Κάντε κλικ μέσα σε ένα πλαίσιο σημειώσεων πρώτα.'); return; }
  let ps = paragraphs(b);
  if (!ps.length) { document.execCommand('formatBlock', false, 'p'); ps = paragraphs(b); }
  const all = ps.every((p) => p.classList.contains('tag-' + id));
  for (const p of ps) { for (const c of [...p.classList]) if (c.startsWith('tag-') || c === 'done') p.classList.remove(c); if (!all && id) p.classList.add('tag-' + id); if (!p.classList.length) p.removeAttribute('class'); }
  commit(b);
}
commands.todoTag = () => toggleTag('todo'); commands.removeTags = () => toggleTag(null);
function renderGalleries() {
  const sg = $('#styleGallery'); sg.innerHTML = STYLES.map(([t, l, k]) => `<button class="gal-item st-${t}" data-style="${t}" title="${l}${k ? ` (${k})` : ''}">${l}</button>`).join('');
  sg.onclick = (e) => { const b = e.target.closest('[data-style]'); if (b) commands.setStyle(b.dataset.style); };
  const tg = $('#tagGallery'); tg.innerHTML = TAGS.slice(0, 6).map((t) => `<button class="gal-item tagbtn" data-tag="${t.id}" title="${t.label} (Ctrl+${t.key})"><span class="tag-ic tag-${t.id}"></span>${t.label}</button>`).join('');
  tg.onclick = (e) => { const b = e.target.closest('[data-tag]'); if (b) toggleTag(b.dataset.tag); };
}
commands.findTags = () => {
  const groups = new Map(TAGS.map((t) => [t.id, []]));
  for (const e of S.books) for (const s of e.nb.sections) for (const p of s.pages) for (const bl of p.blocks) {
    if (!bl.html.includes('tag-')) continue;
    const d = new DOMParser().parseFromString(sanitize(bl.html), 'text/html');
    for (const el of d.querySelectorAll('[class*="tag-"]')) { const id = [...el.classList].find((c) => c.startsWith('tag-'))?.slice(4); if (groups.has(id)) groups.get(id).push({ e, s, p, text: el.textContent.trim(), done: el.classList.contains('done') }); }
  }
  const any = [...groups.values()].some((g) => g.length);
  const body = any ? TAGS.filter((t) => groups.get(t.id).length).map((t) => `<h4 class="tg-h"><span class="tag-ic tag-${t.id}"></span>${t.label} <small>(${groups.get(t.id).length})</small></h4><ul class="tg-list">${groups.get(t.id).map((x, i) => `<li data-g="${t.id}" data-i="${i}" class="${x.done ? 'done' : ''}">${esc(x.text || '(κενό)')}<small>${esc(x.e.nb.name)} › ${esc(x.s.name)} › ${esc(pageTitle(x.p))}</small></li>`).join('')}</ul>`).join('') : '<p>Δεν υπάρχουν ετικέτες στα σημειωματάρια.</p>';
  dialog({ title: 'Σύνοψη ετικετών', body: `<div class="tg-sum">${body}</div>`, ok: null, cancel: 'Κλείσιμο', width: '620px', onOpen: (d, close) => {
    d.querySelectorAll('li[data-g]').forEach((li) => { li.onclick = () => { const x = groups.get(li.dataset.g)[+li.dataset.i]; close(null); if (x.e !== S.book) commands.switchBook(x.e); openPage(x.p); }; });
  } });
};

/* ---------- εισαγωγή ---------- */
function tableHtml(r, c) { const row = `<tr>${'<td><br></td>'.repeat(c)}</tr>`; return `<table class="ot"><tbody>${row.repeat(r)}</tbody></table><p><br></p>`; }
commands.insertTable = (r = 3, c = 3) => insertHtml(tableHtml(r, c));
commands.insertDate = () => insertText(fmtDate()); commands.insertTime = () => insertText(fmtTime()); commands.insertDateTime = () => insertText(`${fmtDate()} ${fmtTime()}`);
commands.insertRule = () => insertHtml('<hr><p><br></p>');
commands.insertSpace = () => { const p = freeSpot(); addBlock(p.x, p.y); };
commands.insertImage = () => $('#imgInput').click();
$('#imgInput').addEventListener('change', async (e) => { for (const f of e.target.files) await insertImageBlob(f); e.target.value = ''; });
/** Εικόνα από αρχείο/πρόχειρο: σμίκρυνση πολύ μεγάλων εικόνων ώστε το σημειωματάριο να μένει ελαφρύ. */
export async function insertImageBlob(blob, at) {
  if (!S.page) return;
  const url = await new Promise((res) => { const r = new FileReader(); r.onload = () => res(r.result); r.readAsDataURL(blob); });
  const img = await new Promise((res) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => res(null); i.src = url; });
  if (!img) { toast('Η εικόνα δεν μπορεί να διαβαστεί.'); return; }
  let src = url; const MAX = 1600;
  if (img.naturalWidth > MAX || blob.size > 1.5e6) {
    const k = Math.min(1, MAX / img.naturalWidth); const cv = document.createElement('canvas'); cv.width = Math.round(img.naturalWidth * k); cv.height = Math.round(img.naturalHeight * k);
    cv.getContext('2d').drawImage(img, 0, 0, cv.width, cv.height); src = cv.toDataURL(blob.type === 'image/png' ? 'image/png' : 'image/jpeg', 0.88);
  }
  const w = Math.min(img.naturalWidth, 640);
  const html = `<img src="${src}" width="${w}" alt="">`;
  const b = activeBody();
  if (b && !at) { document.execCommand('insertHTML', false, html); commit(b); return; }
  const p = at || freeSpot(); addBlock(p.x, p.y, `<p>${html}</p>`, { focus: false, w: Math.max(w + 24, 200) });
}
commands.insertLink = async () => {
  const b = body(); if (!b) { toast('Κάντε κλικ μέσα σε ένα πλαίσιο σημειώσεων πρώτα.'); return; }
  const s = getSelection(); const range = s.rangeCount ? s.getRangeAt(0).cloneRange() : null; const text = s.toString();
  const a = s.anchorNode?.parentElement?.closest('a');
  const r = await dialog({ title: 'Σύνδεσμος', body: `<label class="fld">Κείμενο<input name="t" value="${esc(text || a?.textContent || '')}" class="sel" style="width:380px;height:30px"></label><label class="fld">Διεύθυνση<input name="u" value="${esc(a?.getAttribute('href') || 'https://')}" class="sel" style="width:380px;height:30px"></label>` });
  if (!r) return; let u = r.u.trim(); if (!/^(https?:|mailto:)/i.test(u)) u = /@/.test(u) && !/\//.test(u) ? 'mailto:' + u : 'https://' + u.replace(/^\/+/, '');
  b.focus(); if (range) { s.removeAllRanges(); s.addRange(range); }
  if (a) { a.setAttribute('href', u); if (r.t) a.textContent = r.t; commit(b); return; }
  document.execCommand('insertHTML', false, `<a href="${esc(u)}">${esc(r.t || u)}</a>`); commit(b);
};
commands.openUrl = async (u) => { if (!/^(https?:|mailto:)/i.test(u)) return; if (window.__TAURI_INTERNALS__) { const { openUrl } = await import('@tauri-apps/plugin-opener'); openUrl(u); } else window.open(u, '_blank', 'noopener'); };
const SYMBOLS = '€ £ $ © ® ™ ° ± × ÷ ≠ ≈ ≤ ≥ ∞ √ ∑ → ← ↑ ↓ ⇒ ✓ ✗ • … § ¶ α β γ δ ε λ μ π σ Σ Ω Δ ½ ¼ ¾ ² ³ ★ ☆ ♥ ☺'.split(' ');

/* ---------- πίνακες ---------- */
function cellCtx() { const b = body({ restore: false }) || lastActiveBody(); const n = getSelection().anchorNode; const td = (n?.nodeType === 1 ? n : n?.parentElement)?.closest('td, th'); if (!td || !b?.contains(td)) return null; const tr = td.parentElement; const table = td.closest('table'); return { b, td, tr, table, ci: [...tr.children].indexOf(td), rows: [...table.rows] }; }
function caretIn(el) { const r = document.createRange(); r.selectNodeContents(el); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
const newCell = (tag = 'td') => { const c = document.createElement(tag); c.innerHTML = '<br>'; return c; };
Object.assign(commands, {
  rowAbove: () => { const c = cellCtx(); if (!c) return; const r = c.tr.cloneNode(false); for (let i = 0; i < c.tr.children.length; i++) r.appendChild(newCell()); c.tr.before(r); commit(c.b); },
  rowBelow: () => { const c = cellCtx(); if (!c) return; const r = c.tr.cloneNode(false); for (let i = 0; i < c.tr.children.length; i++) r.appendChild(newCell()); c.tr.after(r); commit(c.b); },
  colLeft: () => { const c = cellCtx(); if (!c) return; for (const r of c.rows) r.children[c.ci]?.before(newCell(r.children[c.ci].tagName.toLowerCase())); commit(c.b); },
  colRight: () => { const c = cellCtx(); if (!c) return; for (const r of c.rows) r.children[c.ci]?.after(newCell(r.children[c.ci].tagName.toLowerCase())); commit(c.b); },
  deleteRow: () => { const c = cellCtx(); if (!c) return; if (c.rows.length === 1) return commands.deleteTable(); const next = c.tr.nextElementSibling || c.tr.previousElementSibling; c.tr.remove(); caretIn(next.children[Math.min(c.ci, next.children.length - 1)]); commit(c.b); },
  deleteCol: () => { const c = cellCtx(); if (!c) return; if (c.tr.children.length === 1) return commands.deleteTable(); for (const r of c.rows) r.children[c.ci]?.remove(); caretIn(c.tr.children[Math.min(c.ci, c.tr.children.length - 1)]); commit(c.b); },
  deleteTable: () => { const c = cellCtx(); if (!c) return; const p = document.createElement('p'); p.innerHTML = '<br>'; c.table.replaceWith(p); caretIn(p); commit(c.b); emit('selection'); },
  toggleHeader: () => { const c = cellCtx(); if (!c) return; const first = c.rows[0]; const toTh = first.children[0].tagName === 'TD'; for (const cell of [...first.children]) { const n = document.createElement(toTh ? 'th' : 'td'); n.append(...cell.childNodes); if (!n.childNodes.length) n.innerHTML = '<br>'; cell.replaceWith(n); } commit(c.b); },
  nextCell: (back) => {
    const c = cellCtx(); if (!c) return; const cells = [...c.table.querySelectorAll('td, th')]; let i = cells.indexOf(c.td) + (back ? -1 : 1);
    if (i >= cells.length) { commands.rowBelow(); const rows = [...c.table.rows]; caretIn(rows[rows.indexOf(c.tr) + 1].children[0]); commit(c.b); return; }
    if (i < 0) i = 0; const r = document.createRange(); r.selectNodeContents(cells[i]); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  },
});
on('selection', () => { const inTable = !!cellCtx(); const t = $('[data-tab="table"]'); if (t.hidden === inTable) { t.hidden = !inTable; if (!inTable && t.classList.contains('active')) commands.selectTab('home'); } });

/* ---------- σχεδίαση ---------- */
const PENS = [['pen', '#1f1f1f', 'Μαύρη πένα'], ['pen', '#1f5aa6', 'Μπλε πένα'], ['pen', '#c00000', 'Κόκκινη πένα'], ['hl', '#ffe14d', 'Κίτρινος μαρκαδόρος'], ['hl', '#7ee08a', 'Πράσινος μαρκαδόρος']];
function renderPens() {
  $('#pens').innerHTML = PENS.map(([t, c, l], i) => `<button class="pen-btn" data-pen="${i}" title="${l}"><svg viewBox="0 0 24 40"><path d="M7 38 V14 L12 3 L17 14 V38 Z" fill="${t === 'hl' ? c : '#ddd'}" stroke="#666" stroke-width="1"/><path d="M7 14 L12 3 L17 14 Z" fill="${c}"/>${t === 'pen' ? `<rect x="7" y="22" width="10" height="5" fill="${c}"/>` : ''}</svg></button>`).join('');
  $('#pens').onclick = (e) => { const b = e.target.closest('[data-pen]'); if (!b) return; const [t, c] = PENS[+b.dataset.pen]; S[t].color = c; setTool(t); };
}
on('tool', () => {
  $$('[data-tool]').forEach((b) => b.classList.toggle('on', b.dataset.tool === S.tool));
  $$('.pen-btn').forEach((b) => { const [t, c] = PENS[+b.dataset.pen]; b.classList.toggle('on', S.tool === t && S[t].color === c); });
});
document.addEventListener('click', (e) => { const t = e.target.closest('[data-tool]'); if (t) setTool(t.dataset.tool); });
commands.clearInk = () => { if (!S.page?.ink.length) return; pushUndo('Καθαρισμός μελανιού'); S.page.ink = []; drawInk(); touch(); };

/* ---------- προβολή ---------- */
commands.zoomIn = () => setZoom(S.zoom * 1.15); commands.zoomOut = () => setZoom(S.zoom / 1.15); commands.zoom100 = () => setZoom(1);
function setZoom(z) { S.zoom = Math.max(0.5, Math.min(3, Math.round(z * 100) / 100)); applyZoom(); toast(`Ζουμ ${Math.round(S.zoom * 100)}%`, 900); }
commands.hideTitle = () => { if (!S.page) return; S.page.hideTitle = !S.page.hideTitle; renderPage(); touch(); };
function setPage(k, v) { if (!S.page) return; S.page[k] = v; renderPage(); touch(); }

/* ---------- πινέλο μορφοποίησης ---------- */
commands.formatPainter = () => {
  const b = activeBody(); const s = getSelection(); if (!b || !s.rangeCount) { toast('Επιλέξτε πρώτα κείμενο με τη μορφοποίηση που θέλετε.'); return; }
  let n = s.anchorNode; n = n.nodeType === 1 ? n : n.parentElement; const cs = getComputedStyle(n);
  S.painter = { bold: +cs.fontWeight >= 600, italic: cs.fontStyle === 'italic', underline: cs.textDecorationLine.includes('underline'), color: cs.color, font: cs.fontFamily.split(',')[0].replace(/["']/g, ''), size: parseFloat(cs.fontSize) * 0.75 };
  $$('[data-cmd="formatPainter"]').forEach((x) => x.classList.add('on')); document.body.classList.add('painting');
};
document.addEventListener('mouseup', () => {
  const p = S.painter; if (!p) return; const b = activeBody(); const s = getSelection(); if (!b || s.isCollapsed) return;
  S.painter = null; $$('[data-cmd="formatPainter"]').forEach((x) => x.classList.remove('on')); document.body.classList.remove('painting');
  document.execCommand('styleWithCSS', false, true); document.execCommand('removeFormat');
  if (p.bold) document.execCommand('bold'); if (p.italic) document.execCommand('italic'); if (p.underline) document.execCommand('underline');
  document.execCommand('foreColor', false, p.color); document.execCommand('fontName', false, p.font); setFontSize(Math.round(p.size * 2) / 2); commit(b);
});

/* ---------- εύρεση στη σελίδα ---------- */
commands.findInPage = () => { const f = $('#findbar'); f.hidden = false; const i = $('#findInput'); const sel = getSelection().toString(); if (sel && sel.length < 80) i.value = sel; i.focus(); i.select(); runFind(); };
function runFind() { const n = findInPage($('#findInput').value); const st = findState(); $('#findCount').textContent = $('#findInput').value ? (n ? `${st.cur || 0} από ${n}` : 'Κανένα αποτέλεσμα') : ''; }
commands.findNext = () => { const c = findStep(1); $('#findCount').textContent = `${c} από ${findState().n}`; };
commands.findPrev = () => { const c = findStep(-1); $('#findCount').textContent = `${c} από ${findState().n}`; };
commands.closeFind = () => { $('#findbar').hidden = true; clearFind(); };
$('#findInput').addEventListener('input', runFind);
$('#findInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); if (e.shiftKey) commands.findPrev(); else commands.findNext(); } if (e.key === 'Escape') { e.preventDefault(); commands.closeFind(); } });
on('page', () => { if (!$('#findbar').hidden) setTimeout(runFind, 0); });
on('searchOpen', (q) => { $('#findbar').hidden = false; $('#findInput').value = q; setTimeout(() => { runFind(); commands.findNext(); }, 0); });

/* ---------- ιστορικό ---------- */
commands.recentEdits = () => {
  const all = S.books.flatMap((e) => e.nb.sections.flatMap((s) => s.pages.map((p) => ({ e, s, p })))).sort((a, b) => b.p.modified - a.p.modified).slice(0, 40);
  const day = (t) => { const d = new Date(t); const today = new Date(); const diff = Math.floor((new Date(today.toDateString()) - new Date(d.toDateString())) / 86400000); return diff === 0 ? 'Σήμερα' : diff === 1 ? 'Χθες' : diff < 7 ? 'Τελευταίες 7 ημέρες' : 'Παλαιότερα'; };
  let last = ''; const rows = all.map((x, i) => { const h = day(x.p.modified); const head = h !== last ? `<h4 class="tg-h">${h}</h4>` : ''; last = h; return `${head}<div class="rc-row" data-i="${i}"><span class="sw-l" style="background:${esc(x.s.color)}"></span><b>${esc(pageTitle(x.p))}</b><small>${esc(x.e.nb.name)} › ${esc(x.s.name)} · ${new Date(x.p.modified).toLocaleString('el-GR', { dateStyle: 'short', timeStyle: 'short' })}</small></div>`; }).join('');
  dialog({ title: 'Πρόσφατες αλλαγές', body: `<div class="tg-sum">${rows || '<p>Καμία σελίδα.</p>'}</div>`, ok: null, cancel: 'Κλείσιμο', width: '620px', onOpen: (d, close) => {
    d.querySelectorAll('[data-i]').forEach((el) => { el.onclick = () => { const x = all[+el.dataset.i]; close(null); if (x.e !== S.book) commands.switchBook(x.e); openPage(x.p); }; });
  } });
};

/* ---------- πρότυπα σελίδας ---------- */
const todo = (t) => `<p class="tag-todo">${t}</p>`;
const TEMPLATES = [
  { name: 'Σημειώσεις σύσκεψης', icon: 'users', title: () => `Σύσκεψη ${fmtDate()}`, blocks: () => [[40, 12, `<h2>Στοιχεία</h2><p><b>Ημερομηνία:</b> ${fmtDate()} ${fmtTime()}</p><p><b>Τοποθεσία:</b> </p><h2>Συμμετέχοντες</h2><ul><li><br></li></ul><h2>Θέματα</h2><ol><li><br></li></ol><h2>Αποφάσεις</h2><ul><li><br></li></ul><h2>Ενέργειες</h2>${todo('<br>')}${todo('<br>')}`, 620]] },
  { name: 'Λίστα εργασιών', icon: 'list-checks', title: () => 'Εργασίες', blocks: () => [[40, 12, `<h2>Σήμερα</h2>${todo('<br>')}${todo('<br>')}${todo('<br>')}<h2>Αυτή την εβδομάδα</h2>${todo('<br>')}${todo('<br>')}<h2>Κάποια στιγμή</h2>${todo('<br>')}`, 520]] },
  { name: 'Ημερολόγιο', icon: 'notebook-pen', title: () => fmtDate(), blocks: () => [[40, 12, '<h3>Τι έγινε σήμερα</h3><p><br></p><h3>Για τι είμαι ευγνώμων</h3><ul><li><br></li></ul><h3>Αύριο</h3><p><br></p>', 620]] },
  { name: 'Σημειώσεις μαθήματος (Cornell)', icon: 'graduation-cap', title: () => 'Μάθημα', blocks: () => [[40, 12, '<h3>Ερωτήσεις / λέξεις-κλειδιά</h3><p><br></p>', 220], [290, 12, '<h3>Σημειώσεις</h3><p><br></p>', 520], [40, 420, '<h3>Περίληψη</h3><p><br></p>', 770]] },
  { name: 'Σχέδιο έργου', icon: 'kanban', title: () => 'Έργο', blocks: () => [[40, 12, `<h2>Στόχος</h2><p><br></p><h2>Ορόσημα</h2><table class="ot"><tbody><tr><th>Ορόσημο</th><th>Υπεύθυνος</th><th>Προθεσμία</th><th>Κατάσταση</th></tr><tr><td><br></td><td><br></td><td><br></td><td><br></td></tr><tr><td><br></td><td><br></td><td><br></td><td><br></td></tr></tbody></table><h2>Κίνδυνοι</h2><ul><li><br></li></ul>`, 680]] },
];
function useTemplate(t) {
  const blocks = t.blocks().map(([x, y, html, w]) => newBlock(x, y, html, w));
  addPage({ title: t.title(), blocks });
}

/* ---------- μενού ---------- */
registerMenu('highlightMenu', () => [{ header: 'Χρώμα επισήμανσης' }, { el: () => swatches(HL, (c) => { S.hlColor = c; $('#hlBar').style.background = c; exec('hiliteColor', c); }) }, { label: 'Χωρίς χρώμα', fn: () => exec('hiliteColor', 'transparent') }]);
registerMenu('fontColorMenu', () => [{ header: 'Χρώμα γραμματοσειράς' }, { el: () => swatches(STD, (c) => { S.fcColor = c; $('#fcBar').style.background = c; exec('foreColor', c); }) }, { label: 'Αυτόματο', fn: () => exec('foreColor', getComputedStyle(document.body).color) }]);
registerMenu('tableMenu', () => [{ header: 'Εισαγωγή πίνακα' }, { el: tableGrid }, '-', { label: 'Εισαγωγή πίνακα…', icon: 'table', fn: async () => { const r = await dialog({ title: 'Εισαγωγή πίνακα', body: '<label class="fld">Στήλες<input name="c" type="number" min="1" max="20" value="3" class="sel" style="width:90px;height:30px"></label><label class="fld">Γραμμές<input name="r" type="number" min="1" max="200" value="3" class="sel" style="width:90px;height:30px"></label>' }); if (r) commands.insertTable(Math.max(1, Math.min(200, +r.r || 3)), Math.max(1, Math.min(20, +r.c || 3))); } }]);
registerMenu('symbolMenu', () => [{ el: () => { const g = document.createElement('div'); g.className = 'sym-grid'; for (const s of SYMBOLS) { const b = document.createElement('button'); b.textContent = s; b.onmousedown = (e) => { e.preventDefault(); document.querySelector('.menu')?.remove(); insertText(s); }; g.appendChild(b); } return g; } }]);
registerMenu('tagsMenu', () => [{ header: 'Ετικέτες' }, ...TAGS.map((t) => ({ label: t.label, kbd: `Ctrl+${t.key}`, swatch: `<span class="tag-ic tag-${t.id}"></span>`, fn: () => toggleTag(t.id) })), '-', { label: 'Κατάργηση ετικέτας', icon: 'tag', kbd: 'Ctrl+0', fn: () => toggleTag(null) }]);
registerMenu('templateMenu', () => [{ header: 'Νέα σελίδα από πρότυπο' }, ...TEMPLATES.map((t) => ({ label: t.name, icon: t.icon, fn: () => useTemplate(t) }))]);
registerMenu('penColorMenu', () => { const t = S.tool === 'hl' ? 'hl' : 'pen'; return [{ header: t === 'hl' ? 'Χρώμα μαρκαδόρου' : 'Χρώμα πένας' }, { el: () => swatches(t === 'hl' ? HL : STD, (c) => { S[t].color = c; setTool(t); }) }]; });
registerMenu('penSizeMenu', () => { const t = S.tool === 'hl' ? 'hl' : 'pen'; const list = t === 'hl' ? [8, 14, 20, 28] : [1, 2, 3, 5, 8]; return [{ header: 'Πάχος' }, ...list.map((n) => ({ label: `${n} pt`, checked: S[t].size === n, html: `<span class="sz-l" style="height:${Math.min(n, 14)}px"></span>${n} pt`, fn: () => { S[t].size = n; setTool(t); } }))]; });
registerMenu('pageColorMenu', () => PAGE_COLORS.map(([c, l]) => ({ label: l, checked: (S.page?.bg || null) === c, html: `<span class="sw-l" style="background:${c || 'transparent'};border:1px solid var(--border-2)"></span>${l}`, fn: () => setPage('bg', c) })));
registerMenu('rulesMenu', () => RULES.map(([v, l]) => ({ label: l, checked: (S.page?.rules || 'none') === v, fn: () => setPage('rules', v) })));
registerMenu('cellShadeMenu', () => [{ el: () => swatches(['#f2f2f2', '#d9d9d9', '#fff2cc', '#e2efda', '#ddebf7', '#fce4d6', '#ede2f6', '#ffffff'], (c) => { const x = cellCtx(); if (x) { x.td.style.backgroundColor = c; commit(x.b); } }) }]);
function swatches(list, pick) {
  const g = document.createElement('div'); g.className = 'palette';
  for (const c of list) { const s = document.createElement('span'); s.style.background = c; s.title = c; s.onmousedown = (e) => { e.preventDefault(); document.querySelectorAll('.menu').forEach((m) => m.remove()); pick(c); }; g.appendChild(s); }
  return g;
}
function tableGrid() {
  const box = document.createElement('div'); box.className = 'tgrid'; const lab = document.createElement('div'); lab.className = 'menu-h'; lab.textContent = 'Πίνακας';
  const g = document.createElement('div'); g.className = 'tgrid-cells';
  for (let r = 1; r <= 8; r++) for (let c = 1; c <= 10; c++) { const s = document.createElement('span'); s.dataset.r = r; s.dataset.c = c; g.appendChild(s); }
  g.onmouseover = (e) => { const t = e.target.dataset; if (!t.r) return; lab.textContent = `Πίνακας ${t.c}×${t.r}`; for (const s of g.children) s.classList.toggle('on', +s.dataset.r <= +t.r && +s.dataset.c <= +t.c); };
  g.onmousedown = (e) => { const t = e.target.dataset; if (!t.r) return; e.preventDefault(); document.querySelectorAll('.menu').forEach((m) => m.remove()); commands.insertTable(+t.r, +t.c); };
  box.append(lab, g); return box;
}

/* ---------- επικόλληση, μεταφορά εικόνων ---------- */
document.addEventListener('paste', async (e) => {
  if (e.target.closest?.('input, textarea, #pageTitle')) return;
  const dt = e.clipboardData; if (!dt || !S.page) return;
  const img = [...dt.items].find((i) => i.type.startsWith('image/'));
  if (img) { e.preventDefault(); await insertImageBlob(img.getAsFile()); return; }
  const html = dt.getData('text/html'); const text = dt.getData('text/plain');
  if (!html && !text) return;
  e.preventDefault();
  if (html) insertHtml(html.replace(/<!--[\s\S]*?-->/g, '')); else insertPlain(text);
});
$('#canvas').addEventListener('dragover', (e) => { if ([...(e.dataTransfer?.types || [])].includes('Files')) { e.preventDefault(); e.stopPropagation(); } });
$('#canvas').addEventListener('drop', async (e) => {
  const files = [...(e.dataTransfer?.files || [])].filter((f) => f.type.startsWith('image/')); if (!files.length) return;
  e.preventDefault(); e.stopPropagation(); const r = $('#canvas').getBoundingClientRect(); let y = (e.clientY - r.top) / S.zoom;
  for (const f of files) { await insertImageBlob(f, { x: (e.clientX - r.left) / S.zoom, y }); y += 40; }
});

/* ---------- κορδέλα: λίστες γραμματοσειρών, κατάσταση κουμπιών ---------- */
export function initRibbonInputs() {
  const fn = $('#fontName'); fn.innerHTML = FONTS.map((f) => `<option style="font-family:'${f}'">${f}</option>`).join('');
  const fs = $('#fontSize'); fs.innerHTML = SIZES.map((s) => `<option>${s}</option>`).join(''); fs.value = '11'; fn.value = 'Calibri';
  fn.addEventListener('change', () => exec('fontName', fn.value)); fs.addEventListener('change', () => setFontSize(+fs.value));
  renderGalleries(); renderPens(); icons($('#ribbon'));
}
on('selection', () => {
  const b = activeBody(); if (!b) return; const s = getSelection(); if (!s.rangeCount) return;
  let n = s.anchorNode; n = n.nodeType === 1 ? n : n.parentElement; if (!n || !b.contains(n)) return;
  const cs = getComputedStyle(n); const fam = cs.fontFamily.split(',')[0].replace(/["']/g, '').trim();
  const fn = $('#fontName'); if (document.activeElement !== fn) fn.value = FONTS.includes(fam) ? fam : 'Calibri';
  const fs = $('#fontSize'); if (document.activeElement !== fs) { const pt = Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2; if (![...fs.options].some((o) => +o.value === pt)) fs.add(new Option(pt)); fs.value = pt; }
  const st = (c) => { try { return document.queryCommandState(c); } catch { return false; } };
  for (const [c, q] of [['bold', 'bold'], ['italic', 'italic'], ['underline', 'underline'], ['strike', 'strikeThrough'], ['bullets', 'insertUnorderedList'], ['numbering', 'insertOrderedList'], ['subscript', 'subscript'], ['superscript', 'superscript']]) $$(`[data-cmd="${c}"]`).forEach((x) => x.classList.toggle('on', st(q)));
  const p = n.closest('h1, h2, h3, blockquote, pre, p'); const tag = p && b.contains(p) ? p.tagName.toLowerCase() : 'p';
  $$('#styleGallery [data-style]').forEach((x) => x.classList.toggle('on', x.dataset.style === tag));
  const tg = n.closest('[class*="tag-"]'); const tid = tg && b.contains(tg) ? [...tg.classList].find((c) => c.startsWith('tag-'))?.slice(4) : null;
  $$('#tagGallery [data-tag]').forEach((x) => x.classList.toggle('on', x.dataset.tag === tid));
});
export { showMenu, htmlText };
