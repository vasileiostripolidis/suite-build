// Προβολή (συμπληρώματα): εργαλεία διάρθρωσης (προβιβασμός/υποβιβασμός, μετακίνηση, ανάπτυξη/σύμπτυξη, επίπεδο, πρώτη γραμμή),
// παράθυρο περιήγησης με καρτέλες Επικεφαλίδες/Σελίδες/Αποτελέσματα (σύρσιμο επικεφαλίδων, νέα/διαγραφή/προβιβασμός),
// διαίρεση παραθύρου, προβολή δίπλα-δίπλα με συγχρονισμένη κύλιση, εναλλαγή/τακτοποίηση παραθύρων, συλλαβές στην ανάγνωση.
import { okey, outlineCtx, skey } from '../editor/viewext.js';
import { $, $$, commands, debounce, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, gotoPos, toast, toggleMenu } from '../app/ui.js';
import { icons } from '../core/icons.js';
import { pageDims } from './page.js';
import { pageCount } from './home.js';
import * as P from '../core/platform.js';

/* =================== Διάρθρωση =================== */
function topBlock() { const $p = editor.state.selection.$from; if ($p.depth < 1) return null; return { node: $p.node(1), pos: $p.before(1), index: $p.index(0) }; }
function promote(dir) {
  const b = topBlock(); if (!b) return;
  if (dir === 'body') return editor.chain().focus().setParagraph().run();
  if (b.node.type.name === 'heading') { const l = b.node.attrs.level + (dir > 0 ? 1 : -1); if (l < 1) return; if (l > 6) return editor.chain().focus().setParagraph().run(); return editor.chain().focus().setHeading({ level: l }).run(); }
  if (dir < 0) editor.chain().focus().setHeading({ level: 3 }).run();
}
function moveBlock(dir) {
  const doc = editor.state.doc; const b = topBlock(); if (!b) return;
  // στη διάρθρωση μια επικεφαλίδα μετακινείται μαζί με το περιεχόμενό της
  const end = (i) => { const n = doc.child(i); if (n.type.name !== 'heading' || !document.body.classList.contains('outline-view')) return i; let j = i + 1; while (j < doc.childCount && !(doc.child(j).type.name === 'heading' && doc.child(j).attrs.level <= n.attrs.level)) j++; return j - 1; };
  const i0 = b.index; const i1 = end(i0); const posOf = (i) => { let p = 0; for (let k = 0; k < i; k++) p += doc.child(k).nodeSize; return p; };
  const from = posOf(i0); const to = posOf(i1 + 1); const slice = doc.slice(from, to);
  const isSec = b.node.type.name === 'heading' && document.body.classList.contains('outline-view'); const lvl = b.node.attrs?.level || 9;
  const Sel = editor.state.selection.constructor;
  if (dir < 0) {
    if (i0 === 0) return; let j = i0 - 1;
    if (isSec) while (j > 0 && !(doc.child(j).type.name === 'heading' && doc.child(j).attrs.level <= lvl)) j--;
    const prevStart = posOf(j); const tr = editor.state.tr.delete(from, to).insert(prevStart, slice.content); editor.view.dispatch(tr.setSelection(Sel.near(tr.doc.resolve(prevStart + 1))));
  } else {
    if (i1 >= doc.childCount - 1) return;
    const nextLast = isSec && doc.child(i1 + 1).type.name === 'heading' ? end(i1 + 1) : i1 + 1;
    const nextEnd = posOf(nextLast + 1); const tr = editor.state.tr; tr.insert(nextEnd, slice.content); tr.delete(from, to); const at = nextEnd - (to - from); editor.view.dispatch(tr.setSelection(Sel.near(tr.doc.resolve(Math.min(at + 1, tr.doc.content.size)))));
  }
  editor.commands.focus();
}
function toggleCollapse(expand) {
  const b = topBlock(); if (!b || b.node.type.name !== 'heading') return toast('Τοποθέτησε τον κέρσορα σε επικεφαλίδα.');
  if (expand) outlineCtx.collapsed.delete(b.pos); else outlineCtx.collapsed.add(b.pos);
  refreshOutline();
}
const refreshOutline = () => editor.view.dispatch(editor.state.tr.setMeta(okey, Date.now()).setMeta('addToHistory', false));
function outlineBar() {
  if ($('#outlineBar')) return;
  const bar = document.createElement('div'); bar.id = 'outlineBar'; bar.className = 'outline-bar';
  bar.innerHTML = `<button class="btn sm" data-ol="top" title="Προβιβασμός σε Επικεφαλίδα 1">«</button><button class="btn sm" data-ol="up1" title="Προβιβασμός (Alt+Shift+←)">‹</button><select id="olLevel" title="Επίπεδο"><option value="1">Επίπεδο 1</option><option value="2">Επίπεδο 2</option><option value="3">Επίπεδο 3</option><option value="4">Επίπεδο 4</option><option value="0">Σώμα κειμένου</option></select><button class="btn sm" data-ol="down1" title="Υποβιβασμός (Alt+Shift+→)">›</button><button class="btn sm" data-ol="body" title="Υποβιβασμός σε σώμα κειμένου">»</button>
    <span class="sep"></span><button class="btn sm" data-ol="mup" title="Μετακίνηση επάνω (Alt+Shift+↑)">▲</button><button class="btn sm" data-ol="mdown" title="Μετακίνηση κάτω (Alt+Shift+↓)">▼</button><button class="btn sm" data-ol="exp" title="Ανάπτυξη (Alt+Shift++)">＋</button><button class="btn sm" data-ol="col" title="Σύμπτυξη (Alt+Shift+-)">－</button>
    <span class="sep"></span><label>Εμφάνιση επιπέδου <select id="olShow"><option value="9">Όλα τα επίπεδα</option><option value="1">Επίπεδο 1</option><option value="2">Επίπεδο 2</option><option value="3">Επίπεδο 3</option><option value="4">Επίπεδο 4</option></select></label><label class="tg"><input type="checkbox" id="olFirst"> Μόνο η πρώτη γραμμή</label><label class="tg"><input type="checkbox" id="olFmt" checked> Μορφοποίηση</label><button class="btn sm" data-ol="close" title="Κλείσιμο προβολής διάρθρωσης">✕ Κλείσιμο</button>`;
  $('#canvas').prepend(bar);
  bar.addEventListener('mousedown', (e) => { if (e.target.tagName !== 'SELECT' && e.target.tagName !== 'INPUT') e.preventDefault(); });
  bar.addEventListener('click', (e) => {
    const k = e.target.closest('[data-ol]')?.dataset.ol; if (!k) return;
    if (k === 'top') editor.chain().focus().setHeading({ level: 1 }).run(); if (k === 'up1') promote(-1); if (k === 'down1') promote(1); if (k === 'body') promote('body');
    if (k === 'mup') moveBlock(-1); if (k === 'mdown') moveBlock(1); if (k === 'exp') toggleCollapse(true); if (k === 'col') toggleCollapse(false);
    if (k === 'close') commands.outlineView();
  });
  $('#olLevel').addEventListener('change', (e) => { const l = +e.target.value; if (l) editor.chain().focus().setHeading({ level: l }).run(); else editor.chain().focus().setParagraph().run(); });
  $('#olShow').addEventListener('change', (e) => { outlineCtx.level = +e.target.value; refreshOutline(); });
  $('#olFirst').addEventListener('change', (e) => document.body.classList.toggle('ol-first-line', e.target.checked));
  $('#olFmt').addEventListener('change', (e) => document.body.classList.toggle('ol-plain', !e.target.checked));
  editor.on('selectionUpdate', () => { const b = topBlock(); if (b && $('#olLevel')) $('#olLevel').value = b.node.type.name === 'heading' ? String(Math.min(4, b.node.attrs.level)) : '0'; });
}

/* =================== Παράθυρο περιήγησης =================== */
let navTab = 'heads';
function renderNav2() {
  const pane = $('#navPane'); if (!pane || pane.hidden) return;
  if (!$('#navTabs')) {
    $('#navList').insertAdjacentHTML('beforebegin', '<div class="nav-tabs" id="navTabs"><button data-nt="heads" class="on">Επικεφαλίδες</button><button data-nt="pages">Σελίδες</button><button data-nt="results">Αποτελέσματα</button></div>');
    $('.nav-search')?.insertAdjacentHTML('beforeend', '<button class="btn sm" id="navMore" title="Εύρεση γραφικών, πινάκων, εξισώσεων, σχολίων…">▾</button>');
    $('#navTabs').addEventListener('click', (e) => { const b = e.target.closest('[data-nt]'); if (!b) return; navTab = b.dataset.nt; $$('#navTabs [data-nt]').forEach((x) => x.classList.toggle('on', x === b)); renderNav2(); });
    $('#navMore').addEventListener('click', async () => {
      const r = await dialog('Εύρεση', '<div class="checks2">' + [['image', 'Γραφικά'], ['table', 'Πίνακες'], ['equation', 'Εξισώσεις'], ['footnote', 'Υποσημειώσεις/σημειώσεις τέλους'], ['comment', 'Σχόλια']].map(([k, l], i) => `<label><input type="radio" name="nf" value="${k}" ${i ? '' : 'checked'}> ${l}</label>`).join('') + '</div>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εύρεση', value: 'ok', primary: true }]);
      if (r !== 'ok') return; navTab = 'results'; navFind = document.querySelector('input[name="nf"]:checked').value; $$('#navTabs [data-nt]').forEach((x) => x.classList.toggle('on', x.dataset.nt === 'results')); renderNav2();
    });
    $('#navSearch').addEventListener('input', debounce(() => { navFind = null; if ($('#navSearch').value.trim()) { navTab = 'results'; $$('#navTabs [data-nt]').forEach((x) => x.classList.toggle('on', x.dataset.nt === 'results')); } renderNav2(); }, 300));
  }
  const box = $('#navList');
  if (navTab === 'heads') return renderHeads(box);
  if (navTab === 'pages') return renderPages(box);
  return renderResults(box);
}
let navFind = null;
function renderHeads(box) {
  const items = []; editor.state.doc.forEach((n, pos) => { if (n.type.name === 'heading' && n.textContent.trim()) items.push({ level: n.attrs.level, text: n.textContent, pos }); });
  box.innerHTML = items.length ? items.map((it, i) => `<a class="l${Math.min(it.level, 4)} nav-h" draggable="true" data-i="${i}" data-pos="${it.pos}">${escHtml(it.text)}</a>`).join('') : '<div class="empty">Οι επικεφαλίδες του εγγράφου θα εμφανίζονται εδώ. Χρησιμοποίησε τα στυλ «Επικεφαλίδα 1–3».</div>';
  const cur = editor.state.selection.from; let act = null; for (const it of items) if (it.pos <= cur) act = it.pos;
  box.querySelector(`[data-pos="${act}"]`)?.classList.add('on');
  box.onclick = (e) => { const a = e.target.closest('.nav-h'); if (a) gotoPos(+a.dataset.pos + 1); };
  box.oncontextmenu = async (e) => {
    const a = e.target.closest('.nav-h'); if (!a) return; e.preventDefault(); const pos = +a.dataset.pos;
    editor.commands.setTextSelection(pos + 1);
    const m = $('#ctxMenu') || document.body.appendChild(Object.assign(document.createElement('div'), { id: 'ctxMenu' }));
    m.className = 'ctx-menu'; m.hidden = false; m.style.left = e.clientX + 'px'; m.style.top = e.clientY + 'px';
    m.innerHTML = ['Προβιβασμός|up', 'Υποβιβασμός|down', 'Νέα επικεφαλίδα πριν|before', 'Νέα επικεφαλίδα μετά|after', 'Νέα δευτερεύουσα επικεφαλίδα|sub', 'Διαγραφή|del', 'Επιλογή επικεφαλίδας και περιεχομένου|sel', 'Ανάπτυξη όλων|expall', 'Σύμπτυξη όλων|colall'].map((x) => { const [l, k] = x.split('|'); return `<button class="cx-item" data-nh="${k}">${l}</button>`; }).join('');
    m.onclick = (ev) => {
      const k = ev.target.closest('[data-nh]')?.dataset.nh; m.hidden = true; if (!k) return;
      const n = editor.state.doc.nodeAt(pos); const lvl = n?.attrs.level || 1; const range = sectionRange(pos);
      if (k === 'up') promote(-1); if (k === 'down') promote(1);
      if (k === 'before') editor.chain().focus().insertContentAt(pos, { type: 'heading', attrs: { level: lvl }, content: [{ type: 'text', text: 'Νέα επικεφαλίδα' }] }).run();
      if (k === 'after') editor.chain().focus().insertContentAt(range.to, { type: 'heading', attrs: { level: lvl }, content: [{ type: 'text', text: 'Νέα επικεφαλίδα' }] }).run();
      if (k === 'sub') editor.chain().focus().insertContentAt(pos + n.nodeSize, { type: 'heading', attrs: { level: Math.min(6, lvl + 1) }, content: [{ type: 'text', text: 'Νέα επικεφαλίδα' }] }).run();
      if (k === 'del') editor.chain().focus().deleteRange(range).run();
      if (k === 'sel') editor.chain().focus().setTextSelection(range).run();
      if (k === 'colall' || k === 'expall') { outlineCtx.collapsed.clear(); if (k === 'colall') editor.state.doc.forEach((x, p) => { if (x.type.name === 'heading') outlineCtx.collapsed.add(p); }); refreshOutline(); }
      setTimeout(renderNav2, 100);
    };
    setTimeout(() => document.addEventListener('click', () => { m.hidden = true; }, { once: true }), 0);
  };
  // σύρσιμο επικεφαλίδων: μετακινεί ολόκληρη την ενότητα
  let dragPos = null;
  box.ondragstart = (e) => { const a = e.target.closest('.nav-h'); if (a) { dragPos = +a.dataset.pos; e.dataTransfer.effectAllowed = 'move'; } };
  box.ondragover = (e) => { if (dragPos != null) { e.preventDefault(); $$('#navList .drop').forEach((x) => x.classList.remove('drop')); e.target.closest('.nav-h')?.classList.add('drop'); } };
  box.ondrop = (e) => {
    e.preventDefault(); const a = e.target.closest('.nav-h'); $$('#navList .drop').forEach((x) => x.classList.remove('drop')); if (dragPos == null || !a) return;
    const target = +a.dataset.pos; const src = sectionRange(dragPos); dragPos = null; if (target >= src.from && target < src.to) return;
    const slice = editor.state.doc.slice(src.from, src.to); const tr = editor.state.tr;
    if (target < src.from) { tr.delete(src.from, src.to); tr.insert(target, slice.content); } else { tr.insert(target, slice.content); tr.delete(src.from, src.to); }
    editor.view.dispatch(tr); setTimeout(renderNav2, 50);
  };
}
function sectionRange(pos) {
  const doc = editor.state.doc; const n = doc.nodeAt(pos); let end = pos + n.nodeSize; const lvl = n.attrs.level || 9;
  let p = 0; let after = false; doc.forEach((x, off) => { if (off === pos) { after = true; return; } if (!after || p) return; if (x.type.name === 'heading' && x.attrs.level <= lvl) p = off; });
  end = p || doc.content.size; return { from: pos, to: end };
}
function renderPages(box) {
  const n = pageCount(); const d = pageDims(); const scale = 150 / d.w;
  box.innerHTML = `<div class="nav-pages">${Array.from({ length: n }, (_, i) => `<div class="np" data-pg="${i}" style="height:${Math.round(d.h * scale)}px"><div class="np-in" style="transform:scale(${scale});width:${d.w}px;height:${d.h}px"></div><span>${i + 1}</span></div>`).join('')}</div>`;
  // μικρογραφίες: αντίγραφο της σελίδας με μετατόπιση
  const src = $('#page'); const stride = d.h + 28;
  box.querySelectorAll('.np').forEach((el) => {
    const i = +el.dataset.pg; const io = new IntersectionObserver((ents) => { if (!ents[0].isIntersecting) return; io.disconnect(); const c = src.cloneNode(true); c.removeAttribute('id'); c.querySelectorAll('[id]').forEach((x) => x.removeAttribute('id')); c.querySelectorAll('[contenteditable]').forEach((x) => x.removeAttribute('contenteditable')); c.style.cssText = `position:absolute;left:0;top:${-i * stride}px;pointer-events:none`; el.querySelector('.np-in').appendChild(c); }, { root: box });
    io.observe(el);
    el.onclick = () => { $('#canvas').scrollTop = i * stride * (state.zoom / 100); };
  });
}
function renderResults(box) {
  const q = $('#navSearch').value.trim(); const res = [];
  if (navFind) {
    let k = 0; editor.state.doc.descendants((n, pos) => {
      const t = navFind;
      if ((t === 'image' && n.type.name === 'image') || (t === 'table' && n.type.name === 'table') || (t === 'equation' && n.type.name === 'equation') || (t === 'footnote' && n.type.name === 'footnote')) res.push({ pos, html: `${{ image: 'Γραφικό', table: 'Πίνακας', equation: 'Εξίσωση', footnote: 'Σημείωση' }[t]} ${++k}${n.attrs?.alt ? ': ' + escHtml(n.attrs.alt) : n.attrs?.text ? ': ' + escHtml(n.attrs.text.slice(0, 60)) : ''}` });
      if (t === 'comment' && n.isText) { const m = n.marks.find((x) => x.type.name === 'comment'); if (m && !res.some((r) => r.id === m.attrs.id)) res.push({ pos, id: m.attrs.id, html: `<b>${escHtml(m.attrs.author)}</b>: ${escHtml(m.attrs.text.slice(0, 80))}` }); }
      return true;
    });
  } else if (q) {
    const lq = q.toLocaleLowerCase('el');
    editor.state.doc.descendants((n, pos) => {
      if (!n.isTextblock) return true; const t = n.textContent; const lt = t.toLocaleLowerCase('el'); let i = lt.indexOf(lq);
      while (i >= 0 && res.length < 300) { const a = Math.max(0, i - 40); res.push({ pos: pos + 1 + i, len: q.length, html: `${a ? '…' : ''}${escHtml(t.slice(a, i))}<mark>${escHtml(t.slice(i, i + q.length))}</mark>${escHtml(t.slice(i + q.length, i + q.length + 50))}…` }); i = lt.indexOf(lq, i + 1); }
      return false;
    });
  }
  box.innerHTML = `<div class="nav-count">${q || navFind ? `${res.length} αποτελέσματα` : 'Γράψε στο πλαίσιο αναζήτησης ή πάτα ▾ για γραφικά, πίνακες, σχόλια…'}</div>` + res.map((r, i) => `<div class="nav-res" data-r="${i}">${r.html}</div>`).join('');
  box.onclick = (e) => { const el = e.target.closest('[data-r]'); if (!el) return; const r = res[+el.dataset.r]; $$('#navList .nav-res.on').forEach((x) => x.classList.remove('on')); el.classList.add('on'); if (r.len) editor.chain().focus().setTextSelection({ from: r.pos, to: r.pos + r.len }).scrollIntoView().run(); else gotoPos(r.pos + 1); };
}

/* =================== Διαίρεση παραθύρου =================== */
function splitWindow() {
  let p = $('#splitPane');
  if (p) { p.remove(); document.body.classList.remove('split-on'); $$('[data-cmd="splitWindow"]').forEach((b) => b.classList.remove('on')); return; }
  p = document.createElement('div'); p.id = 'splitPane'; p.className = 'split-pane';
  p.innerHTML = '<div class="split-bar" title="Σύρε για αλλαγή μεγέθους"><span>Διαίρεση — κάτω τμήμα (μόνο ανάγνωση· κλικ για μετάβαση)</span><button class="btn sm" data-cmd="splitWindow">Κατάργηση διαίρεσης</button></div><div class="split-scroll"><div class="split-doc"></div></div>';
  $('#canvas').after(p); document.body.classList.add('split-on'); $$('[data-cmd="splitWindow"]').forEach((b) => b.classList.add('on'));
  const sync = () => { const c = $('#page').cloneNode(true); c.removeAttribute('id'); c.querySelectorAll('[id]').forEach((x) => x.removeAttribute('id')); c.querySelectorAll('[contenteditable]').forEach((x) => x.removeAttribute('contenteditable')); const doc = p.querySelector('.split-doc'); const st = p.querySelector('.split-scroll').scrollTop; doc.replaceChildren(c); doc.style.zoom = state.zoom / 100; p.querySelector('.split-scroll').scrollTop = st; };
  sync(); const u = debounce(sync, 600); editor.on('update', u);
  p.querySelector('.split-doc').addEventListener('click', (e) => {
    // μετάβαση στο αντίστοιχο σημείο του κύριου τμήματος (με βάση την κατακόρυφη θέση)
    const r = p.querySelector('.split-doc').getBoundingClientRect(); const y = (e.clientY - r.top) / (state.zoom / 100);
    $('#canvas').scrollTop = Math.max(0, y * (state.zoom / 100) - 80);
  });
  const bar = p.querySelector('.split-bar'); let drag = null;
  bar.addEventListener('mousedown', (e) => { if (e.target.closest('button')) return; drag = { y: e.clientY, h: p.offsetHeight }; e.preventDefault(); });
  window.addEventListener('mousemove', (e) => { if (drag) p.style.height = Math.max(120, drag.h - (e.clientY - drag.y)) + 'px'; });
  window.addEventListener('mouseup', () => { drag = null; });
  const obs = new MutationObserver(() => { if (!document.body.contains(p)) { editor.off('update', u); obs.disconnect(); } }); obs.observe(document.body, { childList: true, subtree: false });
}

/* =================== Προβολή δίπλα-δίπλα =================== */
async function sideBySide() {
  closeMenus();
  let ov = $('#sbsPane');
  if (ov) { ov.remove(); document.body.classList.remove('sbs-on'); return; }
  const f = await P.openFile(); if (!f) return;
  const ext = f.name.split('.').pop().toLowerCase(); let html;
  try {
    if (['docx', 'docm', 'dotx'].includes(ext)) html = (await (await import('../io/docx-import.js')).docxToHtml(f.data)).html;
    else if (ext === 'doc') html = await (await import('../io/doc-import.js')).docToHtml(f.data);
    else { const t = new TextDecoder().decode(f.data); html = /html?$/.test(ext) ? t : t.split(/\r?\n/).map((l) => `<p>${escHtml(l)}</p>`).join(''); }
  } catch (e) { return toast('Δεν άνοιξε: ' + escHtml(e.message || ''), null, true); }
  const d = new DOMParser().parseFromString(html, 'text/html'); d.querySelectorAll('script,iframe,object,embed').forEach((x) => x.remove()); d.querySelectorAll('*').forEach((n) => [...n.attributes].forEach((a) => { if (/^on/i.test(a.name)) n.removeAttribute(a.name); }));
  ov = document.createElement('aside'); ov.id = 'sbsPane'; ov.className = 'sbs-pane';
  ov.innerHTML = `<div class="side-h">${escHtml(f.name)} <span class="sbs-tools"><label class="tg small"><input type="checkbox" id="sbsSync" checked> Συγχρονισμένη κύλιση</label><button class="btn sm" id="sbsReset" title="Επαναφορά θέσης παραθύρου">⟲</button><button class="btn sm" data-cmd="sideBySide" title="Κλείσιμο">×</button></span></div><div class="sbs-scroll"><div class="sbs-doc">${d.body.innerHTML}</div></div>`;
  $('.workspace').appendChild(ov); document.body.classList.add('sbs-on');
  const a = $('#canvas'); const b = ov.querySelector('.sbs-scroll'); let lock = false;
  const sync = (src, dst) => src.addEventListener('scroll', () => { if (!$('#sbsSync')?.checked || lock) return; lock = true; dst.scrollTop = (src.scrollTop / Math.max(1, src.scrollHeight - src.clientHeight)) * (dst.scrollHeight - dst.clientHeight); requestAnimationFrame(() => { lock = false; }); }, { passive: true });
  sync(a, b); sync(b, a);
  $('#sbsReset').onclick = () => { b.scrollTop = 0; a.scrollTop = 0; };
}

/* =================== Παράθυρα =================== */
async function windowsList() { if (!P.isDesktop) return []; const { getAllWebviewWindows } = await import('@tauri-apps/api/webviewWindow'); return getAllWebviewWindows(); }
async function switchWindows() {
  const list = await windowsList(); const menu = $('#switchWinMenu'); if (!menu) return;
  if (!list.length) { menu.innerHTML = '<div class="muted small" style="padding:6px 10px">Μόνο ένα παράθυρο (έκδοση web).</div>'; return toggleMenu('#switchWinMenu'); }
  const titles = await Promise.all(list.map(async (w) => { try { return await w.title(); } catch { return w.label; } }));
  menu.innerHTML = list.map((w, i) => `<button data-win="${escHtml(w.label)}">${i + 1}. ${escHtml(titles[i] || w.label)}</button>`).join('');
  menu.onclick = async (e) => { const b = e.target.closest('[data-win]'); if (!b) return; closeMenus(); const w = list.find((x) => x.label === b.dataset.win); try { await w.unminimize(); await w.setFocus(); } catch (err) { toast(escHtml(String(err)), null, true); } };
  toggleMenu('#switchWinMenu');
}
async function arrangeAll() {
  const list = await windowsList(); if (list.length < 2) return toast('Υπάρχει μόνο ένα παράθυρο του DOC.');
  const { LogicalPosition, LogicalSize } = await import('@tauri-apps/api/dpi');
  const W = window.screen.availWidth; const H = window.screen.availHeight; const h = Math.floor(H / list.length);
  for (const [i, w] of list.entries()) { try { await w.unmaximize(); await w.setSize(new LogicalSize(W, h)); await w.setPosition(new LogicalPosition(window.screen.availLeft || 0, (window.screen.availTop || 0) + i * h)); } catch { /* */ } }
}

export function init() {
  // διάρθρωση
  const origOutline = commands.outlineView;
  commands.outlineView = () => { origOutline(); if (document.body.classList.contains('outline-view')) { outlineBar(); $('#outlineBar').hidden = false; } else if ($('#outlineBar')) $('#outlineBar').hidden = true; refreshOutline(); };
  document.addEventListener('keydown', (e) => {
    if (!e.altKey || !e.shiftKey || !editor.isFocused) return;
    const k = e.key;
    if ((k === 'ArrowUp' || k === 'ArrowDown') && editor.isActive('table')) return; // μετακίνηση γραμμής πίνακα (tables10)
    if (k === 'ArrowLeft') { e.preventDefault(); promote(-1); } else if (k === 'ArrowRight') { e.preventDefault(); promote(1); }
    else if (k === 'ArrowUp') { e.preventDefault(); moveBlock(-1); } else if (k === 'ArrowDown') { e.preventDefault(); moveBlock(1); }
    else if (k === '+' || k === '=') { e.preventDefault(); toggleCollapse(true); } else if (k === '-' || k === '_') { e.preventDefault(); toggleCollapse(false); }
    else if (k === 'N' || k === 'n') { e.preventDefault(); promote('body'); }
  }, true);
  // περιήγηση
  const origNav = commands.navPane;
  commands.navPane = () => { origNav(); renderNav2(); };
  $('#chkNav')?.addEventListener('change', () => setTimeout(renderNav2, 0));
  editor.on('update', debounce(() => { if (!$('#navPane').hidden && navTab !== 'pages') renderNav2(); }, 500));
  editor.on('selectionUpdate', debounce(() => { if (!$('#navPane').hidden && navTab === 'heads') renderNav2(); }, 300));
  // κορδέλα Προβολή: παράθυρο
  const viewPanel = $('[data-panel="view"]');
  viewPanel?.insertAdjacentHTML('beforeend', `<div class="group"><div class="row"><button class="btn big" data-cmd="newWindow"><i data-lucide="app-window"></i><span>Νέο παράθυρο</span></button><button class="btn big" data-cmd="arrangeAll"><i data-lucide="rows-3"></i><span>Τακτοποίηση όλων</span></button><button class="btn big" data-cmd="splitWindow"><i data-lucide="split-square-vertical"></i><span>Διαίρεση</span></button>
    <div class="col"><button class="btn lbl" data-cmd="sideBySide"><i data-lucide="columns-2"></i><span>Προβολή δίπλα-δίπλα</span></button><button class="btn lbl" data-cmd="syllables"><i data-lucide="spline"></i><span>Συλλαβές</span></button></div>
    <div class="dropdown"><button class="btn big" data-cmd="switchWindows"><i data-lucide="layers-2"></i><span>Εναλλαγή παραθύρων</span></button><div class="menu list-menu" id="switchWinMenu"></div></div></div><label>Παράθυρο</label></div>`);
  icons();
  Object.assign(commands, {
    splitWindow, sideBySide, switchWindows, arrangeAll,
    syllables: () => { document.body.classList.toggle('show-syllables'); $$('[data-cmd="syllables"]').forEach((b) => b.classList.toggle('on', document.body.classList.contains('show-syllables'))); editor.view.dispatch(editor.state.tr.setMeta(skey, 1).setMeta('addToHistory', false)); },
    outlinePromote: () => promote(-1), outlineDemote: () => promote(1), outlineUp: () => moveBlock(-1), outlineDown: () => moveBlock(1),
  });
}
