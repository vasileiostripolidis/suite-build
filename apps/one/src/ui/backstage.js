// Καρτέλα «Αρχείο»: Νέο, Άνοιγμα, Πληροφορίες, Εξαγωγή, Εκτύπωση, Επιλογές, Σχετικά.
import { S, $, commands, esc, toast } from './state.js';
import { icons } from './icons.js';
import { NOTEBOOK_COLORS, readingOrder, pageTitle, pageText } from '../core/model.js';
import { sanitize } from '../core/sanitize.js';
import * as store from '../core/store.js';
import { getUpdateSettings, setUpdateSettings, checkForUpdates } from './updates.js';
import { version as APP_VERSION } from '../../package.json';

let root = null;
const NAV = [['new', 'book-plus', 'Νέο'], ['open', 'folder-open', 'Άνοιγμα'], ['info', 'info', 'Πληροφορίες'], '-', ['export', 'file-output', 'Εξαγωγή'], ['print', 'printer', 'Εκτύπωση'], '-', ['options', 'settings', 'Επιλογές'], ['about', 'circle-help', 'Σχετικά']];

export function openBackstage(page = 'info') {
  closeBackstage(); root = document.createElement('div'); root.className = 'backstage';
  root.innerHTML = `<nav class="bs-nav"><button class="bs-back" data-x title="Πίσω (Esc)"><i data-lucide="arrow-left"></i></button>${NAV.map((n) => (n === '-' ? '<div class="bs-sep"></div>' : `<button data-p="${n[0]}"><i data-lucide="${n[1]}"></i>${n[2]}</button>`)).join('')}<span class="grow"></span></nav><div class="bs-body"></div>`;
  document.body.appendChild(root); icons(root);
  root.querySelector('[data-x]').onclick = closeBackstage;
  root.querySelector('.bs-nav').addEventListener('click', (e) => { const p = e.target.closest('[data-p]')?.dataset.p; if (p) show(p); });
  root.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeBackstage(); }); root.tabIndex = -1; root.focus();
  show(page);
}
export function closeBackstage() { root?.remove(); root = null; }
export const backstageOpen = () => !!root;
const bytes = (n) => (n < 1024 ? `${n} B` : n < 1048576 ? `${Math.round(n / 1024)} KB` : `${(n / 1048576).toFixed(1)} MB`);

function show(page) {
  root.querySelectorAll('.bs-nav [data-p]').forEach((b) => b.classList.toggle('on', b.dataset.p === page));
  const body = root.querySelector('.bs-body'); body.textContent = '';
  if (page === 'new') {
    body.innerHTML = `<h1>Νέο σημειωματάριο</h1><div class="bs-box"><label class="fld">Όνομα σημειωματαρίου<input id="bsName" class="sel" style="width:340px;height:32px" value="Σημειωματάριο ${S.books.length + 1}"></label>
      <div class="fld">Χρώμα<div class="nb-colors" id="bsColors">${NOTEBOOK_COLORS.map((c, i) => `<button data-c="${c}" class="${i === S.books.length % NOTEBOOK_COLORS.length ? 'on' : ''}" style="background:${c}"></button>`).join('')}</div></div>
      <p><button class="pbtn primary" id="bsCreate">Δημιουργία σημειωματαρίου</button></p>${store.isDesktop ? '<small>Αποθηκεύεται αυτόματα στον φάκελο Έγγραφα\\ONE.</small>' : ''}</div>`;
    body.querySelector('#bsColors').onclick = (e) => { const b = e.target.closest('[data-c]'); if (!b) return; body.querySelectorAll('#bsColors button').forEach((x) => x.classList.toggle('on', x === b)); };
    const go = async () => { const n = body.querySelector('#bsName').value.trim(); if (!n) return; const c = body.querySelector('#bsColors .on')?.dataset.c; closeBackstage(); await commands.newNotebook(n, c); };
    body.querySelector('#bsCreate').onclick = go; body.querySelector('#bsName').onkeydown = (e) => { if (e.key === 'Enter') go(); };
    setTimeout(() => { const i = body.querySelector('#bsName'); i.focus(); i.select(); }, 0);
  } else if (page === 'open') {
    body.innerHTML = `<h1>Άνοιγμα σημειωματαρίου</h1><button class="bs-big" id="bsBrowse"><i data-lucide="folder-open"></i>Αναζήτηση…</button><h2>Ανοιχτά σημειωματάρια</h2><ul class="recent">${S.books.map((e, i) => `<li data-i="${i}"><span class="book-ic" style="background:${esc(e.nb.color)}"></span><span>${esc(e.nb.name)}</span><small>${esc(e.path || 'σε αυτόν τον browser')}</small></li>`).join('')}</ul>`;
    body.querySelector('#bsBrowse').onclick = () => { closeBackstage(); commands.openNotebook(); };
    body.querySelectorAll('[data-i]').forEach((li) => { li.onclick = () => { closeBackstage(); commands.switchBook(S.books[+li.dataset.i]); }; });
  } else if (page === 'info') {
    const b = S.book?.nb; const pages = b ? b.sections.reduce((n, s) => n + s.pages.length, 0) : 0;
    body.innerHTML = `<h1>Πληροφορίες</h1>${b ? `<div class="bs-box"><h3><span class="book-ic" style="background:${esc(b.color)}"></span> ${esc(b.name)}</h3><small>${esc(S.book.path || 'Αποθηκεύεται σε αυτόν τον browser.')}</small>
      <div style="margin-top:10px">Ενότητες: <b>${b.sections.length}</b> · Σελίδες: <b>${pages}</b> · Στον κάδο: <b>${b.trash.length}</b> · Μέγεθος: <b>${bytes(JSON.stringify(b).length)}</b></div>
      <p><button class="pbtn" data-a="rename">Μετονομασία</button> <button class="pbtn" data-a="copy">Αποθήκευση αντιγράφου…</button> <button class="pbtn" data-a="close">Κλείσιμο σημειωματαρίου</button></p></div>` : ''}
      <div class="bs-box"><h3>Αυτόματη αποθήκευση</h3>Το ONE αποθηκεύει κάθε αλλαγή αμέσως, όπως το OneNote. Δεν χρειάζεται «Αποθήκευση».</div>`;
    body.querySelectorAll('[data-a]').forEach((x) => { x.onclick = async () => { const a = x.dataset.a; if (a === 'close') { closeBackstage(); commands.closeNotebook(); } else if (a === 'copy') { await store.saveAs(`${b.name}.onb`, JSON.stringify(b), [{ name: 'Σημειωματάριο ONE', extensions: ['onb'] }]); toast('Το αντίγραφο αποθηκεύτηκε.'); } else if (a === 'rename') { closeBackstage(); $('#bookBtn').click(); } }; });
  } else if (page === 'export') {
    body.innerHTML = `<h1>Εξαγωγή</h1><div class="bs-list">
      <button class="bs-item" data-a="page-html"><i data-lucide="file-code"></i><div>Σελίδα ως ιστοσελίδα (.html)<small>Κρατά τη διάταξη, τις εικόνες και το μελάνι· ανοίγει σε κάθε browser και στο DOC</small></div></button>
      <button class="bs-item" data-a="page-txt"><i data-lucide="file-text"></i><div>Σελίδα ως απλό κείμενο (.txt)</div></button>
      <button class="bs-item" data-a="page-md"><i data-lucide="file-type"></i><div>Σελίδα ως Markdown (.md)</div></button>
      <button class="bs-item" data-a="sec-html"><i data-lucide="files"></i><div>Ενότητα ως ιστοσελίδα (.html)<small>Όλες οι σελίδες της ενότητας «${esc(S.sec?.name || '')}» σε ένα αρχείο</small></div></button>
      <button class="bs-item" data-a="pdf"><i data-lucide="file-down"></i><div>Σελίδα ως PDF<small>Ανοίγει την εκτύπωση· επιλέξτε «Microsoft Print to PDF» ή «Αποθήκευση ως PDF»</small></div></button>
      <button class="bs-item" data-a="nb"><i data-lucide="book-copy"></i><div>Σημειωματάριο (.onb)<small>Αντίγραφο ολόκληρου του σημειωματαρίου, για μεταφορά ή αντίγραφο ασφαλείας</small></div></button></div>`;
    body.querySelectorAll('[data-a]').forEach((x) => { x.onclick = () => { closeBackstage(); exportAs(x.dataset.a); }; });
  } else if (page === 'print') {
    body.innerHTML = `<h1>Εκτύπωση</h1><div class="bs-list"><button class="bs-item" data-a="page"><i data-lucide="printer"></i><div>Εκτύπωση τρέχουσας σελίδας<small>${esc(S.page ? pageTitle(S.page) : '')}</small></div></button><button class="bs-item" data-a="sec"><i data-lucide="files"></i><div>Εκτύπωση ολόκληρης της ενότητας<small>${esc(S.sec?.name || '')}</small></div></button></div>`;
    body.querySelectorAll('[data-a]').forEach((x) => { x.onclick = () => { closeBackstage(); printOut(x.dataset.a); }; });
  } else if (page === 'options') {
    const u = getUpdateSettings();
    body.innerHTML = `<h1>Επιλογές</h1><div class="bs-box"><h3>Ενημερώσεις</h3>Έκδοση Suite ${APP_VERSION}<br><br>${u.locked ? '<p>Οι ενημερώσεις διαχειρίζονται από τον οργανισμό σας.</p>' : `<label class="fld">Έλεγχος για ενημερώσεις<select id="bsFreq" class="sel" style="width:240px">${[['launch', 'Σε κάθε εκκίνηση'], ['daily', 'Κάθε μέρα'], ['weekly', 'Κάθε εβδομάδα'], ['monthly', 'Κάθε μήνα'], ['manual', 'Μόνο χειροκίνητα']].map(([v, l]) => `<option value="${v}"${u.freq === v ? ' selected' : ''}>${l}</option>`).join('')}</select></label><label class="tg"><input type="checkbox" id="bsAuto"${u.auto ? ' checked' : ''}> Αυτόματη λήψη των ενημερώσεων</label><p><button class="pbtn" id="bsCheck">Έλεγχος τώρα</button></p><small>Με την ενημέρωση του ONE ενημερώνονται μαζί και οι άλλες εφαρμογές της σουίτας που είναι εγκατεστημένες.</small>`}</div>
      <div class="bs-box"><h3>Επεξεργασία</h3><label class="tg"><input type="checkbox" id="bsSpell"${localStorage.getItem('one.spell') !== '0' ? ' checked' : ''}> Ορθογραφικός έλεγχος κατά την πληκτρολόγηση</label></div>`;
    body.querySelector('#bsFreq')?.addEventListener('change', (e) => setUpdateSettings({ freq: e.target.value }));
    body.querySelector('#bsAuto')?.addEventListener('change', (e) => setUpdateSettings({ auto: e.target.checked }));
    body.querySelector('#bsCheck')?.addEventListener('click', () => checkForUpdates(true));
    body.querySelector('#bsSpell').addEventListener('change', (e) => { localStorage.setItem('one.spell', e.target.checked ? '1' : '0'); commands.applySpell(); });
  } else if (page === 'about') {
    body.innerHTML = `<h1>Σχετικά</h1><div class="bs-box" style="display:flex;gap:18px;align-items:center"><img src="/logo.png" width="72" height="72" alt=""><div><h3>ONE</h3>Suite ${APP_VERSION}<br>Σημειώσεις χωρίς σύνδεση, μέρος της σουίτας μαζί με το DOC, το XLS και το PPT.<br>Σημειωματάρια, ενότητες και σελίδες με ελεύθερα πλαίσια, ετικέτες, πίνακες, εικόνες και σχέδιο με πένα. Χωρίς λογαριασμό και χωρίς παρακολούθηση.<br><small>© 2026 Τριπολίδης Βασίλειος · Δωρεάν χρήση, με επιφύλαξη παντός δικαιώματος.</small></div></div>
      <div class="bs-box"><h3>Συντομεύσεις</h3><table class="names-tbl">${[['Ctrl+N', 'Νέα σελίδα'], ['Ctrl+Alt+Shift+N', 'Νέα υποσελίδα'], ['Ctrl+T', 'Νέα ενότητα'], ['Ctrl+E', 'Αναζήτηση σε όλα τα σημειωματάρια'], ['Ctrl+F', 'Εύρεση στη σελίδα'], ['Ctrl+1 … Ctrl+8', 'Ετικέτες (Εκκρεμότητα, Σημαντικό, Ερώτηση…)'], ['Ctrl+0', 'Κατάργηση ετικέτας'], ['Ctrl+Alt+1/2/3', 'Επικεφαλίδα 1/2/3'], ['Ctrl+Shift+N', 'Κανονικό κείμενο'], ['Ctrl+K', 'Σύνδεσμος'], ['Alt+Shift+D / T / F', 'Ημερομηνία / ώρα / και τα δύο'], ['Ctrl+. / Ctrl+/', 'Κουκκίδες / αρίθμηση'], ['Ctrl+Alt+] / [', 'Υποσελίδα / προαγωγή'], ['Ctrl+Shift+G', 'Εμφάνιση/απόκρυψη πλοήγησης'], ['F11', 'Πλήρης σελίδα'], ['Ctrl+κλικ', 'Άνοιγμα συνδέσμου']].map(([k, d]) => `<tr><td><kbd>${k}</kbd></td><td>${d}</td></tr>`).join('')}</table></div>`;
  }
  icons(body);
}

/* ---------- εξαγωγή ---------- */
const CSS = 'body{font-family:Calibri,"Segoe UI",Arial,sans-serif;font-size:11pt;color:#1b1b1b;margin:24px}h1.pt{font-size:20pt;font-weight:400;border-bottom:1px solid #ccc;padding-bottom:4px;margin:0 0 4px}.pd{color:#777;font-size:9pt;margin-bottom:18px}.cv{position:relative}.n{position:absolute}.n p{margin:0 0 2px}table{border-collapse:collapse}td,th{border:1px solid #bbb;padding:4px 8px;min-width:40px;vertical-align:top}th{background:#f2f2f2}img{max-width:100%}blockquote{border-left:3px solid #ccc;margin:4px 0;padding-left:10px;color:#555}pre{background:#f5f5f5;padding:6px 8px;font-family:Consolas,monospace}.tag-todo::before{content:"☐ "}.tag-todo.done::before{content:"☑ "}.tag-todo.done{text-decoration:line-through;color:#888}.tag-important::before{content:"★ ";color:#e3a008}.tag-question::before{content:"? ";color:#7a3fb0;font-weight:700}.tag-remember{background:#fff3a3}.tag-definition{background:#d8f3dc}.tag-idea::before{content:"💡 "}.tag-contact::before{content:"👤 "}.tag-critical::before{content:"! ";color:#c4373c;font-weight:700}.page+.page{page-break-before:always;margin-top:40px}';
function inkSvg(p) { if (!p.ink.length) return ''; const path = (s) => `<path d="M${s.pts.map((q) => q.join(' ')).join(' L')}" stroke="${esc(s.color)}" stroke-width="${s.size}" fill="none" stroke-linecap="round" stroke-linejoin="round"${s.tool === 'hl' ? ' opacity=".45"' : ''}/>`; return `<svg style="position:absolute;left:0;top:0;overflow:visible;pointer-events:none" width="1" height="1">${p.ink.map(path).join('')}</svg>`; }
function pageHtml(p, layout = true) {
  const d = new Date(p.created).toLocaleString('el-GR', { dateStyle: 'full', timeStyle: 'short' });
  const h = Math.max(200, ...p.blocks.map((b) => b.y + 60 + 30 * (b.html.match(/<(p|li|h\d|tr)\b/g) || []).length), ...p.ink.flatMap((s) => s.pts.map((q) => q[1] + 20)));
  const blocks = layout ? `<div class="cv" style="height:${h}px">${p.blocks.map((b) => `<div class="n" style="left:${b.x}px;top:${b.y}px;width:${b.w}px">${sanitize(b.html)}</div>`).join('')}${inkSvg(p)}</div>` : readingOrder(p).map((b) => `<div>${sanitize(b.html)}</div>`).join('');
  return `<div class="page"${p.bg ? ` style="background:${esc(p.bg)}"` : ''}><h1 class="pt">${esc(pageTitle(p))}</h1><div class="pd">${esc(d)}</div>${blocks}</div>`;
}
const doc = (title, inner) => `<!doctype html><html lang="el"><head><meta charset="utf-8"><title>${esc(title)}</title><style>${CSS}</style></head><body>${inner}</body></html>`;
function markdown(p) {
  const conv = (html) => {
    const d = new DOMParser().parseFromString(sanitize(html), 'text/html'); const out = [];
    const inl = (n) => [...n.childNodes].map((c) => { if (c.nodeType === 3) return c.data; const t = c.tagName; const s = inl(c); return t === 'B' || t === 'STRONG' ? `**${s}**` : t === 'I' || t === 'EM' ? `*${s}*` : t === 'S' || t === 'STRIKE' || t === 'DEL' ? `~~${s}~~` : t === 'A' ? `[${s}](${c.getAttribute('href')})` : t === 'CODE' ? `\`${s}\`` : t === 'BR' ? '\n' : t === 'IMG' ? '![εικόνα]' : s; }).join('');
    const tagOf = (el) => (el.classList.contains('tag-todo') ? (el.classList.contains('done') ? '- [x] ' : '- [ ] ') : '');
    const walk = (el, depth = 0) => { for (const c of el.children) { const t = c.tagName;
      if (t === 'H1' || t === 'H2' || t === 'H3') out.push(`${'#'.repeat(+t[1] + 1)} ${inl(c)}`);
      else if (t === 'UL' || t === 'OL') [...c.children].forEach((li, i) => { out.push(`${'  '.repeat(depth)}${t === 'OL' ? `${i + 1}.` : '-'} ${inl(li).trim()}`); for (const sub of li.querySelectorAll(':scope > ul, :scope > ol')) walk({ children: [sub] }, depth + 1); });
      else if (t === 'TABLE') { const rows = [...c.rows].map((r) => `| ${[...r.cells].map((x) => inl(x).trim().replace(/\|/g, '\\|')).join(' | ')} |`); if (rows.length) { const n = c.rows[0].cells.length; rows.splice(1, 0, `|${' --- |'.repeat(n)}`); } out.push(rows.join('\n')); }
      else if (t === 'BLOCKQUOTE') out.push('> ' + inl(c)); else if (t === 'PRE') out.push('```\n' + c.textContent + '\n```'); else if (t === 'HR') out.push('---');
      else out.push(tagOf(c) + inl(c)); } };
    walk(d.body); return out.join('\n\n');
  };
  return `# ${pageTitle(p)}\n\n${readingOrder(p).map((b) => conv(b.html)).join('\n\n')}\n`;
}
const fname = (s) => s.replace(/[\\/:*?"<>|]+/g, ' ').trim().slice(0, 80) || 'Σελίδα';
async function exportAs(a) {
  const p = S.page; const sec = S.sec; const b = S.book?.nb;
  if (a === 'pdf') return printOut('page');
  let r = null;
  if (a === 'page-html' && p) r = await store.saveAs(`${fname(pageTitle(p))}.html`, doc(pageTitle(p), pageHtml(p)), [{ name: 'Ιστοσελίδα', extensions: ['html'] }]);
  if (a === 'page-txt' && p) r = await store.saveAs(`${fname(pageTitle(p))}.txt`, `${pageTitle(p)}\n\n${pageText(p)}\n`, [{ name: 'Κείμενο', extensions: ['txt'] }]);
  if (a === 'page-md' && p) r = await store.saveAs(`${fname(pageTitle(p))}.md`, markdown(p), [{ name: 'Markdown', extensions: ['md'] }]);
  if (a === 'sec-html' && sec) r = await store.saveAs(`${fname(sec.name)}.html`, doc(sec.name, sec.pages.map((x) => pageHtml(x, false)).join('')), [{ name: 'Ιστοσελίδα', extensions: ['html'] }]);
  if (a === 'nb' && b) r = await store.saveAs(`${fname(b.name)}.onb`, JSON.stringify(b), [{ name: 'Σημειωματάριο ONE', extensions: ['onb'] }]);
  if (r) toast('Η εξαγωγή ολοκληρώθηκε.');
}
function printOut(what) {
  const host = document.createElement('div'); host.id = 'printHost';
  const pages = what === 'sec' ? S.sec?.pages || [] : S.page ? [S.page] : [];
  host.innerHTML = `<style>${CSS.replace(/body\{[^}]*\}/, '')}</style>${pages.map((p) => pageHtml(p, what !== 'sec')).join('')}`;
  document.body.appendChild(host); document.body.classList.add('printing');
  const done = () => { host.remove(); document.body.classList.remove('printing'); window.removeEventListener('afterprint', done); };
  window.addEventListener('afterprint', done); setTimeout(() => window.print(), 50);
}
export { exportAs, markdown, pageHtml };
