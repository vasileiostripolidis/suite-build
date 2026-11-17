// Στοιχεία κοινά με το DOC (σουίτα): αυτόματη αποθήκευση, «Πείτε μου», avatar, λειτουργία Επεξεργασία/Προβολή,
// βοηθός Claude, παράθυρο σχολίων, σύμπτυξη κορδέλας, εκκινητές ομάδων, ζουμ από τη γραμμή κατάστασης.
import { S, $, $$, on, emit, commands, toast, sheet } from './state.js';
import { icons } from './icons.js';
import { registerMenu, showRibbonMenu, closeMenus } from './menus.js';
import { dialog } from './dialogs.js';
import { selectCell, selectRange } from './sel.js';
import { render } from './grid.js';
import * as F from './files.js';
import { key, keyRow, keyCol, colName, parseA1, parseRange, quoteSheet } from '../engine/address.js';
import { intern, merge, styleIndexAt } from '../core/styles.js';
import { userName } from './comments.js';
import { claudeKeyNow, initClaudeKey, mountClaudeKey, claudeKeyStyles, onClaudeKey } from '../../../../shared/js/claudekey.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const store = {
  get: (k, d) => { try { const v = localStorage.getItem('xls.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set: (k, v) => { try { localStorage.setItem('xls.' + k, JSON.stringify(v)); } catch { /* */ } },
};
const focusGrid = () => { if (!S.editing) $('#cellInput')?.focus(); };
export async function openUrl(url) {
  if (!/^https?:/i.test(url)) return;
  if (F.isDesktop) { const { openUrl: open } = await import('@tauri-apps/plugin-opener'); return open(url); }
  window.open(url, '_blank', 'noopener');
}

/* =================== Αυτόματη αποθήκευση =================== */
function initAutoSave() {
  const box = $('#autoSaveTop'); box.checked = store.get('autoSave', true);
  box.addEventListener('change', () => { store.set('autoSave', box.checked); if (box.checked) { if (!S.file?.path && F.isDesktop) toast('Η αυτόματη αποθήκευση ξεκινά μόλις αποθηκεύσεις το βιβλίο σε αρχείο .xlsx ή .xlsm.', 4000); else F.autoSave(); } focusGrid(); });
  setInterval(() => { if (box.checked && !S.editing && !document.querySelector('dialog[open]')) F.autoSave(); }, 30000);
}

/* =================== Avatar =================== */
export function refreshUser() {
  const u = (() => { try { return localStorage.getItem('xls.user') || S.osUser || ''; } catch { return S.osUser || ''; } })();
  const a = $('#userAvatar'); if (!a) return;
  a.textContent = (u.trim()[0] || 'Χ').toUpperCase(); a.title = u || 'Χρήστης';
}

/* =================== Λειτουργία: Επεξεργασία / Προβολή =================== */
export function applyMode() {
  const view = S.viewMode === 'view';
  if (S.doc) { S.doc.readOnly = view; S.doc.onBlocked = () => toast('Το βιβλίο είναι σε λειτουργία «Προβολή». Για αλλαγές, διάλεξε «Επεξεργασία» (δεξιά, πάνω από την κορδέλα).', 3500); }
  document.body.classList.toggle('view-mode', view);
  $('#fx').readOnly = view;
  $('#modeLabel').textContent = view ? 'Προβολή' : 'Επεξεργασία';
  const b = $('#modeBtn'); const ic = b.querySelector('.lucide, i'); if (ic) { ic.outerHTML = `<i data-lucide="${view ? 'eye' : 'pencil-line'}"></i>`; icons(b); }
}
function setMode(m) { S.viewMode = m; applyMode(); emit('mode'); focusGrid(); }
registerMenu('modeMenu', () => [
  { html: '<div><b>Επεξεργασία</b><small style="display:block;color:var(--muted);font-size:11.5px">Αλλαγές στο βιβλίο εργασίας</small></div>', icon: 'pencil-line', fn: () => setMode('edit') },
  { html: '<div><b>Προβολή</b><small style="display:block;color:var(--muted);font-size:11.5px">Ανάγνωση χωρίς αλλαγές</small></div>', icon: 'eye', fn: () => setMode('view') },
]);

/* =================== Σύμπτυξη κορδέλας =================== */
function setCollapsed(c) {
  document.body.classList.toggle('ribbon-collapsed', c); store.set('ribbonCollapsed', c);
  const t = $('.rib-toggle'); t.innerHTML = `<i data-lucide="${c ? 'chevron-down' : 'chevron-up'}"></i>`; icons(t);
  t.title = c ? 'Ανάπτυξη κορδέλας (Ctrl+F1)' : 'Σύμπτυξη κορδέλας (Ctrl+F1)';
  emit('geom');
}

/* =================== Πείτε μου (Alt+Q) =================== */
const norm = (t) => String(t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ς/g, 'σ');
function commandIndex() {
  const out = []; const seen = new Set();
  for (const b of $$('#ribbon [data-cmd], #ribbon [data-menu]')) {
    const label = (b.title || b.textContent || '').replace(/\s*\(.*?\)\s*$/, '').replace(/\s+/g, ' ').trim(); if (!label) continue;
    const panel = b.closest('[data-panel]')?.dataset.panel; const tab = $(`.tab[data-tab="${panel}"]`)?.textContent.trim() || '';
    const group = b.closest('.group')?.querySelector('.glabel')?.textContent.trim() || '';
    const id = (b.dataset.cmd || 'm:' + b.dataset.menu) + label; if (seen.has(id)) continue; seen.add(id);
    out.push({ label, tab, group, panel, cmd: b.dataset.cmd, menu: b.dataset.menu, el: b, ctx: $(`.tab[data-tab="${panel}"]`)?.hidden });
  }
  return out.filter((e) => !e.ctx);
}
function runEntry(e) {
  if (e.panel) selectTab(e.panel);
  if (e.menu) { setTimeout(() => showRibbonMenu(e.menu, e.el.closest('.split') || e.el), 30); return; }
  commands[e.cmd]?.();
}
export function selectTab(name) {
  $$('.tab').forEach((x) => x.classList.toggle('active', x.dataset.tab === name)); $$('.panel').forEach((p) => { p.hidden = p.dataset.panel !== name; });
}
function tellMe() {
  closeMenus(); let box = $('#tellMe');
  if (!box) {
    document.body.insertAdjacentHTML('beforeend', '<div id="tellMe" class="tellme" hidden><input id="tellMeIn" placeholder="Πείτε μου τι θέλετε να κάνετε…" autocomplete="off" spellcheck="false"><div id="tellMeRes" class="tm-res"></div></div>');
    box = $('#tellMe'); const inp = $('#tellMeIn'); let sel = 0; let res = [];
    const render = () => {
      const q = norm(inp.value.trim()); const idx = commandIndex();
      res = q ? idx.map((e) => { const l = norm(e.label); const sc = l.startsWith(q) ? 3 : l.includes(q) ? 2 : q.split(/\s+/).every((w) => l.includes(w)) ? 1.5 : norm(e.tab + ' ' + e.group).includes(q) ? 1 : 0; return { e, sc }; }).filter((x) => x.sc > 0).sort((a, b) => b.sc - a.sc || a.e.label.length - b.e.label.length).slice(0, 9).map((x) => x.e)
        : store.get('tellMeRecent', []).map((id) => idx.find((e) => (e.cmd || 'm:' + e.menu) === id)).filter(Boolean);
      sel = Math.min(sel, Math.max(0, res.length - 1)); const raw = inp.value.trim();
      $('#tellMeRes').innerHTML = (res.length ? `<div class="tm-h">${q ? 'Ενέργειες' : 'Πρόσφατα'}</div>` : '') + res.map((e, i) => `<div class="tm-item ${i === sel ? 'on' : ''}" data-i="${i}"><b>${esc(e.label)}</b><span class="tm-where">${esc(e.tab)}${e.group ? ' › ' + esc(e.group) : ''}</span></div>`).join('')
        + (q ? `<div class="tm-h">Περισσότερα</div><div class="tm-item" data-x="find"><b>Εύρεση «${esc(raw)}» στο βιβλίο</b></div><div class="tm-item" data-x="fn"><b>Αναζήτηση συνάρτησης «${esc(raw)}»</b></div><div class="tm-item" data-x="claude"><b>✨ Ρώτα το Claude: «${esc(raw)}»</b></div>` : '');
    };
    const go = (el) => {
      const q = inp.value.trim(); box.hidden = true;
      if (el?.dataset.x === 'find') { commands.find(); setTimeout(() => { const f = document.querySelector('input[data-o="find"]'); if (f) { f.value = q; f.dispatchEvent(new Event('input')); } }, 60); return; }
      if (el?.dataset.x === 'fn') { commands.insertFunction(); setTimeout(() => { const f = $('#fnSearch'); if (f) { f.value = q; f.dispatchEvent(new Event('input')); } }, 60); return; }
      if (el?.dataset.x === 'claude') { openClaude(); setTimeout(() => { $('#claudePrompt').value = q; $('#claudePrompt').focus(); }, 60); return; }
      const e = res[el ? +el.dataset.i : sel]; if (!e) return focusGrid();
      store.set('tellMeRecent', [e.cmd || 'm:' + e.menu, ...store.get('tellMeRecent', []).filter((c) => c !== (e.cmd || 'm:' + e.menu))].slice(0, 6)); runEntry(e);
    };
    inp.addEventListener('input', () => { sel = 0; render(); });
    inp.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'ArrowDown') { e.preventDefault(); sel = Math.min(sel + 1, res.length - 1); render(); }
      if (e.key === 'ArrowUp') { e.preventDefault(); sel = Math.max(0, sel - 1); render(); }
      if (e.key === 'Enter') { e.preventDefault(); go(null); }
      if (e.key === 'Escape') { e.preventDefault(); box.hidden = true; focusGrid(); }
    });
    $('#tellMeRes').addEventListener('mousedown', (e) => { const it = e.target.closest('.tm-item'); if (it) { e.preventDefault(); go(it); } });
    inp.addEventListener('blur', () => setTimeout(() => { box.hidden = true; }, 150));
    box._render = render;
  }
  box.hidden = false; $('#tellMeIn').value = ''; box._render(); $('#tellMeIn').focus();
}

/* =================== Πλευρικά παράθυρα =================== */
function pane(id, title, icon, cls = '') {
  let p = $('#' + id); if (p) return p;
  p = document.createElement('aside'); p.id = id; p.className = 'side ' + cls; p.hidden = true;
  p.innerHTML = `<div class="side-h"><span class="side-t"><i data-lucide="${icon}"></i> ${title}</span><button class="btn ic" data-x title="Κλείσιμο"><i data-lucide="x"></i></button></div><div class="side-b"></div>`;
  $('#workArea').appendChild(p); icons(p);
  p.querySelector('[data-x]').addEventListener('click', () => togglePane(id, false));
  return p;
}
function togglePane(id, show) {
  const p = $('#' + id); if (!p) return; p.hidden = show == null ? !p.hidden : !show;
  $$(`[data-cmd="${id === 'claudePaneEl' ? 'claudePane' : 'commentsPane'}"]`).forEach((b) => b.classList.toggle('on', !p.hidden));
  emit('geom'); if (p.hidden) focusGrid();
}

/* ---------- Σχόλια ---------- */
const fmtDate = (d) => { try { return new Date(String(d).endsWith('Z') ? d : d + 'Z').toLocaleString('el-GR', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }); } catch { return ''; } };
function renderComments() {
  const p = $('#commentsPaneEl'); if (!p || p.hidden) return;
  const all = []; S.wb.sheets.forEach((sh, si) => { for (const [k, cm] of sh.comments || []) all.push({ si, k, cm, sh }); });
  all.sort((a, b) => a.si - b.si || keyRow(a.k) - keyRow(b.k) || keyCol(a.k) - keyCol(b.k));
  const body = p.querySelector('.side-b');
  body.innerHTML = `<div class="cp-tools"><button class="pbtn sm" data-a="new"><i data-lucide="message-square-plus"></i> Νέο σχόλιο</button><button class="pbtn sm" data-a="note"><i data-lucide="sticky-note"></i> Σημείωση</button></div>`
    + (all.length ? all.map(({ si, k, cm, sh }) => `<div class="cp-item ${cm.type}${cm.done ? ' done' : ''}${si === S.si && keyRow(k) === S.sel.r && keyCol(k) === S.sel.c ? ' on' : ''}" data-si="${si}" data-k="${k}">
        <div class="cp-h"><b>${esc(cm.author || 'Χρήστης')}</b><span>${S.wb.sheets.length > 1 ? esc(sh.name) + '!' : ''}${colName(keyCol(k))}${keyRow(k) + 1}</span></div>
        <div class="cp-t">${esc(cm.text).replace(/\n/g, '<br>')}</div>
        ${(cm.replies || []).length ? `<div class="cp-r">${cm.replies.length} ${cm.replies.length === 1 ? 'απάντηση' : 'απαντήσεις'} · τελευταία από ${esc(cm.replies.at(-1).author)}</div>` : ''}
        <div class="cp-f">${cm.type === 'note' ? 'Σημείωση' : cm.done ? 'Επιλύθηκε' : 'Σχόλιο'}${cm.date ? ' · ' + esc(fmtDate(cm.date)) : ''}</div></div>`).join('')
      : '<div class="cp-empty"><i data-lucide="messages-square"></i><div>Δεν υπάρχουν σχόλια ακόμα.</div><small>Επίλεξε ένα κελί και πάτα «Νέο σχόλιο» (Ctrl+Shift+F2) για να ξεκινήσεις μια συζήτηση.</small></div>');
  icons(body);
}
function openComments() { const p = pane('commentsPaneEl', 'Σχόλια', 'message-square', 'comments-pane'); togglePane('commentsPaneEl'); if (!p.hidden) renderComments(); }
function initCommentsPane() {
  const p = pane('commentsPaneEl', 'Σχόλια', 'message-square', 'comments-pane');
  p.querySelector('.side-b').addEventListener('click', async (e) => {
    const a = e.target.closest('[data-a]')?.dataset.a; if (a === 'new') return commands.newComment(); if (a === 'note') return commands.newNote();
    const it = e.target.closest('.cp-item'); if (!it) return; const si = +it.dataset.si; const k = +it.dataset.k;
    if (si !== S.si) { const { activateSheet } = await import('./sheets.js'); activateSheet(si); }
    selectCell(keyRow(k), keyCol(k)); const cm = S.wb.sheets[si].comments.get(k); if (cm?.type === 'thread') commands.newComment(); renderComments();
  });
  for (const ev of ['changed', 'selection', 'sheetChanged']) on(ev, () => renderComments());
}

/* ---------- Claude ---------- */
const claude = { history: [], pending: null, busy: null };
const claudeKey = () => claudeKeyNow(); // κοινό για όλη τη σουίτα
const keyCards = {};
const model = () => store.get('claudeModel', 'claude-sonnet-5-5');
function addMsg(cls, text, html = false) { const d = document.createElement('div'); d.className = 'cmsg ' + cls; if (html) d.innerHTML = text; else d.textContent = text; $('#claudeMsgs').appendChild(d); $('#claudeMsgs').scrollTop = 1e9; return d; }
function refreshClaude() { const p = $('#claudePaneEl'); if (!p) return; p.querySelector('.claude-setup').hidden = !!claudeKey(); p.querySelector('.claude-chat').style.display = claudeKey() ? '' : 'none'; if (claudeKey()) p.querySelector('.claude-keymgr').hidden = true; }
/** Διαχείριση κλειδιού (αλλαγή/έλεγχος/αποσύνδεση) μέσα στο παράθυρο του Claude. */
function showClaudeKey(edit = false) { openClaude(true); if (!claudeKey()) return; const m = $('#claudePaneEl .claude-keymgr'); m.hidden = edit ? false : !m.hidden; if (edit) keyCards.mgr?.edit(); }
function openClaude(force) {
  const p = pane('claudePaneEl', 'Claude', 'sparkles', 'claude-pane');
  if (!p.dataset.ready) {
    p.dataset.ready = '1';
    p.querySelector('.side-b').innerHTML = `<div class="claude-setup" hidden></div><div class="claude-keymgr" hidden></div>
      <div class="claude-chat">
        <div class="claude-msgs" id="claudeMsgs"><div class="cmsg bot">Γεια! Μπορώ να εξηγήσω ή να γράψω τύπους, να συμπληρώσω δεδομένα, να φτιάξω πίνακες και να μορφοποιήσω κελιά. Κάθε αλλαγή εμφανίζεται πρώτα για έγκριση.</div></div>
        <div class="claude-chips">
          <button data-ai="Εξήγησε τι κάνει ο τύπος στο ενεργό κελί, βήμα βήμα.">Εξήγηση τύπου</button>
          <button data-ai="Πρόσθεσε γραμμή συνόλων κάτω από τα δεδομένα της επιλογής.">Σύνολα</button>
          <button data-ai="Βρες λάθη ή ασυνέπειες στα δεδομένα του φύλλου.">Έλεγχος λαθών</button>
          <button data-ai="Μορφοποίησε την κεφαλίδα και τα ποσά ώστε ο πίνακας να είναι ευανάγνωστος.">Μορφοποίηση</button>
          <button data-ai="Γράψε μια σύντομη ανάλυση των δεδομένων με τα βασικά συμπεράσματα.">Ανάλυση</button>
        </div>
        <div class="claude-input"><textarea id="claudePrompt" rows="3" placeholder="π.χ. «Υπολόγισε τον ΦΠΑ 24% στη στήλη D» ή «Φτιάξε πρόγραμμα αποπληρωμής δανείου»"></textarea>
          <div class="claude-send"><span class="cp-note" id="claudeCtx"></span><button class="pbtn primary" data-a="send"><i data-lucide="send"></i> Αποστολή</button></div></div>
      </div>`;
    claudeKeyStyles();
    const kopts = { openUrl, toast, onDone: () => { refreshClaude(); setTimeout(() => $('#claudePrompt')?.focus(), 30); } };
    keyCards.setup = mountClaudeKey(p.querySelector('.claude-setup'), kopts);
    keyCards.mgr = mountClaudeKey(p.querySelector('.claude-keymgr'), { ...kopts, onDone: () => { p.querySelector('.claude-keymgr').hidden = true; } });
    p.querySelector('.side-h [data-x]').insertAdjacentHTML('beforebegin', '<button class="btn ic" data-key title="Κλειδί API: αλλαγή, έλεγχος, αποσύνδεση"><i data-lucide="key-round"></i></button>');
    p.querySelector('[data-key]').addEventListener('click', () => showClaudeKey());
    icons(p);
    const body = p.querySelector('.side-b');
    body.addEventListener('click', (e) => {
      const a = e.target.closest('[data-a]')?.dataset.a; const chip = e.target.closest('[data-ai]');
      if (chip) return ask(chip.dataset.ai);
      if (a === 'send') return ask($('#claudePrompt').value);
      if (a === 'apply') return applyPending(e.target.closest('.cmsg'));
      if (a === 'discard') { claude.pending = null; e.target.closest('.claude-act')?.remove(); addMsg('bot', 'Η αλλαγή απορρίφθηκε.'); }
    });
    $('#claudePrompt').addEventListener('keydown', (e) => { e.stopPropagation(); if (e.key === 'Enter' && (e.ctrlKey || !e.shiftKey)) { e.preventDefault(); ask($('#claudePrompt').value); } });
    on('selection', () => { const c = $('#claudeCtx'); if (c) c.textContent = `Φύλλο «${sheet().name}», επιλογή ${selText()}`; });
  }
  if (force === true) { p.hidden = false; $$('[data-cmd="claudePane"]').forEach((b) => b.classList.add('on')); emit('geom'); } else togglePane('claudePaneEl');
  refreshClaude(); const c = $('#claudeCtx'); if (c) c.textContent = `Φύλλο «${sheet().name}», επιλογή ${selText()}`;
  if (!p.hidden) setTimeout(() => (claudeKey() ? $('#claudePrompt') : p.querySelector('.ck-in'))?.focus(), 30);
}
const selText = () => S.sel.ranges.map((g) => (g.r1 === g.r2 && g.c1 === g.c2 ? `${colName(g.c1)}${g.r1 + 1}` : `${colName(g.c1)}${g.r1 + 1}:${colName(g.c2)}${g.r2 + 1}`)).join(',');

const SYSTEM = `Είσαι ο βοηθός μέσα στο «XLS», ένα υπολογιστικό φύλλο συμβατό με το Excel (ελληνικές ρυθμίσεις: ημερομηνίες d/m/yyyy, νόμισμα €, αλλά οι τύποι γράφονται με αγγλικά ονόματα συναρτήσεων, κόμμα ως διαχωριστικό ορισμάτων και τελεία για δεκαδικά, π.χ. =ROUND(A1*0.24,2)).
Απαντάς στα ελληνικά. Λαμβάνεις τα περιεχόμενα του ενεργού φύλλου (διεύθυνση, είσοδος ή τύπος, υπολογισμένη τιμή), την επιλογή και τα ονόματα των φύλλων.
Απάντησε ΜΟΝΟ με ένα αντικείμενο JSON, χωρίς τίποτα άλλο:
{"reply": "εξήγηση προς τον χρήστη", "edits": [{"cell": "B2", "value": "κείμενο, αριθμός ή =τύπος"}], "format": [{"range": "A1:D1", "bold": true, "italic": false, "fill": "#rrggbb", "color": "#rrggbb", "numFmt": "#,##0.00 €", "align": "left|center|right", "wrap": true}], "sheet": "όνομα νέου φύλλου (προαιρετικό)"}
- Για απλές ερωτήσεις: κενά edits/format.
- Οι διευθύνσεις αφορούν το ενεργό φύλλο (ή το νέο φύλλο αν δώσεις "sheet"). Γράψε αριθμούς ως αριθμούς (π.χ. 1250.5), όχι μορφοποιημένους.
- Μην ξαναγράφεις κελιά που δεν αλλάζουν. Το πολύ 2000 κελιά.`;
function sheetContext() {
  const sh = sheet(); const ur = sh.usedRange(); const lines = []; let n = 0;
  if (ur) for (let r = ur.r1; r <= ur.r2 && n < 1500; r++) for (let c = ur.c1; c <= ur.c2 && n < 1500; c++) {
    const inp = S.wb.getInput(S.si, r, c); if (inp === '' || inp == null) continue; n++;
    const v = S.wb.getValue(S.si, r, c); const val = v && typeof v === 'object' ? String(v.code || v.message || v) : v;
    lines.push(`${colName(c)}${r + 1}\t${inp}${String(inp).startsWith('=') ? `\t→ ${val}` : ''}`);
  }
  return `Φύλλα: ${S.wb.sheets.map((x) => x.name).join(', ')}\nΕνεργό φύλλο: ${sh.name}\nΕνεργό κελί: ${colName(S.sel.c)}${S.sel.r + 1}\nΕπιλογή: ${selText()}\nΠεριεχόμενα (${n}${n >= 1500 ? '+, περικομμένα' : ''} κελιά):\n${lines.join('\n') || '(κενό φύλλο)'}`;
}
async function ask(text) {
  text = String(text || '').trim(); if (!text || claude.busy) return;
  if (!claudeKey()) { refreshClaude(); return toast('Πρόσθεσε πρώτα το κλειδί API του Claude.'); }
  $('#claudePrompt').value = ''; addMsg('me', text); const wait = addMsg('bot thinking', 'Σκέφτομαι…');
  const messages = [...claude.history.slice(-6), { role: 'user', content: `${sheetContext()}\n\nΑίτημα: ${text}` }];
  const ctl = new AbortController(); claude.busy = ctl;
  try {
    const res = await fetch('https://api.anthropic.com/v1/messages', { method: 'POST', signal: ctl.signal, headers: { 'content-type': 'application/json', 'x-api-key': claudeKey(), 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' }, body: JSON.stringify({ model: model(), max_tokens: 8000, system: SYSTEM, messages }) });
    if (!res.ok) { const d = await res.json().catch(() => ({})); if (res.status === 401) setTimeout(() => showClaudeKey(true), 0); throw new Error(res.status === 401 ? 'Το κλειδί API δεν γίνεται δεκτό από την Anthropic. Βάλε το σωστό κλειδί στο πεδίο που άνοιξε.' : res.status === 429 ? 'Πολλά αιτήματα ή εξαντλήθηκε το όριο. Δοκίμασε σε λίγο.' : `Σφάλμα από το Claude (${res.status}): ${d?.error?.message || res.statusText}`); }
    const data = await res.json(); const out = (data.content || []).filter((c) => c.type === 'text').map((c) => c.text).join('');
    const ans = parseAnswer(out); wait.remove();
    claude.history.push({ role: 'user', content: text }, { role: 'assistant', content: out });
    const m = addMsg('bot', ans.reply || '(χωρίς απάντηση)');
    const nEdits = (ans.edits || []).length; const nFmt = (ans.format || []).length;
    if (nEdits || nFmt || ans.sheet) {
      claude.pending = ans;
      m.insertAdjacentHTML('beforeend', `<div class="claude-act"><small>${[ans.sheet && `νέο φύλλο «${esc(ans.sheet)}»`, nEdits && `${nEdits} ${nEdits === 1 ? 'κελί' : 'κελιά'}`, nFmt && `${nFmt} ${nFmt === 1 ? 'μορφοποίηση' : 'μορφοποιήσεις'}`].filter(Boolean).join(' · ')}${nEdits ? ': ' + esc(ans.edits.slice(0, 4).map((e) => `${e.cell} = ${String(e.value).slice(0, 24)}`).join(', ')) + (nEdits > 4 ? '…' : '') : ''}</small><div><button class="pbtn primary sm" data-a="apply">Εφαρμογή</button> <button class="pbtn sm" data-a="discard">Απόρριψη</button></div></div>`);
    }
  } catch (e) { wait.remove(); if (e.name !== 'AbortError') addMsg('err', e.message || String(e)); }
  finally { claude.busy = null; }
}
function parseAnswer(t) {
  const s = t.indexOf('{'); const e = t.lastIndexOf('}');
  if (s >= 0 && e > s) { try { const j = JSON.parse(t.slice(s, e + 1)); return { reply: String(j.reply || ''), edits: Array.isArray(j.edits) ? j.edits.slice(0, 2000) : [], format: Array.isArray(j.format) ? j.format.slice(0, 200) : [], sheet: j.sheet ? String(j.sheet).slice(0, 31) : '' }; } catch { /* */ } }
  return { reply: t, edits: [], format: [] };
}
function applyPending(msgEl) {
  const ans = claude.pending; if (!ans) return; if (S.doc.readOnly) return S.doc.onBlocked();
  let si = S.si;
  if (ans.sheet) {
    const ex = S.wb.sheetIndex(ans.sheet);
    if (ex >= 0) si = ex; else { S.doc.structural('Claude: νέο φύλλο', () => { S.wb.addSheet(ans.sheet.replace(/[\\/?*[\]:]/g, ' ')); }); si = S.wb.sheets.length - 1; }
  }
  const sh = S.wb.sheets[si]; let n = 0;
  S.doc.change('Claude', () => {
    for (const e of ans.edits || []) { const a = parseA1(String(e.cell || '').replace(/^.*!/, '').toUpperCase()); if (!a) continue; S.doc.input(si, a.r, a.c, e.value == null ? '' : String(e.value)); n++; }
    for (const f of ans.format || []) {
      const g = parseRange(String(f.range || '').replace(/^.*!/, '').toUpperCase()); if (!g) continue;
      const patch = {}; const font = {};
      if (f.bold != null) font.b = !!f.bold || null; if (f.italic != null) font.i = !!f.italic || null; if (/^#[0-9a-f]{6}$/i.test(f.color || '')) font.color = f.color; if (Object.keys(font).length) patch.font = font;
      if (/^#[0-9a-f]{6}$/i.test(f.fill || '')) patch.fill = { color: f.fill };
      if (f.numFmt) patch.numFmt = String(f.numFmt);
      if (f.align || f.wrap != null) patch.align = { ...(f.align ? { h: f.align } : {}), ...(f.wrap != null ? { wrap: !!f.wrap || null } : {}) };
      const map = new Map(); const r2 = Math.min(g.r2, g.r1 + 2000); const c2 = Math.min(g.c2, g.c1 + 100);
      for (let r = g.r1; r <= r2; r++) for (let c = g.c1; c <= c2; c++) { const old = styleIndexAt(sh, r, c); if (!map.has(old)) map.set(old, intern(S.wb, merge(S.wb.styles[old] || {}, patch))); S.doc.styleCell(si, r, c, map.get(old)); }
    }
  });
  claude.pending = null; msgEl?.querySelector('.claude-act')?.remove();
  addMsg('bot', `Εφαρμόστηκε (${n} ${n === 1 ? 'κελί' : 'κελιά'}). Αναίρεση με Ctrl+Z.`);
  (async () => { if (si !== S.si) { const { activateSheet } = await import('./sheets.js'); activateSheet(si); } const first = (ans.edits || [])[0]; const a = first && parseA1(String(first.cell || '').replace(/^.*!/, '').toUpperCase()); if (a) selectCell(a.r, a.c); emit('changed'); render(); })();
}

/* =================== Ζουμ =================== */
async function zoomDialog() {
  const cur = Math.round(S.zoom * 100); const opts = [200, 100, 75, 50, 25];
  const r = await dialog({ title: 'Ζουμ', body: `<div class="zoom-opts">${opts.map((z) => `<label class="rad"><input type="radio" name="z" value="${z}"${z === cur ? ' checked' : ''}> ${z}%</label>`).join('')}<label class="rad"><input type="radio" name="z" value="fit"> Προσαρμογή στην επιλογή</label><label class="rad"><input type="radio" name="z" value="custom"${opts.includes(cur) ? '' : ' checked'}> Προσαρμογή: <input name="pct" type="number" min="10" max="400" value="${cur}" style="width:70px;height:26px"> %</label></div>` });
  if (!r) return; if (r.z === 'fit') return commands.zoomSel();
  const v = r.z === 'custom' ? +r.pct : +r.z; if (v >= 10 && v <= 400) emit('zoomBy', v / 100 - S.zoom);
}

/* =================== εκκίνηση =================== */
export function initSuite() {
  initClaudeKey({ legacy: store.get('claudeKey', ''), clearLegacy: () => store.set('claudeKey', '') });
  onClaudeKey(() => refreshClaude());
  commands.claudeKey = () => showClaudeKey();
  initAutoSave(); refreshUser(); initCommentsPane();
  setCollapsed(!!store.get('ribbonCollapsed', false));
  $('#tabs').addEventListener('click', (e) => { const t = e.target.closest('[data-tab]'); if (t && t.dataset.tab !== 'file' && document.body.classList.contains('ribbon-collapsed')) setCollapsed(false); });
  document.addEventListener('keydown', (e) => {
    if (e.ctrlKey && e.key === 'F1') { e.preventDefault(); setCollapsed(!document.body.classList.contains('ribbon-collapsed')); }
    if (e.altKey && !e.ctrlKey && (e.key === 'q' || e.key === 'Q' || e.code === 'KeyQ')) { e.preventDefault(); tellMe(); }
  }, true);
  const syncView = () => { $('#stNormal')?.classList.toggle('on', !S.breakPreview); $('#stBreak')?.classList.toggle('on', !!S.breakPreview); };
  on('sheetChanged', syncView); syncView();
  const vb = commands.viewBreakPreview; const vn = commands.viewNormal;
  if (vb) commands.viewBreakPreview = () => { vb(); syncView(); }; if (vn) commands.viewNormal = () => { vn(); syncView(); };
  applyMode();
}
Object.assign(commands, {
  tellMe, claudePane: () => openClaude(), commentsPane: openComments, zoomDialog,
  toggleRibbon: () => setCollapsed(!document.body.classList.contains('ribbon-collapsed')),
  formatCellsFont: () => commands.formatCells('font'), formatCellsAlign: () => commands.formatCells('align'), formatCellsNumber: () => commands.formatCells('number'),
  feedback: () => openUrl('https://github.com/vasileiostripolidis/suite-releases/issues/new?title=' + encodeURIComponent('[XLS] ')),
  setMode,
});
void key; void quoteSheet; void selectRange; void userName;
