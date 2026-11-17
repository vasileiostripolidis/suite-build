// Βοηθός Claude.
// • Ροή απάντησης (streaming) με μηνύματα προόδου.
// • Προεπισκόπηση με «Διατήρηση / Επανάληψη / Απόρριψη» και πεδίο βελτίωσης πριν εφαρμοστεί μια αλλαγή.
// • «Μόνο συνομιλία» ή «Να επιτρέπεται η επεξεργασία».
// • Παραπομπές [¶n] σε συγκεκριμένες παραγράφους του εγγράφου (με κλικ μεταφέρεσαι εκεί).
// • Ενέργειες πέρα από το κείμενο: σχόλια, διάταξη σελίδας (περιθώρια, προσανατολισμός, στήλες), κεφαλίδα/υποσέλιδο, αριθμοί σελίδας,
//   πίνακας περιεχομένων, ημερομηνία, συμπλήρωση στοιχείων ελέγχου περιεχομένου.
// • Αναφορά σε αρχεία του υπολογιστή με «/», συμβουλές γραφής ως κάρτες, AI στα σχόλια, εικόνες ως SVG, απομαγνητοφωνήσεις → έγγραφο.
import { DOMSerializer } from '@tiptap/pm/model';
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, setDirty, toast } from '../app/ui.js';
import { layoutPageBreaks, setColumns } from '../editor/layout.js';
import { addComment, listComments, updateComment } from '../editor/comments.js';
import * as P from '../core/platform.js';
import { claudeKeyNow, initClaudeKey, mountClaudeKey, claudeKeyStyles, onClaudeKey } from '../../../../shared/js/claudekey.js';

/* ---------- Claude ---------- */
const claude = { history: [], attachments: [], last: null, busy: null };
function claudeKey() { return claudeKeyNow(); } // κοινό για όλη τη σουίτα
export const claudeEnabled = () => !store.get('claudeDisabled', false);
export function refreshClaudePane() { $('#claudeSetup').hidden = !!claudeKey(); $('#claudeChat').style.display = claudeKey() ? '' : 'none'; if (claudeKey()) $('#claudeKeyMgr').hidden = true; }
/** Άνοιγμα της διαχείρισης κλειδιού (αλλαγή/έλεγχος/αποσύνδεση) μέσα στο παράθυρο του Claude. */
export function showClaudeKey(edit = false) { const p = $('#claudePane'); p.hidden = false; refreshClaudePane(); if (claudeKey()) { const m = $('#claudeKeyMgr'); m.hidden = edit ? false : !m.hidden; if (edit) keyCards.mgr?.edit(); } }
const keyCards = {};
function addMsg(cls, text, html = false) {
  const d = document.createElement('div'); d.className = 'cmsg ' + cls; if (html) d.innerHTML = text; else d.textContent = text;
  $('#claudeMsgs').appendChild(d); $('#claudeMsgs').scrollTop = 1e9; return d;
}
const model = () => store.get('claudeModel', 'claude-sonnet-5-5');
async function apiError(res) {
  const data = await res.json().catch(() => ({})); const m = data?.error?.message || res.statusText;
  if (res.status === 401) { setTimeout(() => showClaudeKey(true), 0); return new Error('Το κλειδί API δεν γίνεται δεκτό από την Anthropic. Βάλε το σωστό κλειδί στο πεδίο που άνοιξε.'); }
  if (res.status === 429) return new Error('Πολλά αιτήματα ή εξαντλήθηκε το όριο. Δοκίμασε σε λίγο.');
  return new Error(`Σφάλμα από το Claude (${res.status}): ${m}`);
}
function needKey() {
  if (!claudeEnabled()) throw new Error('Ο βοηθός Claude έχει απενεργοποιηθεί από τις Επιλογές.');
  const key = claudeKey(); if (!key) { $('#claudePane').hidden = false; refreshClaudePane(); throw new Error('Πρόσθεσε πρώτα το κλειδί API του Claude.'); }
  return key;
}
const headers = (key) => ({ 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' });
export async function callClaude(system, messages, maxTokens = 8000) {
  const key = needKey();
  const res = await fetch('https://api.anthropic.com/v1/messages', { method: 'POST', headers: headers(key), body: JSON.stringify({ model: model(), max_tokens: maxTokens, system, messages }) });
  if (!res.ok) throw await apiError(res);
  const data = await res.json().catch(() => ({}));
  return (data.content || []).filter((c) => c.type === 'text').map((c) => c.text).join('');
}
/** Πλήρης κλήση (με εργαλεία, π.χ. αναζήτηση στο web): επιστρέφει όλη την απάντηση. */
export async function callClaudeRaw(body, signal) {
  const key = needKey();
  const res = await fetch('https://api.anthropic.com/v1/messages', { method: 'POST', headers: headers(key), signal, body: JSON.stringify({ model: model(), max_tokens: 8000, ...body }) });
  if (!res.ok) throw await apiError(res);
  return res.json();
}
/** Κλήση με ροή (SSE): καλεί onText(όλο_το_κείμενο_μέχρι_τώρα) καθώς φτάνει η απάντηση. */
export async function streamClaude(system, messages, onText, maxTokens = 8000, signal) {
  const key = needKey();
  const res = await fetch('https://api.anthropic.com/v1/messages', { method: 'POST', headers: headers(key), signal, body: JSON.stringify({ model: model(), max_tokens: maxTokens, system, messages, stream: true }) });
  if (!res.ok) throw await apiError(res);
  if (!res.body?.getReader) { const d = await res.json(); const t = (d.content || []).map((c) => c.text || '').join(''); onText(t); return t; }
  const rd = res.body.getReader(); const dec = new TextDecoder(); let buf = ''; let out = '';
  for (;;) {
    const { value, done } = await rd.read(); if (done) break; buf += dec.decode(value, { stream: true });
    let i; while ((i = buf.indexOf('\n\n')) >= 0) { const ev = buf.slice(0, i); buf = buf.slice(i + 2); const line = ev.split('\n').find((l) => l.startsWith('data:')); if (!line) continue; try { const j = JSON.parse(line.slice(5)); if (j.type === 'content_block_delta' && j.delta?.text) { out += j.delta.text; onText(out); } if (j.type === 'error') throw new Error(j.error?.message || 'Σφάλμα ροής'); } catch (e) { if (e.message && !/JSON/.test(e.message)) throw e; } }
  }
  return out;
}

const CLAUDE_SYSTEM = `Είσαι ο βοηθός γραφής μέσα στο «DOC», έναν επεξεργαστή κειμένου. Απαντάς στα ελληνικά (εκτός αν ζητηθεί άλλη γλώσσα).
Λαμβάνεις το αίτημα του χρήστη, το επιλεγμένο κείμενο (αν υπάρχει) ως HTML και ολόκληρο το έγγραφο ως HTML, όπου κάθε μπλοκ έχει data-p="n" (αριθμός παραγράφου).
Απάντησε ΜΟΝΟ με ένα αντικείμενο JSON, χωρίς τίποτα άλλο, με τη μορφή:
{"reply": "εξήγηση προς τον χρήστη", "action": "none" | "replace_selection" | "replace_document" | "insert_at_cursor", "html": "νέο περιεχόμενο σε HTML ή κενό", "ops": []}
Στο reply, όταν αναφέρεσαι σε σημεία του εγγράφου, βάλε παραπομπές της μορφής [¶n] (π.χ. «όπως λέει η εισαγωγή [¶3]»).
Κανόνες για το html: μόνο <p>, <h1>-<h4>, <strong>, <em>, <u>, <s>, <ul>, <ol>, <li>, <blockquote>, <table>, <tr>, <td>, <th>, <a>, <br>, <span style="color:..;font-size:..pt">, <mark>. Κράτα την υπάρχουσα μορφοποίηση. Μην αντιγράφεις τα data-p.
- Αλλαγή στο επιλεγμένο κείμενο → "replace_selection" με το νέο HTML μόνο του επιλεγμένου τμήματος.
- Αλλαγή σε όλο το έγγραφο → "replace_document" με ολόκληρο το νέο έγγραφο.
- Νέο κείμενο → "insert_at_cursor". Απλή ερώτηση → "none".
Το "ops" είναι λίστα πρόσθετων ενεργειών (προαιρετικά):
{"op":"comment","quote":"ακριβές απόσπασμα από το έγγραφο","text":"σχόλιο"} — προσθήκη σχολίου
{"op":"reply_comment","id":"αναγνωριστικό σχολίου","text":"απάντηση"} / {"op":"resolve_comment","id":"..."}
{"op":"margins","value":"normal|narrow|moderate|wide"} / {"op":"orientation","value":"portrait|landscape"} / {"op":"columns","value":1-3} / {"op":"page_size","value":"A4|A5|A3|Letter|Legal"}
{"op":"header","text":"κείμενο κεφαλίδας"} / {"op":"footer","text":"κείμενο υποσέλιδου"} / {"op":"page_numbers"} / {"op":"toc"} / {"op":"date"}
{"op":"fill_control","title":"τίτλος ή ετικέτα στοιχείου ελέγχου","value":"τιμή"} — συμπλήρωση στοιχείων ελέγχου περιεχομένου (φόρμες/πρότυπα)`;

/** HTML του εγγράφου με data-p σε κάθε μπλοκ ανώτατου επιπέδου. */
function numberedDocHtml() {
  const ser = DOMSerializer.fromSchema(editor.schema); const div = document.createElement('div'); let n = 0;
  editor.state.doc.forEach((node) => { const el = ser.serializeNode(node); if (el.nodeType === 1) el.setAttribute('data-p', String(++n)); div.appendChild(el); });
  return div.innerHTML;
}
function blockPos(n) { let k = 0; let at = null; editor.state.doc.forEach((node, pos) => { if (++k === n) at = pos; }); return at; }
function linkCitations(el) {
  el.innerHTML = el.innerHTML.replace(/\[¶\s?(\d+)\]/g, (m, n) => `<a href="#" class="cite-p" data-p="${n}" title="Μετάβαση στην παράγραφο ${n}">[${n}]</a>`);
  el.querySelectorAll('.cite-p').forEach((a) => a.addEventListener('click', (e) => { e.preventDefault(); const pos = blockPos(+a.dataset.p); if (pos == null) return; editor.chain().focus().setTextSelection(pos + 1).scrollIntoView().run(); const dom = editor.view.nodeDOM(pos); dom?.classList?.add('flash-cite'); setTimeout(() => dom?.classList?.remove('flash-cite'), 1600); }));
}
function findQuote(q) {
  if (!q) return null; let res = null;
  editor.state.doc.descendants((n, pos) => { if (res || !n.isTextblock) return !res; const t = n.textContent; const i = t.indexOf(q); if (i >= 0) { let off = 0; let from = null; let to = null; n.forEach((ch, o) => { if (ch.isText) { const s = off; const e = off + ch.text.length; if (from == null && i >= s && i < e) from = pos + 1 + o + (i - s); if (to == null && i + q.length > s && i + q.length <= e) to = pos + 1 + o + (i + q.length - s); off = e; } else off += 1; }); if (from != null && to != null) res = { from, to }; } return !res; });
  return res;
}

/* ---------- εφαρμογή ενεργειών ---------- */
async function applyOps(ops = []) {
  const done = [];
  for (const o of ops) {
    try {
      if (o.op === 'comment') { const r = findQuote(o.quote); if (r) { editor.chain().setTextSelection(r).run(); addComment(editor, o.text || '', 'Claude'); done.push('σχόλιο'); } }
      else if (o.op === 'reply_comment') { const c = listComments(editor.state.doc).find((x) => x.id === o.id); if (c) { updateComment(editor, c.id, { replies: [...(c.replies || []), { author: 'Claude', date: new Date().toISOString(), text: o.text }] }); done.push('απάντηση σε σχόλιο'); } }
      else if (o.op === 'resolve_comment') { updateComment(editor, o.id, { resolved: true }); done.push('επίλυση σχολίου'); }
      else if (o.op === 'margins') { (await import('./page.js')).changeLayout({ margins: o.value }); done.push('περιθώρια'); }
      else if (o.op === 'orientation') { (await import('./page.js')).changeLayout({ orientation: o.value }); done.push('προσανατολισμός'); }
      else if (o.op === 'page_size') { (await import('./page.js')).changeLayout({ size: o.value }); done.push('μέγεθος σελίδας'); }
      else if (o.op === 'columns') { setColumns(editor, Math.max(1, Math.min(3, +o.value || 1))); done.push('στήλες'); }
      else if (o.op === 'header' || o.op === 'footer') { state.page[o.op] = { left: o.text || '', right: (state.page[o.op] || {}).right || '' }; (await import('./page.js')).applyPage(); done.push(o.op === 'header' ? 'κεφαλίδα' : 'υποσέλιδο'); }
      else if (o.op === 'page_numbers') { state.page.footer = { ...(state.page.footer || {}), right: 'Σελίδα {page} από {total}' }; (await import('./page.js')).applyPage(); done.push('αριθμοί σελίδας'); }
      else if (o.op === 'toc') { editor.chain().focus().insertContentAt(0, { type: 'toc' }).run(); done.push('πίνακας περιεχομένων'); }
      else if (o.op === 'date') { editor.chain().focus().insertContent(new Date().toLocaleDateString('el-GR', { day: 'numeric', month: 'long', year: 'numeric' })).run(); done.push('ημερομηνία'); }
      else if (o.op === 'fill_control') {
        const tr = editor.state.tr; let k = 0; const key = String(o.title || '').toLowerCase();
        editor.state.doc.descendants((n, pos) => { if (n.type.name === 'contentControl' && ((n.attrs.cc.title || '').toLowerCase() === key || (n.attrs.cc.tag || '').toLowerCase() === key)) { const cc = n.attrs.cc; tr.setNodeMarkup(pos, undefined, { cc: { ...cc, ...(cc.type === 'checkbox' ? { checked: /^(1|true|ναι|yes|x)$/i.test(String(o.value)) } : cc.type === 'date' ? { value: new Date(o.value).toISOString?.() || o.value } : { value: String(o.value ?? '') }) } }); k++; } return true; });
        if (k) { tr.setMeta('ccForce', true); editor.view.dispatch(tr); done.push('συμπλήρωση πεδίου'); }
      }
    } catch (e) { console.warn('op', o, e); }
  }
  if (done.length) setDirty(true);
  return done;
}
function applyEdit(obj, ctx) {
  const tc = editor.storage.trackChanges; const wasTc = tc.enabled;
  if (store.get('claudeTrack', false)) tc.enabled = true;
  if (obj.action === 'replace_selection' && !ctx.empty) editor.chain().focus().insertContentAt({ from: ctx.from, to: ctx.to }, obj.html).run();
  else if (obj.action === 'replace_document') editor.chain().focus().selectAll().insertContent(obj.html).run();
  else editor.chain().focus().insertContentAt(ctx.to, obj.html).run();
  tc.enabled = wasTc; layoutPageBreaks(editor);
}

/* ---------- αποστολή ---------- */
function mode() { return store.get('claudeMode', 'edit'); }
async function agentSend(prompt) {
  const { agentDocHtml, applyAgentEdits, AGENT_SYSTEM } = await import('./agent.js');
  addMsg('me', prompt); const prog = addMsg('bot thinking', 'Ο πράκτορας ξεκινά…');
  $('#claudeSendBtn').disabled = true; const ac = new AbortController(); claude.busy = ac; $('#claudeStop').hidden = false;
  const tc = editor.storage.trackChanges; const wasTc = tc.enabled; if (store.get('claudeTrack', false)) tc.enabled = true;
  const conv = []; let steps = 0; let total = 0;
  try {
    for (let step = 1; step <= 6; step++) {
      const { html, keep } = agentDocHtml();
      const comments = listComments(editor.state.doc).map((c) => `- id=${c.id}: ${c.text}`).join('\n');
      const user = step === 1 ? `Εργασία: ${prompt}\n\nΈγγραφο:\n${html}${comments ? `\n\nΣχόλια:\n${comments}` : ''}` : `Βήμα ${step}. Το έγγραφο μετά τις αλλαγές σου:\n${html}\nΣυνέχισε την εργασία ή απάντησε με "continue": false αν τελείωσε.`;
      conv.push({ role: 'user', content: user });
      prog.textContent = `Βήμα ${step}: σκέφτομαι…`;
      const out = await streamClaude(AGENT_SYSTEM, conv.slice(-6), (t) => { prog.textContent = `Βήμα ${step}: γράφω… (${t.length.toLocaleString('el-GR')} χαρακτήρες)`; }, 16000, ac.signal);
      let obj; try { obj = JSON.parse(out.slice(out.indexOf('{'), out.lastIndexOf('}') + 1)); } catch { obj = { reply: out, edits: [], continue: false }; }
      conv.push({ role: 'assistant', content: out });
      const n = applyAgentEdits(Array.isArray(obj.edits) ? obj.edits : [], keep); total += n;
      const done = await applyOps(Array.isArray(obj.ops) ? obj.ops : []);
      steps = step;
      const m = addMsg('bot', `Βήμα ${step}: ${obj.reply || 'Έγινε.'}`); linkCitations(m);
      if (n || done.length) appliedNote(m, [...(n ? [`${n} αλλαγές μπλοκ`] : []), ...done]);
      if (!obj.continue) break;
    }
    prog.remove();
    addMsg('bot', `✓ Ο πράκτορας ολοκλήρωσε σε ${steps} ${steps === 1 ? 'βήμα' : 'βήματα'} (${total} αλλαγές). Τα ειδικά στοιχεία του εγγράφου διατηρήθηκαν. Ctrl+Z για αναίρεση κάθε βήματος.`);
    claude.history.push({ role: 'user', content: prompt }, { role: 'assistant', content: `Ολοκληρώθηκε η εργασία σε ${steps} βήματα.` });
  } catch (e) { prog.remove(); addMsg('err', e.name === 'AbortError' ? 'Διακόπηκε.' : (e.message || String(e))); }
  finally { tc.enabled = wasTc; $('#claudeSendBtn').disabled = false; claude.busy = null; $('#claudeStop').hidden = true; }
}
async function claudeSend(promptText, extra = {}) {
  const prompt = (promptText ?? $('#claudePrompt').value).trim(); if (!prompt) return;
  if (mode() === 'agent' && !extra.silent) { if (promptText == null) $('#claudePrompt').value = ''; return agentSend(prompt); }
  if (promptText == null) $('#claudePrompt').value = '';
  if (!extra.silent) addMsg('me', prompt + (claude.attachments.length ? `\n📎 ${claude.attachments.map((a) => a.name).join(', ')}` : ''));
  const prog = addMsg('bot thinking', 'Διαβάζω το έγγραφο…');
  const { from, to, empty } = extra.ctx || editor.state.selection;
  let scope = $('#claudeScope').value; if (scope === 'auto') scope = empty ? 'document' : 'selection';
  const selHtml = !empty ? (() => { const div = document.createElement('div'); div.appendChild(DOMSerializer.fromSchema(editor.schema).serializeFragment(editor.state.doc.slice(from, to).content)); return div.innerHTML; })() : '';
  const comments = listComments(editor.state.doc).map((c) => `- id=${c.id} (${c.author}${c.resolved ? ', επιλυμένο' : ''}) στο «${editor.state.doc.textBetween(c.from, c.to, ' ').slice(0, 80)}»: ${c.text}${(c.replies || []).map((r) => ` | ↳ ${r.author}: ${r.text}`).join('')}`).join('\n');
  const ccs = []; editor.state.doc.descendants((n) => { if (n.type.name === 'contentControl') ccs.push(`- «${n.attrs.cc.title || n.attrs.cc.tag || n.attrs.cc.type}» (${n.attrs.cc.type}${n.attrs.cc.items ? ': ' + n.attrs.cc.items.map((i) => i.t).join('/') : ''})`); return true; });
  const att = claude.attachments.map((a) => `\n\n--- Αρχείο αναφοράς «${a.name}» ---\n${a.text.slice(0, 60000)}`).join('');
  const user = `Αίτημα: ${prompt}\n\nΛειτουργία: ${mode() === 'chat' ? 'ΜΟΝΟ ΣΥΝΟΜΙΛΙΑ — μην αλλάξεις το έγγραφο (action "none", χωρίς ops)' : 'επιτρέπεται η επεξεργασία'}\nΕμβέλεια: ${scope === 'selection' ? 'μόνο το επιλεγμένο κείμενο' : 'ολόκληρο το έγγραφο'}\n\nΕπιλεγμένο κείμενο:\n${selHtml || '(καμία επιλογή)'}\n\nΣχόλια στο έγγραφο:\n${comments || '(κανένα)'}\n\nΣτοιχεία ελέγχου περιεχομένου:\n${ccs.join('\n') || '(κανένα)'}${att}\n\nΈγγραφο (HTML):\n${numberedDocHtml().slice(0, 120000)}`;
  const msgs = [...claude.history.slice(-6), { role: 'user', content: user }];
  $('#claudeSendBtn').disabled = true; const ac = new AbortController(); claude.busy = ac; $('#claudeStop').hidden = false;
  claude.last = { prompt, extra: { ...extra, ctx: { from, to, empty } } };
  try {
    let lastShown = 0;
    const out = await streamClaude(CLAUDE_SYSTEM, msgs, (t) => {
      if (t.length - lastShown < 40) return; lastShown = t.length;
      const r = (t.match(/"reply"\s*:\s*"((?:[^"\\]|\\.)*)/) || [])[1];
      prog.textContent = r ? r.replace(/\\n/g, '\n').replace(/\\"/g, '"') + ' …' : (/"html"/.test(t) ? `Γράφω το νέο κείμενο… (${t.length.toLocaleString('el-GR')} χαρακτήρες)` : 'Σκέφτομαι…');
      if (/"html"/.test(t)) prog.dataset.writing = `Γράφω… ${t.length.toLocaleString('el-GR')} χαρακτήρες`;
    }, 8000, ac.signal);
    prog.remove();
    let obj; try { obj = JSON.parse(out.slice(out.indexOf('{'), out.lastIndexOf('}') + 1)); } catch { obj = { reply: out, action: 'none' }; }
    if (mode() === 'chat') { obj.action = 'none'; obj.ops = []; }
    const m = addMsg('bot', obj.reply || 'Έγινε.'); linkCitations(m);
    claude.history.push({ role: 'user', content: prompt }, { role: 'assistant', content: obj.reply || '' });
    const hasEdit = obj.html && obj.action && obj.action !== 'none'; const ops = Array.isArray(obj.ops) ? obj.ops : [];
    if (hasEdit || ops.length) {
      if (store.get('claudePreview', true)) previewCard(m, obj, ops, { from, to, empty });
      else { if (hasEdit) applyEdit(obj, { from, to, empty }); const d = await applyOps(ops); appliedNote(m, d); }
    }
  } catch (e) { prog.remove(); if (e.name === 'AbortError') addMsg('err', 'Διακόπηκε.'); else addMsg('err', e.message || String(e)); }
  finally { $('#claudeSendBtn').disabled = false; claude.busy = null; $('#claudeStop').hidden = true; claude.attachments = []; renderAttachments(); }
}
function appliedNote(m, done = []) { const a = document.createElement('span'); a.className = 'applied'; a.textContent = '✓ Εφαρμόστηκε' + (done.length ? ` (${done.join(', ')})` : '') + ' — Ctrl+Z για αναίρεση'; m.appendChild(a); }
function previewCard(m, obj, ops, ctx) {
  const card = document.createElement('div'); card.className = 'ai-preview';
  const what = { replace_selection: 'Αντικατάσταση επιλογής', replace_document: 'Νέο περιεχόμενο εγγράφου', insert_at_cursor: 'Εισαγωγή στη θέση του δρομέα' }[obj.action] || '';
  card.innerHTML = `${obj.html && obj.action !== 'none' ? `<div class="ai-what">${what}</div><div class="ai-html"></div>` : ''}${ops.length ? `<div class="ai-what">Ενέργειες: ${ops.map((o) => escHtml(o.op)).join(', ')}</div>` : ''}
    <div class="ai-acts"><button class="pill sm primary" data-ai-act="keep">Διατήρηση</button><button class="pill sm" data-ai-act="retry">Επανάληψη</button><button class="pill sm" data-ai-act="discard">Απόρριψη</button></div>
    <div class="ai-refine"><input type="text" placeholder="Βελτίωση: π.χ. «πιο σύντομο», «πιο φιλικό ύφος»…"><button class="pill sm" data-ai-act="refine">↻</button></div>`;
  if (card.querySelector('.ai-html')) card.querySelector('.ai-html').innerHTML = obj.html;
  m.appendChild(card); $('#claudeMsgs').scrollTop = 1e9;
  card.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-ai-act]'); if (!b) return; const act = b.dataset.aiAct;
    if (act === 'keep') { if (obj.html && obj.action !== 'none') applyEdit(obj, ctx); const d = await applyOps(ops); card.remove(); appliedNote(m, d); }
    if (act === 'discard') { card.remove(); const a = document.createElement('span'); a.className = 'applied muted'; a.textContent = 'Απορρίφθηκε.'; m.appendChild(a); }
    if (act === 'retry') { card.remove(); claudeSend(claude.last.prompt, { ...claude.last.extra, silent: true }); }
    if (act === 'refine') { const v = card.querySelector('.ai-refine input').value.trim(); if (!v) return; card.remove(); claudeSend(`${claude.last.prompt}\n\nΒελτίωση της πρότασής σου: ${v}`, { ...claude.last.extra }); }
  });
  card.querySelector('.ai-refine input').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); card.querySelector('[data-ai-act="refine"]').click(); } });
}

/* ---------- αρχεία αναφοράς με «/» ---------- */
async function fileText(f) {
  const ext = f.name.split('.').pop().toLowerCase();
  if (['docx', 'docm', 'dotx'].includes(ext)) { const { docxToHtml } = await import('../io/docx-import.js'); const { html } = await docxToHtml(f.data); const d = document.createElement('div'); d.innerHTML = html; return d.innerText; }
  if (['html', 'htm'].includes(ext)) { const d = new DOMParser().parseFromString(new TextDecoder().decode(f.data), 'text/html'); return d.body.innerText; }
  if (['txt', 'md', 'csv', 'json', 'srt', 'vtt', 'rtf', 'xml'].includes(ext)) return new TextDecoder().decode(f.data);
  throw new Error('Υποστηρίζονται αρχεία .docx, .txt, .md, .html, .csv, .srt/.vtt.');
}
async function attachFile() {
  const f = await P.openFile(); if (!f) return;
  try { claude.attachments.push({ name: f.name, text: await fileText(f) }); renderAttachments(); } catch (e) { toast(escHtml(e.message), null, true); }
}
function renderAttachments() {
  let box = $('#claudeAtt'); if (!box) { $('#claudePrompt').insertAdjacentHTML('beforebegin', '<div id="claudeAtt" class="claude-att"></div>'); box = $('#claudeAtt'); }
  box.innerHTML = claude.attachments.map((a, i) => `<span class="att-chip">📎 ${escHtml(a.name)} <button data-att-x="${i}" title="Αφαίρεση">×</button></span>`).join('');
  box.querySelectorAll('[data-att-x]').forEach((b) => { b.onclick = () => { claude.attachments.splice(+b.dataset.attX, 1); renderAttachments(); }; });
}

/* ---------- συμβουλές γραφής (κάρτες) ---------- */
async function coaching() {
  $('#claudePane').hidden = false; refreshClaudePane();
  const prog = addMsg('bot thinking', 'Διαβάζω το κείμενο για συμβουλές…');
  try {
    const { from, to, empty } = editor.state.selection;
    const text = empty ? editor.getText() : editor.state.doc.textBetween(from, to, '\n');
    const out = await callClaude('Είσαι επιμελητής κειμένων. Δίνεις συγκεκριμένες συμβουλές γραφής στα ελληνικά. Απάντησε ΜΟΝΟ με JSON: {"tips":[{"quote":"ακριβές απόσπασμα (έως 120 χαρακτήρες) όπως είναι στο κείμενο","issue":"σύντομο πρόβλημα","why":"γιατί","replacement":"προτεινόμενη αντικατάσταση του αποσπάσματος"}]} με έως 8 συμβουλές για σαφήνεια, συνοχή, ύφος, ροή και λάθη.', [{ role: 'user', content: text.slice(0, 60000) }], 4000);
    prog.remove(); let tips = []; try { tips = JSON.parse(out.slice(out.indexOf('{'), out.lastIndexOf('}') + 1)).tips || []; } catch { /* */ }
    if (!tips.length) return addMsg('bot', 'Δεν βρήκα κάτι σημαντικό να προτείνω. 👍');
    const m = addMsg('bot', `Βρήκα ${tips.length} συμβουλές:`);
    for (const t of tips) {
      const c = document.createElement('div'); c.className = 'coach-card';
      c.innerHTML = '<div class="cc-issue"></div><div class="cc-quote"></div><div class="cc-why muted small"></div><div class="cc-rep"></div><div class="ai-acts"><button class="pill sm primary" data-co="apply">Εφαρμογή</button><button class="pill sm" data-co="show">Εμφάνιση</button><button class="pill sm" data-co="skip">Παράβλεψη</button></div>';
      c.querySelector('.cc-issue').textContent = t.issue || ''; c.querySelector('.cc-quote').textContent = '«' + (t.quote || '') + '»'; c.querySelector('.cc-why').textContent = t.why || ''; c.querySelector('.cc-rep').textContent = t.replacement ? '→ ' + t.replacement : '';
      c.addEventListener('click', (e) => {
        const b = e.target.closest('[data-co]'); if (!b) return; const r = findQuote(t.quote);
        if (b.dataset.co === 'show') { if (r) editor.chain().focus().setTextSelection(r).scrollIntoView().run(); else toast('Το απόσπασμα δεν βρέθηκε (ίσως άλλαξε).'); }
        if (b.dataset.co === 'apply') { if (!r) return toast('Το απόσπασμα δεν βρέθηκε (ίσως άλλαξε).'); editor.chain().focus().insertContentAt(r, t.replacement || '').run(); c.classList.add('done'); c.querySelector('.ai-acts').innerHTML = '<span class="applied">✓ Εφαρμόστηκε</span>'; }
        if (b.dataset.co === 'skip') c.remove();
      });
      m.appendChild(c);
    }
  } catch (e) { prog.remove(); addMsg('err', e.message || String(e)); }
}

/* ---------- AI στα σχόλια ---------- */
async function commentAi(id, kind, card) {
  const c = listComments(editor.state.doc).find((x) => x.id === id); if (!c) return;
  const quote = editor.state.doc.textBetween(c.from, c.to, ' '); const btn = card.querySelector(`[data-cai="${kind}"]`); if (btn) { btn.disabled = true; btn.textContent = '…'; }
  try {
    if (kind === 'reply') {
      const out = await callClaude('Γράφεις σύντομη, ευγενική και ουσιαστική απάντηση (1–3 προτάσεις) σε σχόλιο εγγράφου, στη γλώσσα του σχολίου. Επέστρεψε μόνο το κείμενο της απάντησης.', [{ role: 'user', content: `Κείμενο: «${quote}»\nΣχόλιο (${c.author}): ${c.text}\n${(c.replies || []).map((r) => `Απάντηση (${r.author}): ${r.text}`).join('\n')}` }], 600);
      const ta = card.querySelector('.c-reply'); if (ta) { ta.value = out.trim(); ta.focus(); toast('Η πρόταση απάντησης μπήκε στο πεδίο· Ctrl+Enter για δημοσίευση.'); }
    } else {
      const { from, to } = c;
      const out = await callClaude('Αναθεωρείς ένα απόσπασμα κειμένου σύμφωνα με ένα σχόλιο. Επέστρεψε ΜΟΝΟ το νέο απόσπασμα ως απλό κείμενο, χωρίς εισαγωγικά ή εξηγήσεις.', [{ role: 'user', content: `Απόσπασμα: ${quote}\nΣχόλιο: ${c.text}\n${(c.replies || []).map((r) => `Απάντηση: ${r.text}`).join('\n')}` }], 2000);
      const nt = out.trim(); if (!nt) return;
      const r = await dialog('Εφαρμογή σχολίου', `<label>Τρέχον</label><div class="preview" style="display:block;text-align:left">${escHtml(quote)}</div><label>Πρόταση του Claude</label><textarea id="caNew" rows="5">${escHtml(nt)}</textarea>`, [{ label: 'Απόρριψη', value: 'cancel' }, { label: 'Διατήρηση και επίλυση σχολίου', value: 'ok', primary: true }]);
      if (r === 'ok') { const v = $('#caNew').value; const tc = editor.storage.trackChanges; const was = tc.enabled; if (store.get('claudeTrack', false)) tc.enabled = true; editor.chain().focus().insertContentAt({ from, to }, v).run(); tc.enabled = was; updateComment(editor, id, { resolved: true }); }
    }
  } catch (e) { toast(escHtml(e.message || String(e)), null, true); }
  finally { if (btn) { btn.disabled = false; btn.textContent = kind === 'reply' ? '✨ Πρόταση απάντησης' : '✨ Εφαρμογή σχολίου'; } }
}
function decorateComments() {
  if (!claudeEnabled()) return;
  $$('#commentList .ccard:not(.resolved)').forEach((card) => {
    if (card.querySelector('.c-ai')) return;
    card.insertAdjacentHTML('beforeend', '<div class="c-ai"><button class="pill sm" data-cai="reply">✨ Πρόταση απάντησης</button><button class="pill sm" data-cai="apply">✨ Εφαρμογή σχολίου</button></div>');
    card.querySelectorAll('[data-cai]').forEach((b) => b.addEventListener('click', (e) => { e.stopPropagation(); commentAi(card.dataset.cid, b.dataset.cai, card); }));
  });
}

/* ---------- εικόνα (SVG) και απομαγνητοφώνηση ---------- */
async function aiImage() {
  const r = await dialog('Δημιουργία εικόνας με το Claude', '<label>Περιγραφή</label><textarea id="aiImgP" rows="3" placeholder="π.χ. «απλό εικονίδιο με φάρο και θάλασσα, επίπεδα χρώματα»"></textarea><label>Στυλ</label><select id="aiImgS"><option>Επίπεδη εικονογράφηση</option><option>Διάγραμμα</option><option>Εικονίδιο</option><option>Γραμμικό σχέδιο</option><option>Πολύχρωμο αφηρημένο</option></select><p class="muted small">Το Claude σχεδιάζει διανυσματική εικόνα (SVG). Δεν δημιουργεί φωτογραφίες.</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Δημιουργία', value: 'ok', primary: true }]);
  if (r !== 'ok') return; const desc = $('#aiImgP').value.trim(); if (!desc) return; const style = $('#aiImgS').value;
  toast('Το Claude σχεδιάζει την εικόνα…');
  try {
    const out = await callClaude('Δημιουργείς μία αυτοτελή εικόνα SVG (viewBox, χωρίς εξωτερικούς πόρους, χωρίς script, χωρίς κείμενο εκτός αν ζητηθεί). Επέστρεψε ΜΟΝΟ τον κώδικα <svg>…</svg>.', [{ role: 'user', content: `Στυλ: ${style}. Περιγραφή: ${desc}` }], 8000);
    let svg = (out.match(/<svg[\s\S]*<\/svg>/) || [])[0]; if (!svg) throw new Error('Το Claude δεν επέστρεψε εικόνα.');
    svg = svg.replace(/<script[\s\S]*?<\/script>/gi, '').replace(/\son\w+="[^"]*"/gi, '').replace(/(href|xlink:href)="(?!#)[^"]*"/gi, '');
    if (!/xmlns=/.test(svg)) svg = svg.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
    const { svgToDataUrl } = await import('../graphics/svg.js');
    editor.chain().focus().insertContent({ type: 'image', attrs: { src: svgToDataUrl(svg), width: 360, alt: desc } }).run();
  } catch (e) { toast(escHtml(e.message || String(e)), null, true); }
}
async function transcriptToDoc() {
  const f = await P.openFile(); if (!f) return;
  let text; try { text = await fileText(f); } catch (e) { return toast(escHtml(e.message), null, true); }
  text = text.replace(/^\d+\s*$/gm, '').replace(/\d\d:\d\d:\d\d[.,]\d+\s*-->\s*\d\d:\d\d:\d\d[.,]\d+.*$/gm, '').replace(/^WEBVTT.*$/m, '');
  $('#claudePane').hidden = false; refreshClaudePane();
  claude.attachments.push({ name: f.name, text }); renderAttachments();
  claudeSend('Μετέτρεψε την απομαγνητοφώνηση/σημειώσεις του συνημμένου αρχείου σε δομημένο έγγραφο: τίτλος, σύνοψη, επικεφαλίδες ανά θέμα, βασικά σημεία σε κουκκίδες, αποφάσεις και επόμενα βήματα (με υπεύθυνους αν αναφέρονται). Εισαγωγή στη θέση του δρομέα.');
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  commands.claudePane = () => { if (!claudeEnabled()) return toast('Ο βοηθός Claude έχει απενεργοποιηθεί (Αρχείο → Επιλογές → Claude).'); const p = $('#claudePane'); p.hidden = !p.hidden; refreshClaudePane(); if (!p.hidden) setTimeout(() => $('#claudePrompt').focus(), 50); };
  // κλειδί API: κοινό για όλη τη σουίτα· κάρτα σύνδεσης στο παράθυρο, στη διαχείριση (κουμπί κλειδιού) και στις Επιλογές
  claudeKeyStyles();
  const kopts = { openUrl: (u) => P.openUrl(u), toast: (m) => toast(m), onDone: () => { refreshClaudePane(); setTimeout(() => $('#claudePrompt')?.focus(), 30); } };
  keyCards.setup = mountClaudeKey($('#claudeSetup'), kopts);
  keyCards.mgr = mountClaudeKey($('#claudeKeyMgr'), { ...kopts, onDone: () => { $('#claudeKeyMgr').hidden = true; } });
  if ($('#claudeKeyOpt')) keyCards.opt = mountClaudeKey($('#claudeKeyOpt'), { ...kopts, onDone: () => {} });
  onClaudeKey(() => refreshClaudePane());
  initClaudeKey({ legacy: store.get('claudeKey', ''), clearLegacy: () => store.set('claudeKey', '') });
  commands.saveClaudeKey = () => showClaudeKey(true);
  commands.claudeKey = () => showClaudeKey();
  commands.claudeOnSelection = () => { $('#miniBar').hidden = true; $('#claudePane').hidden = false; refreshClaudePane(); $('#claudeScope').value = 'selection'; $('#claudePrompt').focus(); };
  commands.claudeSend = () => claudeSend();
  $('#claudePrompt').addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); claudeSend(); }
    if (e.key === '/' && !$('#claudePrompt').value.trim()) { e.preventDefault(); attachFile(); }
  });
  $$('.claude-chips [data-ai]').forEach((b) => b.addEventListener('click', () => claudeSend(b.dataset.ai)));
  commands.claudeGetKey = () => P.openUrl('https://console.anthropic.com/settings/keys');
  commands.claudeTest = async () => { try { await callClaude('Απάντησε μόνο με: ΟΚ', [{ role: 'user', content: 'Δοκιμή' }], 20); toast('✓ Η σύνδεση με το Claude λειτουργεί.'); } catch (e) { toast(escHtml(e.message), null, true); } };
  // νέα στοιχεία στο παράθυρο
  $('.claude-chips')?.insertAdjacentHTML('beforeend', '<button data-cl="coach">Συμβουλές γραφής</button><button data-cl="image">Εικόνα (SVG)</button><button data-cl="transcript">Απομαγνητοφώνηση → έγγραφο</button><button data-cl="summaryCite">Περίληψη με παραπομπές</button>');
  $('.claude-chips')?.addEventListener('click', (e) => { const b = e.target.closest('[data-cl]'); if (!b) return; ({ coach: coaching, image: aiImage, transcript: transcriptToDoc, summaryCite: () => claudeSend('Γράψε περίληψη του εγγράφου σε 5–8 κουκκίδες, με παραπομπές [¶n] στις παραγράφους από όπου προκύπτει κάθε σημείο. Μην αλλάξεις το έγγραφο.') })[b.dataset.cl]?.(); });
  $('.claude-input')?.insertAdjacentHTML('afterbegin', `<div class="claude-bar"><select id="claudeMode" class="select" title="Τι επιτρέπεται στο Claude"><option value="edit">Να επιτρέπεται η επεξεργασία</option><option value="chat">Μόνο συνομιλία</option><option value="agent">Λειτουργία πράκτορα (πολλά βήματα)</option></select><label class="tg small" title="Εμφάνιση πρότασης πριν από την εφαρμογή"><input type="checkbox" id="claudePrev" ${store.get('claudePreview', true) ? 'checked' : ''}> Προεπισκόπηση</label><button class="btn sm" id="claudeAttBtn" title="Αναφορά σε αρχείο του υπολογιστή (ή πληκτρολόγησε /)">📎</button><button class="pill sm" id="claudeStop" hidden>Διακοπή</button></div>`);
  $('#claudeMode').value = mode(); $('#claudeMode').onchange = (e) => store.set('claudeMode', e.target.value);
  $('#claudePrev').onchange = (e) => store.set('claudePreview', e.target.checked);
  $('#claudeAttBtn').onclick = attachFile; $('#claudeStop').onclick = () => claude.busy?.abort();
  $('#claudePrompt').placeholder = 'π.χ. «Γράψε μια επιστολή παραίτησης» — «/» για αρχείο αναφοράς';
  new MutationObserver(decorateComments).observe($('#commentList'), { childList: true });
  if (!claudeEnabled()) $$('[data-cmd="claudePane"]').forEach((b) => { b.hidden = true; });
  Object.assign(commands, { claudeCoach: coaching, claudeImage: aiImage, claudeTranscript: transcriptToDoc });
}
