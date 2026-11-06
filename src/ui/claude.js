// Βοηθός Claude.
import { DOMSerializer } from '@tiptap/pm/model';
import { $, $$, commands, escHtml, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { toast } from '../app/ui.js';
import { layoutPageBreaks } from '../editor/layout.js';
import * as P from '../core/platform.js';

/* ---------- Claude ---------- */
const claude = { history: [] };
function claudeKey() { return store.get('claudeKey', ''); }
export function refreshClaudePane() { $('#claudeSetup').hidden = !!claudeKey(); $('#claudeChat').style.display = claudeKey() ? '' : 'none'; }
function addMsg(cls, text) {
  const d = document.createElement('div'); d.className = 'cmsg ' + cls; d.textContent = text;
  $('#claudeMsgs').appendChild(d); $('#claudeMsgs').scrollTop = 1e9; return d;
}
export async function callClaude(system, messages, maxTokens = 8000) {
  const key = claudeKey();
  if (!key) { $('#claudePane').hidden = false; refreshClaudePane(); throw new Error('Πρόσθεσε πρώτα το κλειδί API του Claude.'); }
  const res = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' },
    body: JSON.stringify({ model: store.get('claudeModel', 'claude-sonnet-5-5'), max_tokens: maxTokens, system, messages }),
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const m = data?.error?.message || res.statusText;
    if (res.status === 401) throw new Error('Το κλειδί API δεν είναι έγκυρο. Έλεγξέ το στις Επιλογές → Claude.');
    if (res.status === 429) throw new Error('Πολλά αιτήματα ή εξαντλήθηκε το όριο. Δοκίμασε σε λίγο.');
    throw new Error(`Σφάλμα από το Claude (${res.status}): ${m}`);
  }
  return (data.content || []).filter((c) => c.type === 'text').map((c) => c.text).join('');
}
const CLAUDE_SYSTEM = `Είσαι ο βοηθός γραφής μέσα στη «Γραφίδα», έναν επεξεργαστή κειμένου. Απαντάς στα ελληνικά (εκτός αν ζητηθεί άλλη γλώσσα).
Λαμβάνεις το αίτημα του χρήστη, το επιλεγμένο κείμενο (αν υπάρχει) ως HTML και ολόκληρο το έγγραφο ως HTML.
Απάντησε ΜΟΝΟ με ένα αντικείμενο JSON, χωρίς τίποτα άλλο, με τη μορφή:
{"reply": "σύντομη εξήγηση προς τον χρήστη", "action": "none" | "replace_selection" | "replace_document" | "insert_at_cursor", "html": "νέο περιεχόμενο σε HTML ή κενό"}
Κανόνες για το html: χρησιμοποίησε μόνο <p>, <h1>-<h4>, <strong>, <em>, <u>, <s>, <ul>, <ol>, <li>, <blockquote>, <table>, <tr>, <td>, <th>, <a>, <br>, <span style="color:..;font-size:..pt">, <mark>. Κράτα την υπάρχουσα μορφοποίηση όσο γίνεται.
- Αν ο χρήστης ζητά αλλαγή στο επιλεγμένο κείμενο → action "replace_selection" με το νέο HTML μόνο του επιλεγμένου τμήματος.
- Αν ζητά αλλαγή σε όλο το έγγραφο → "replace_document" με ολόκληρο το νέο έγγραφο.
- Αν ζητά να γράψεις νέο κείμενο → "insert_at_cursor".
- Αν απλώς ρωτά κάτι → "none" και απάντηση στο reply.`;
async function claudeSend(promptText) {
  const prompt = (promptText ?? $('#claudePrompt').value).trim();
  if (!prompt) return;
  $('#claudePrompt').value = '';
  addMsg('me', prompt);
  const thinking = addMsg('bot thinking', 'Σκέφτομαι…');
  const { from, to, empty } = editor.state.selection;
  let scope = $('#claudeScope').value;
  if (scope === 'auto') scope = empty ? 'document' : 'selection';
  const selHtml = !empty ? (() => { const div = document.createElement('div'); div.appendChild(DOMSerializer.fromSchema(editor.schema).serializeFragment(editor.state.doc.slice(from, to).content)); return div.innerHTML; })() : '';
  const docHtml = editor.getHTML();
  const user = `Αίτημα: ${prompt}\n\nΕμβέλεια: ${scope === 'selection' ? 'μόνο το επιλεγμένο κείμενο' : 'ολόκληρο το έγγραφο'}\n\nΕπιλεγμένο κείμενο:\n${selHtml || '(καμία επιλογή)'}\n\nΈγγραφο (HTML):\n${docHtml.slice(0, 120000)}`;
  const msgs = [...claude.history.slice(-6), { role: 'user', content: user }];
  $('#claudeSendBtn').disabled = true;
  try {
    const out = await callClaude(CLAUDE_SYSTEM, msgs);
    thinking.remove();
    let obj;
    try { obj = JSON.parse(out.slice(out.indexOf('{'), out.lastIndexOf('}') + 1)); } catch { obj = { reply: out, action: 'none' }; }
    const m = addMsg('bot', obj.reply || 'Έγινε.');
    claude.history.push({ role: 'user', content: prompt }, { role: 'assistant', content: obj.reply || '' });
    if (obj.html && obj.action && obj.action !== 'none') {
      const tc = editor.storage.trackChanges; const wasTc = tc.enabled;
      if (store.get('claudeTrack', false)) tc.enabled = true;
      if (obj.action === 'replace_selection' && !empty) editor.chain().focus().insertContentAt({ from, to }, obj.html).run();
      else if (obj.action === 'replace_document') editor.chain().focus().selectAll().insertContent(obj.html).run();
      else editor.chain().focus().insertContent(obj.html).run();
      tc.enabled = wasTc;
      const a = document.createElement('span'); a.className = 'applied'; a.textContent = '✓ Εφαρμόστηκε στο έγγραφο (Ctrl+Z για αναίρεση)'; m.appendChild(a);
      layoutPageBreaks(editor);
    }
  } catch (e) { thinking.remove(); addMsg('err', e.message || String(e)); }
  finally { $('#claudeSendBtn').disabled = false; }
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  commands.claudePane = () => { const p = $('#claudePane'); p.hidden = !p.hidden; refreshClaudePane(); if (!p.hidden) setTimeout(() => $('#claudePrompt').focus(), 50); };
  commands.saveClaudeKey = () => { const k = $('#claudeKeyQuick').value.trim(); if (!k) return; store.set('claudeKey', k); $('#claudeKey').value = k; refreshClaudePane(); toast('Το κλειδί αποθηκεύτηκε.'); };
  commands.claudeOnSelection = () => { $('#miniBar').hidden = true; $('#claudePane').hidden = false; refreshClaudePane(); $('#claudeScope').value = 'selection'; $('#claudePrompt').focus(); };
  commands.claudeSend = () => claudeSend();
  $('#claudePrompt').addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); claudeSend(); } });
  $$('.claude-chips [data-ai]').forEach((b) => b.addEventListener('click', () => claudeSend(b.dataset.ai)));
  commands.claudeGetKey = () => P.openUrl('https://console.anthropic.com/settings/keys');
  commands.claudeTest = async () => { try { await callClaude('Απάντησε μόνο με: ΟΚ', [{ role: 'user', content: 'Δοκιμή' }], 20); toast('✓ Η σύνδεση με το Claude λειτουργεί.'); } catch (e) { toast(escHtml(e.message), null, true); } };
}
