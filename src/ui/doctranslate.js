// Μετάφραση εγγράφου (όπως το «Μετάφραση εγγράφου» του Word, με επιπλέον δυνατότητες):
// • Διατηρεί ακριβώς τη μορφοποίηση: κάθε παράγραφος μεταφράζεται με τα τμήματα μορφοποίησης ως ετικέτες
//   και ξαναχτίζεται με τα ίδια σημάδια (έντονα, σύνδεσμοι, χρώματα κ.λπ.), τις εικόνες, τα πεδία και τις υποσημειώσεις.
// • Οποιοδήποτε μέγεθος εγγράφου (τμήματα που μεταφράζονται παράλληλα), με πρόοδο και ακύρωση.
// • Γλωσσάριο όρων, ύφος (επίσημο/ανεπίσημο), μνήμη μεταφράσεων (ίδιες προτάσεις → ίδια μετάφραση, χωρίς νέα χρέωση).
// • Αποτέλεσμα σε νέο παράθυρο, στη θέση του εγγράφου ή ως δίγλωσσο έγγραφο (πρωτότυπο | μετάφραση).
// • Μεταφράζει και τις κεφαλίδες/τα υποσέλιδα.
import { $, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, setDocName, toast } from '../app/ui.js';

export const TARGETS = ['English', 'Ελληνικά', 'Deutsch', 'Français', 'Español', 'Italiano', 'Português', 'Nederlands', 'Polski', 'Română', 'Български', 'Русский', 'Українська', 'Türkçe', 'Shqip', 'Српски', 'العربية', '中文', '日本語', '한국어'];

/* ---------- κωδικοποίηση παραγράφου με ετικέτες ---------- */
const escT = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const unescT = (t) => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
export function encode(block) {
  const tags = []; const objs = []; let s = '';
  for (const c of block.content || []) {
    if (c.type === 'text') {
      const marks = c.marks || [];
      if (!marks.length) { s += escT(c.text); continue; }
      const key = JSON.stringify(marks); let k = tags.findIndex((t) => t.key === key); if (k < 0) { tags.push({ key, marks }); k = tags.length - 1; }
      s += `<g${k + 1}>${escT(c.text)}</g${k + 1}>`;
    } else { objs.push(c); s += `<x${objs.length}/>`; }
  }
  s = s.replace(/<\/g(\d+)><g\1>/g, '');
  return { s, tags, objs };
}
export function decode(str, enc) {
  const out = []; const used = new Set(); const re = /<g(\d+)>([\s\S]*?)<\/g\1>|<x(\d+)\s*\/?>|<\/?[gx]\d+\s*\/?>|([^<]+|<)/g; let m;
  while ((m = re.exec(str))) {
    if (m[1]) { const t = enc.tags[+m[1] - 1]; const txt = unescT(m[2].replace(/<\/?[gx]\d+\s*\/?>/g, '')); if (txt) out.push(t ? { type: 'text', text: txt, marks: t.marks } : { type: 'text', text: txt }); }
    else if (m[3]) { const o = enc.objs[+m[3] - 1]; if (o && !used.has(+m[3])) { out.push(o); used.add(+m[3]); } }
    else if (m[4]) { const txt = unescT(m[4]); if (txt) out.push({ type: 'text', text: txt }); }
  }
  enc.objs.forEach((o, i) => { if (!used.has(i + 1)) out.push(o); });
  // συγχώνευση διαδοχικών κειμένων με ίδια σημάδια
  const res = []; for (const n of out) { const p = res[res.length - 1]; if (p && p.type === 'text' && n.type === 'text' && JSON.stringify(p.marks || []) === JSON.stringify(n.marks || [])) p.text += n.text; else res.push({ ...n }); }
  return res;
}

/* ---------- συλλογή μπλοκ ---------- */
function textblocks(json, out = []) {
  const type = editor.schema.nodes[json.type];
  if (type?.isTextblock) { if (json.type !== 'codeBlock' && (json.content || []).some((c) => c.type === 'text' && /\p{L}/u.test(c.text))) out.push(json); return out; }
  for (const c of json.content || []) textblocks(c, out);
  return out;
}

/* ---------- μνήμη μεταφράσεων ---------- */
const TM_KEY = 'grafida.tm';
function tmLoad() { try { return JSON.parse(localStorage.getItem(TM_KEY) || '{}'); } catch { return {}; } }
function tmSave(tm) { try { const keys = Object.keys(tm); if (keys.length > 4000) for (const k of keys.slice(0, keys.length - 4000)) delete tm[k]; localStorage.setItem(TM_KEY, JSON.stringify(tm)); } catch { /* γεμάτη μνήμη */ } }
const tmKey = (lang, tone, s) => lang + '|' + tone + '|' + s;

/* ---------- μετάφραση ---------- */
async function translateBatch(items, opts, signal) {
  const { callClaude } = await import('./claude.js');
  const gl = opts.glossary.length ? `\nΓλωσσάριο (χρησιμοποίησε ΑΚΡΙΒΩΣ αυτές τις αποδόσεις):\n${opts.glossary.map(([a, b]) => `${a} → ${b}`).join('\n')}` : '';
  const sys = `Είσαι επαγγελματίας μεταφραστής. Μεταφράζεις τμήματα ενός εγγράφου στη γλώσσα: ${opts.lang}. Ύφος: ${opts.tone === 'formal' ? 'επίσημο' : opts.tone === 'casual' ? 'ανεπίσημο, φιλικό' : 'όπως το πρωτότυπο'}.
Κανόνες:
- Λαμβάνεις JSON πίνακα με κείμενα. Επέστρεψε ΜΟΝΟ JSON πίνακα με τις μεταφράσεις, ίδιου μήκους και ίδιας σειράς.
- Τα κείμενα περιέχουν ετικέτες μορφοποίησης <g1>…</g1> και αντικείμενα <x1/>. Κράτα ΟΛΕΣ τις ετικέτες, γύρω από τις αντίστοιχες μεταφρασμένες λέξεις (μπορεί να αλλάξει η σειρά τους). Μη μεταφράζεις τις ετικέτες.
- Κράτα τις οντότητες &lt; &gt; &amp; όπως είναι. Μη μεταφράζεις διευθύνσεις email/web, κώδικα, αριθμούς προϊόντων.${opts.keepNames ? '\n- Ονόματα προσώπων, εταιρειών και προϊόντων μένουν ως έχουν.' : ''}
- Αν ένα κείμενο είναι ήδη στη γλώσσα προορισμού, επέστρεψέ το αυτούσιο.${gl}`;
  if (signal?.aborted) throw new Error('abort');
  const out = await callClaude(sys, [{ role: 'user', content: JSON.stringify(items) }], 16000);
  const j = out.slice(out.indexOf('['), out.lastIndexOf(']') + 1);
  const arr = JSON.parse(j); if (!Array.isArray(arr) || arr.length !== items.length) throw new Error('Μη έγκυρη απάντηση μετάφρασης');
  return arr.map(String);
}
export async function translateStrings(list, opts, onProgress, signal) {
  const tm = tmLoad(); const res = new Array(list.length); const todo = [];
  list.forEach((s, i) => { const hit = tm[tmKey(opts.lang, opts.tone, s)]; if (hit != null && !opts.noMemory) res[i] = hit; else todo.push(i); });
  // τμήματα έως ~5.000 χαρακτήρες
  const batches = []; let cur = []; let len = 0;
  for (const i of todo) { const l = list[i].length; if (cur.length && (len + l > 5000 || cur.length >= 60)) { batches.push(cur); cur = []; len = 0; } cur.push(i); len += l; }
  if (cur.length) batches.push(cur);
  let done = list.length - todo.length; onProgress?.(done, list.length);
  let next = 0; const errors = [];
  const worker = async () => {
    while (next < batches.length) {
      if (signal?.aborted) return; const b = batches[next++];
      let tr = null;
      for (let attempt = 0; attempt < 3 && !tr; attempt++) { try { tr = await translateBatch(b.map((i) => list[i]), opts, signal); } catch (e) { if (signal?.aborted) return; if (attempt === 2) errors.push(e); else await new Promise((r) => setTimeout(r, 1200 * (attempt + 1))); } }
      if (!tr) { // τελευταία προσπάθεια: ένα-ένα
        tr = []; for (const i of b) { try { tr.push((await translateBatch([list[i]], opts, signal))[0]); } catch { tr.push(list[i]); } }
      }
      b.forEach((i, k) => { res[i] = tr[k]; tm[tmKey(opts.lang, opts.tone, list[i])] = tr[k]; });
      done += b.length; onProgress?.(done, list.length); tmSave(tm);
    }
  };
  await Promise.all([worker(), worker(), worker()]);
  if (signal?.aborted) throw new Error('abort');
  return res.map((x, i) => x ?? list[i]);
}

async function run(opts) {
  const src = editor.getJSON(); const doc = JSON.parse(JSON.stringify(src));
  const blocks = textblocks(doc); const encs = blocks.map(encode);
  const hf = []; for (const k of ['header', 'footer']) { const h = state.page[k]; if (h && typeof h === 'object') for (const side of ['left', 'center', 'right']) if (typeof h[side] === 'string' && /\p{L}/u.test(h[side].replace(/\{[^}]*\}/g, ''))) hf.push([k, side]); }
  const strings = [...encs.map((e) => e.s), ...hf.map(([k, s]) => escT(state.page[k][s]))];
  if (!strings.length) return toast('Δεν υπάρχει κείμενο για μετάφραση.');
  const ctrl = new AbortController();
  document.body.insertAdjacentHTML('beforeend', `<div id="dtBar" class="ra-bar dt-bar"><span>🌐 Μετάφραση στα ${escHtml(opts.lang)}</span><progress id="dtProg" max="1" value="0"></progress><span id="dtTxt" class="small">0%</span><button data-dt="cancel" title="Ακύρωση">✕</button></div>`);
  $('#dtBar [data-dt="cancel"]').onclick = () => ctrl.abort();
  let tr;
  try { tr = await translateStrings(strings, opts, (d, n) => { const p = $('#dtProg'); if (p) { p.max = n; p.value = d; } const t = $('#dtTxt'); if (t) t.textContent = Math.round((d / n) * 100) + '%'; }, ctrl.signal); }
  catch (e) { $('#dtBar')?.remove(); if (e.message !== 'abort') toast(escHtml(e.message || String(e)), null, true); else toast('Η μετάφραση ακυρώθηκε.'); return; }
  $('#dtBar')?.remove();
  blocks.forEach((b, i) => { b.content = decode(tr[i], encs[i]); });
  const page = JSON.parse(JSON.stringify(state.page));
  hf.forEach(([k, s], i) => { page[k][s] = unescT(tr[blocks.length + i].replace(/<\/?[gx]\d+\s*\/?>/g, '')); });
  const name = (state.name || 'Έγγραφο.docx').replace(/(\.[^.]+)?$/, (ext) => ` (${opts.lang})${ext || '.docx'}`);
  let result = doc;
  if (opts.mode === 'bilingual') {
    const rows = []; const a = src.content || []; const b2 = doc.content || [];
    for (let i = 0; i < a.length; i++) { const cell = (n) => ({ type: 'tableCell', attrs: { colspan: 1, rowspan: 1, colwidth: null }, content: [n] }); if (a[i].type === 'paragraph' && !(a[i].content || []).length) continue; rows.push({ type: 'tableRow', content: [cell(a[i]), cell(b2[i])] }); }
    result = { type: 'doc', content: [{ type: 'table', content: rows }] };
    try { editor.schema.nodeFromJSON(result); } catch { result = { type: 'doc', content: rows.flatMap((r) => [r.content[0].content[0], r.content[1].content[0]]) }; }
  }
  if (opts.mode === 'replace') {
    editor.chain().focus().setContent(result, { emitUpdate: true }).run(); Object.assign(state.page, page); (await import('./page.js')).applyPage();
    setDocName(name, null); setDirty(true); toast('Το έγγραφο μεταφράστηκε. Η αναίρεση (Ctrl+Z) επαναφέρει το πρωτότυπο.');
  } else {
    const { openDocWindow } = await import('./docwin.js');
    const ok = await openDocWindow({ doc: result, page, name: opts.mode === 'bilingual' ? name.replace(/\(([^)]*)\)/, '(δίγλωσσο $1)') : name });
    if (!ok) { editor.commands.setContent(result); Object.assign(state.page, page); setDocName(name, null); setDirty(true); }
    toast('Η μετάφραση άνοιξε σε νέο παράθυρο.');
  }
}

export async function translateDocument(lang) {
  closeMenus();
  const glossary = store.get('trGlossary', '');
  const r = await dialog('Μετάφραση εγγράφου', `
    <label>Γλώσσα προορισμού</label><input id="dtLang" list="dtLangs" value="${escHtml(lang && lang !== 'custom' ? lang : store.get('trDocLang', 'English'))}"><datalist id="dtLangs">${TARGETS.map((l) => `<option value="${l}">`).join('')}</datalist>
    <label>Ύφος</label><select id="dtTone"><option value="same">Όπως το πρωτότυπο</option><option value="formal">Επίσημο</option><option value="casual">Ανεπίσημο</option></select>
    <label>Αποτέλεσμα</label><select id="dtMode"><option value="new">Νέο έγγραφο σε νέο παράθυρο</option><option value="replace">Αντικατάσταση του τρέχοντος εγγράφου</option><option value="bilingual">Δίγλωσσο έγγραφο (πρωτότυπο | μετάφραση)</option></select>
    <label>Γλωσσάριο <span class="muted small">(ένας όρος ανά γραμμή: όρος = απόδοση)</span></label><textarea id="dtGloss" rows="4" style="width:100%" placeholder="Υπουργείο Οικονομικών = Ministry of Finance">${escHtml(glossary)}</textarea>
    <label class="tg"><input type="checkbox" id="dtNames" ${store.get('trKeepNames', true) ? 'checked' : ''}> Να μη μεταφράζονται ονόματα προσώπων και εταιρειών</label>
    <label class="tg"><input type="checkbox" id="dtMem" ${store.get('trMemory', true) ? 'checked' : ''}> Μνήμη μεταφράσεων (ίδιες φράσεις μεταφράζονται ίδια και χωρίς νέα χρέωση)</label>
    <p class="muted small">Η μορφοποίηση, οι εικόνες, οι πίνακες και τα πεδία διατηρούνται. Η μετάφραση γίνεται με το Claude (χρειάζεται κλειδί API).</p>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Μετάφραση', value: 'ok', primary: true }], (d) => { d.querySelector('#dtTone').value = store.get('trTone', 'same'); d.querySelector('#dtMode').value = store.get('trMode', 'new'); });
  if (r !== 'ok') return;
  const opts = { lang: $('#dtLang').value.trim() || 'English', tone: $('#dtTone').value, mode: $('#dtMode').value, keepNames: $('#dtNames').checked, noMemory: !$('#dtMem').checked,
    glossary: $('#dtGloss').value.split('\n').map((l) => l.split(/\s*(?:=|→|->)\s*/)).filter((x) => x.length === 2 && x[0].trim() && x[1].trim()).map(([a, b]) => [a.trim(), b.trim()]) };
  store.set('trDocLang', opts.lang); store.set('trTone', opts.tone); store.set('trMode', opts.mode); store.set('trGlossary', $('#dtGloss').value); store.set('trKeepNames', opts.keepNames); store.set('trMemory', !opts.noMemory);
  await run(opts);
}

export function init() {
  commands.translateDocument = translateDocument;
  // «Μετάφραση εγγράφου» από το μενού της Αναθεώρησης: χρησιμοποιεί αυτή την υλοποίηση
  document.addEventListener('click', (e) => {
    const b = e.target.closest('[data-translate^="doc|"]'); if (!b) return;
    e.stopImmediatePropagation(); e.preventDefault(); translateDocument(b.dataset.translate.split('|')[1]);
  }, true);
}
