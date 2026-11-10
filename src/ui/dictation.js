// Υπαγόρευση (όπως το «Υπαγόρευση» του Word, με επιπλέον δυνατότητες):
// • Τοπική αναγνώριση με Whisper: λειτουργεί χωρίς σύνδεση και ο ήχος δεν φεύγει από τον υπολογιστή
//   (το Word στέλνει τον ήχο στο cloud). Εναλλακτικά, η αναγνώριση ομιλίας του συστήματος (Web Speech).
// • Φωνητικές εντολές στα ελληνικά και αγγλικά, και μέσα στη φράση («γεια σου κόμμα τι κάνεις ερωτηματικό»).
// • Αυτόματη στίξη και κεφαλαία, έξυπνα κενά, ελληνικό ερωτηματικό, φίλτρο ευαίσθητων φράσεων.
// • Προσωπικό λεξιλόγιο: «όταν λέω Χ, γράψε Υ» (ονόματα, όροι, συντομογραφίες).
// • Δείκτης έντασης μικροφώνου, προσωρινό κείμενο, παύση/συνέχεια, «αναίρεση αυτού» για την τελευταία φράση.
import { $, $$, commands, escHtml, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, toast } from '../app/ui.js';

const LANGS = { 'el-GR': { name: 'Ελληνικά', whisper: 'greek' }, 'en-US': { name: 'English', whisper: 'english' }, 'de-DE': { name: 'Deutsch', whisper: 'german' }, 'fr-FR': { name: 'Français', whisper: 'french' }, 'it-IT': { name: 'Italiano', whisper: 'italian' }, 'es-ES': { name: 'Español', whisper: 'spanish' } };

/* ---------- στίξη και εντολές ---------- */
// Λέξεις στίξης που μπορούν να ειπωθούν μέσα στη φράση.
const PUNCT = [
  [/\s*(?<!\p{L})(?:άνω και κάτω τελεία|άνω κάτω τελεία|colon)(?!\p{L})/giu, ':'], [/\s*(?<!\p{L})(?:άνω τελεία|semicolon)(?!\p{L})/giu, '·'],
  [/\s*(?<!\p{L})(?:τελεία|period|full stop)(?!\p{L})/giu, '.'], [/\s*(?<!\p{L})(?:κόμμα|comma)(?!\p{L})/giu, ','], [/\s*(?<!\p{L})(?:ερωτηματικό|question mark)(?!\p{L})/giu, '?'],
  [/\s*(?<!\p{L})(?:θαυμαστικό|exclamation mark|exclamation point)(?!\p{L})/giu, '!'], [/\s*(?<!\p{L})(?:αποσιωπητικά|ellipsis)(?!\p{L})/giu, '…'],
  [/\s*(?<!\p{L})(?:παύλα|dash)(?!\p{L})\s*/giu, ' – '], [/\s*(?<!\p{L})(?:ενωτικό|hyphen)(?!\p{L})\s*/giu, '-'],
  [/(?<!\p{L})(?:άνοιγμα εισαγωγικών|open quote)(?!\p{L})\s*/giu, '«'], [/\s*(?<!\p{L})(?:κλείσιμο εισαγωγικών|close quote)(?!\p{L})/giu, '»'],
  [/(?<!\p{L})(?:άνοιγμα παρένθεσης|άνοιγμα παρενθέσεων|open parenthesis)(?!\p{L})\s*/giu, '('], [/\s*(?<!\p{L})(?:κλείσιμο παρένθεσης|κλείσιμο παρενθέσεων|close parenthesis)(?!\p{L})/giu, ')'],
  [/\s*(?<!\p{L})(?:νέα γραμμή|new line)(?!\p{L})\s*/giu, '\u2028'], [/\s*(?<!\p{L})(?:νέα παράγραφος|new paragraph)(?!\p{L})\s*/giu, '\u2029'],
];
// Εντολές που λέγονται μόνες τους.
const sel = () => editor.state.selection;
function lastWordRange() {
  const { $from } = sel(); const txt = $from.parent.textBetween(0, $from.parentOffset, '\n', '\n'); const m = txt.match(/(\S+)\s*$/); if (!m) return null;
  return { from: $from.pos - (txt.length - m.index), to: $from.pos };
}
function lastSentenceRange() {
  const { $from } = sel(); const txt = $from.parent.textBetween(0, $from.parentOffset, '\n', '\n'); const m = txt.match(/(?:^|[.!;?…]\s+)([^.!;?…]*[.!;?…]?\s*)$/); if (!m) return null;
  const start = txt.length - m[1].length; return { from: $from.pos - (txt.length - start), to: $from.pos };
}
let lastInsert = null;
const CMDS = [
  [/^(?:διακοπή υπαγόρευσης|σταμάτα υπαγόρευση|stop dictation|stop listening)$/i, () => stop()],
  [/^(?:παύση υπαγόρευσης|pause dictation)$/i, () => pause(true)],
  [/^(?:αναίρεση|undo|undo that)$/i, () => editor.commands.undo()], [/^(?:ακύρωση αυτού|σβήσε αυτό|διαγραφή αυτού|delete that|scratch that)$/i, () => { if (lastInsert && editor.state.doc.textBetween(lastInsert.from, Math.min(lastInsert.to, editor.state.doc.content.size)) === lastInsert.text) editor.chain().focus().deleteRange(lastInsert).run(); else editor.commands.undo(); lastInsert = null; }],
  [/^(?:διαγραφή τελευταίας λέξης|σβήσε την τελευταία λέξη|delete last word)$/i, () => { const r = lastWordRange(); if (r) editor.chain().focus().deleteRange(r).run(); }],
  [/^(?:διαγραφή τελευταίας πρότασης|σβήσε την τελευταία πρόταση|delete last sentence)$/i, () => { const r = lastSentenceRange(); if (r) editor.chain().focus().deleteRange(r).run(); }],
  [/^(?:επιλογή τελευταίας λέξης|select last word)$/i, () => { const r = lastWordRange(); if (r) editor.chain().focus().setTextSelection(r).run(); }],
  [/^(?:επιλογή τελευταίας πρότασης|select last sentence)$/i, () => { const r = lastSentenceRange(); if (r) editor.chain().focus().setTextSelection(r).run(); }],
  [/^(?:επιλογή παραγράφου|select paragraph)$/i, () => { const { $from } = sel(); editor.chain().focus().setTextSelection({ from: $from.start(), to: $from.end() }).run(); }],
  [/^(?:έντονα|bold)$/i, () => editor.chain().focus().toggleBold().run()], [/^(?:πλάγια|italic|italics)$/i, () => editor.chain().focus().toggleItalic().run()],
  [/^(?:υπογράμμιση|underline)$/i, () => editor.chain().focus().toggleUnderline().run()], [/^(?:επισήμανση|highlight)$/i, () => editor.chain().focus().toggleHighlight?.({ color: '#fff176' }).run()],
  [/^(?:κεφαλαία|όλα κεφαλαία|all caps|uppercase)$/i, () => transformLast((t) => t.toLocaleUpperCase())], [/^(?:πεζά|lowercase)$/i, () => transformLast((t) => t.toLocaleLowerCase())],
  [/^(?:κουκκίδες|λίστα με κουκκίδες|bullet list|start list)$/i, () => editor.chain().focus().toggleBulletList().run()], [/^(?:αρίθμηση|αριθμημένη λίστα|numbered list)$/i, () => editor.chain().focus().toggleOrderedList().run()],
  [/^(?:τέλος λίστας|exit list|end list)$/i, () => { editor.chain().focus().splitBlock().run(); editor.chain().liftListItem?.('listItem').run(); }],
  [/^(?:επικεφαλίδα|heading) (?:ένα|1|one)$/i, () => editor.chain().focus().toggleHeading({ level: 1 }).run()], [/^(?:επικεφαλίδα|heading) (?:δύο|2|two)$/i, () => editor.chain().focus().toggleHeading({ level: 2 }).run()], [/^(?:επικεφαλίδα|heading) (?:τρία|3|three)$/i, () => editor.chain().focus().toggleHeading({ level: 3 }).run()],
  [/^(?:κανονικό κείμενο|normal text)$/i, () => editor.chain().focus().setParagraph().run()],
  [/^(?:στοίχιση στο κέντρο|στο κέντρο|center|align center)$/i, () => editor.chain().focus().setTextAlign('center').run()], [/^(?:στοίχιση αριστερά|align left)$/i, () => editor.chain().focus().setTextAlign('left').run()], [/^(?:στοίχιση δεξιά|align right)$/i, () => editor.chain().focus().setTextAlign('right').run()], [/^(?:πλήρης στοίχιση|justify)$/i, () => editor.chain().focus().setTextAlign('justify').run()],
  [/^(?:αλλαγή σελίδας|page break)$/i, () => editor.chain().focus().setHardBreak?.().run() && commands.pageBreak?.()],
  [/^(?:μετάβαση στο τέλος|go to end)$/i, () => editor.commands.focus('end')], [/^(?:μετάβαση στην αρχή|go to start|go to beginning)$/i, () => editor.commands.focus('start')],
  [/^(?:αποθήκευση|save|save document)$/i, () => commands.save?.()],
  [/^(?:(?:πρόσθεσε |προσθήκη )?σχόλιο|add comment) (.+)$/i, (m) => { commands.addComment?.(); setTimeout(() => { const t = $('#cText'); if (t) { t.value = m[1]; t.dispatchEvent(new Event('input')); } }, 200); }],
  [/^(?:βοήθεια υπαγόρευσης|τι μπορώ να πω|what can i say)$/i, () => help()],
];
function transformLast(fn) { const s = sel(); const r = s.empty ? lastWordRange() : { from: s.from, to: s.to }; if (!r) return; const t = editor.state.doc.textBetween(r.from, r.to); editor.chain().focus().insertContentAt(r, fn(t)).run(); }

/* ---------- προσωπικό λεξιλόγιο ---------- */
const vocab = () => store.get('dictVocab', []);
function applyVocab(t) { for (const { say, write } of vocab()) { if (!say) continue; const re = new RegExp(`(^|[^\\p{L}])${say.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?=$|[^\\p{L}])`, 'giu'); t = t.replace(re, (_, pre) => pre + write); } return t; }
async function editVocab() {
  const rows = () => vocab().map((v, i) => `<tr><td>${escHtml(v.say)}</td><td>${escHtml(v.write)}</td><td><button class="pill" data-del="${i}">✕</button></td></tr>`).join('') || '<tr><td colspan="3" class="muted small">Δεν υπάρχουν καταχωρήσεις.</td></tr>';
  const html = `<p class="small">Όταν η υπαγόρευση ακούσει τη φράση της πρώτης στήλης, γράφει το κείμενο της δεύτερης. Χρήσιμο για ονόματα, επαγγελματικούς όρους και συντομογραφίες.</p>
    <table class="dlg-table" id="vocT"><thead><tr><th>Όταν λέω</th><th>Γράψε</th><th></th></tr></thead><tbody>${rows()}</tbody></table>
    <div class="row" style="gap:6px;margin-top:8px"><input id="vocSay" placeholder="π.χ. τριπολίδης"><input id="vocWrite" placeholder="π.χ. Τριπολίδης"><button class="pill" id="vocAdd">Προσθήκη</button></div>`;
  const p = dialog('Λεξιλόγιο υπαγόρευσης', html, [{ label: 'Κλείσιμο', value: 'ok', primary: true }]);
  setTimeout(() => {
    const refresh = () => { $('#vocT tbody').innerHTML = rows(); };
    $('#vocT')?.addEventListener('click', (e) => { const i = e.target.dataset?.del; if (i == null) return; const v = vocab(); v.splice(+i, 1); store.set('dictVocab', v); refresh(); });
    $('#vocAdd')?.addEventListener('click', () => { const say = $('#vocSay').value.trim(); const write = $('#vocWrite').value.trim(); if (!say || !write) return; store.set('dictVocab', [...vocab(), { say, write }]); $('#vocSay').value = ''; $('#vocWrite').value = ''; refresh(); });
  }, 30);
  await p;
}

/* ---------- εισαγωγή κειμένου ---------- */
const BAD = /\b(γαμ\w*|μαλάκ\w*|πούστ\w*|fuck\w*|shit\w*|bitch\w*|cunt\w*)\b/giu;
// Συνηθισμένες «παραισθήσεις» του Whisper σε σιωπή ή θόρυβο.
const HALLU = /^(?:υπότιτλοι.*|subtitles by.*|ευχαριστώ(?: πολύ)?(?: για την προσοχή σας)?\.?|thank you(?: for watching)?\.?|you\.?|\.+|…|\[.*\]|\(.*\)|♪.*|μουσική\.?)$/iu;
export function processText(raw, { punct = true, filter = true, lang = 'el-GR', endDot = true } = {}) {
  let t = String(raw || '').replace(/\s+/g, ' ').trim(); if (!t) return { text: '', cmd: null };
  const bare = t.replace(/[.!;?,…]+$/u, '').trim();
  const cmd = CMDS.find(([re]) => re.test(bare)); if (cmd) return { text: '', cmd: () => cmd[1](bare.match(cmd[0]).slice(1)) };
  t = applyVocab(t);
  for (const [re, ch] of PUNCT) t = t.replace(re, ch);
  t = t.replace(/\s+([,.!?;:·…»)])/g, '$1').replace(/([«(])\s+/g, '$1').replace(/([,.!?;:·])(?=[^\s\d»)\u2028\u2029,.!?;:])/gu, '$1 ').replace(/ {2,}/g, ' ');
  if (lang.startsWith('el')) t = t.replace(/\?/g, ';');
  if (filter) t = t.replace(BAD, (w) => w[0] + '*'.repeat(w.length - 1));
  if (punct) {
    t = t.replace(/(^|[.!;?…]\s+|[\u2028\u2029]\s*)(\p{Ll})/gu, (_, a, b) => a + b.toLocaleUpperCase());
    if (endDot && !/[.!;?…:,»)\u2028\u2029]$/u.test(t)) t += '.';
  }
  return { text: t, cmd: null };
}
function insertSpoken(t) {
  const { $from } = sel(); const before = $from.parent.textBetween(0, $from.parentOffset, '\n', '\n');
  const sentenceStart = !before.trim() || /[.!;?…]\s*$/.test(before);
  if (!sentenceStart && store.get('dictPunct', true) && /^\p{Lu}\p{Ll}/u.test(t)) {
    // συνέχεια πρότασης: πεζό πρώτο γράμμα (εκτός από λέξεις του προσωπικού λεξιλογίου και το αγγλικό «I»)
    const w = t.match(/^\p{L}+/u)[0]; if (w !== 'I' && !vocab().some((v) => v.write.startsWith(w))) t = t[0].toLocaleLowerCase() + t.slice(1);
  }
  const needSpace = before && !/[\s(«\u2028]$/.test(before) && !/^[,.!;?:·…»)\u2028\u2029]/.test(t);
  const parts = t.split(/([\u2028\u2029])/); let chain = editor.chain().focus(); let text = (needSpace ? ' ' : '');
  const from = sel().from;
  for (const p of parts) {
    if (p === '\u2028') { if (text) chain = chain.insertContent(text); text = ''; chain = chain.setHardBreak(); }
    else if (p === '\u2029') { if (text) chain = chain.insertContent(text); text = ''; chain = chain.splitBlock(); }
    else text += p;
  }
  if (text) chain = chain.insertContent(text.replace(/</g, '&lt;'));
  chain.run();
  const to = sel().from; lastInsert = { from, to, text: editor.state.doc.textBetween(from, to, '\n', '\n') };
}

/* ---------- μηχανές ---------- */
let session = null;
function bar() {
  const lang = store.get('dictLang', 'el-GR'); const eng = store.get('dictEngine', 'local');
  document.body.insertAdjacentHTML('beforeend', `<div id="dictBar" class="ra-bar dict-bar" role="region" aria-label="Υπαγόρευση">
    <button data-d="toggle" title="Παύση/συνέχεια" class="dict-mic">🎤</button><span class="dict-level"><i></i></span>
    <span id="dictState" class="small">Ακούω…</span>
    <select id="dictLang" title="Γλώσσα ομιλίας">${Object.entries(LANGS).map(([k, v]) => `<option value="${k}" ${k === lang ? 'selected' : ''}>${v.name}</option>`).join('')}</select>
    <button data-d="menu" title="Ρυθμίσεις υπαγόρευσης">⚙</button><button data-d="help" title="Τι μπορώ να πω">?</button><button data-d="stop" title="Διακοπή">⏹</button>
    <div id="dictMenu" class="dict-menu" hidden>
      <label class="small">Μηχανή αναγνώρισης<select id="dictEngine"><option value="local" ${eng === 'local' ? 'selected' : ''}>Τοπική (Whisper): ιδιωτική, χωρίς σύνδεση</option><option value="system" ${eng === 'system' ? 'selected' : ''}>Αναγνώριση ομιλίας συστήματος</option></select></label>
      <label class="small">Ακρίβεια (τοπική)<select id="dictQ"><option value="fast" ${store.get('dictQ', 'fast') === 'fast' ? 'selected' : ''}>Γρήγορη</option><option value="accurate" ${store.get('dictQ', 'fast') === 'accurate' ? 'selected' : ''}>Υψηλή (πιο αργή)</option></select></label>
      <label class="tg small"><input type="checkbox" id="dictPunct" ${store.get('dictPunct', true) ? 'checked' : ''}> Αυτόματη στίξη και κεφαλαία</label>
      <label class="tg small"><input type="checkbox" id="dictFilter" ${store.get('dictFilter', true) ? 'checked' : ''}> Φίλτρο ευαίσθητων φράσεων</label>
      <button class="pill" id="dictVocab">Λεξιλόγιο…</button>
    </div>
    <div id="dictInterim" class="muted small dict-interim"></div></div>`);
  $('#dictLang').onchange = (e) => { store.set('dictLang', e.target.value); restart(); };
  $('#dictEngine').onchange = (e) => { store.set('dictEngine', e.target.value); restart(); };
  $('#dictQ').onchange = (e) => { store.set('dictQ', e.target.value); restart(); };
  $('#dictPunct').onchange = (e) => store.set('dictPunct', e.target.checked); $('#dictFilter').onchange = (e) => store.set('dictFilter', e.target.checked);
  $('#dictVocab').onclick = editVocab;
  $('#dictBar [data-d="menu"]').onclick = () => { $('#dictMenu').hidden = !$('#dictMenu').hidden; };
  $('#dictBar [data-d="help"]').onclick = help; $('#dictBar [data-d="stop"]').onclick = stop; $('#dictBar [data-d="toggle"]').onclick = () => pause(!session?.paused);
}
const setState = (t) => { const e = $('#dictState'); if (e) e.textContent = t; };
const setInterim = (t) => { const e = $('#dictInterim'); if (e) e.textContent = t; };
const setLevel = (v) => { const e = $('#dictBar .dict-level i'); if (e) e.style.width = Math.min(100, Math.round(v * 400)) + '%'; };
function handle(raw, local = false) {
  const lang = store.get('dictLang', 'el-GR');
  const r = processText(raw, { punct: store.get('dictPunct', true), filter: store.get('dictFilter', true), lang, endDot: !local });
  if (r.cmd) { r.cmd(); return; }
  if (r.text) insertSpoken(r.text);
}

/** Τοπική αναγνώριση: μικρόφωνο → εντοπισμός φωνής (VAD) → Whisper ανά φράση. */
async function startLocal() {
  const s = (session = { kind: 'local', paused: false, queue: [], busy: false });
  let stream; try { stream = await navigator.mediaDevices.getUserMedia({ audio: { echoCancellation: true, noiseSuppression: true, autoGainControl: true } }); }
  catch { toast('Δεν δόθηκε πρόσβαση στο μικρόφωνο.', null, true); return stop(); }
  if (session !== s) { stream.getTracks().forEach((t) => t.stop()); return; }
  s.stream = stream; const ctx = new AudioContext(); s.ctx = ctx; const src = ctx.createMediaStreamSource(stream);
  const proc = ctx.createScriptProcessor(4096, 1, 1); s.proc = proc; src.connect(proc); proc.connect(ctx.destination);
  const rate = ctx.sampleRate; let buf = []; let speaking = false; let silentMs = 0; let speechMs = 0; let noise = 0.01; const pre = [];
  setState('Φόρτωση μοντέλου ομιλίας…');
  const { getPipe } = await import('./transcribe.js');
  s.pipe = getPipe(store.get('dictQ', 'fast'), (e) => { if (e.status === 'progress' && e.total) setState(`Λήψη μοντέλου (μία φορά): ${Math.round((e.loaded / e.total) * 100)}%`); })
    .then((p) => { setState('Ακούω…'); return p; }).catch((e) => { setState('Σφάλμα μοντέλου'); toast('Δεν ήταν δυνατή η φόρτωση του τοπικού μοντέλου ομιλίας: ' + escHtml(e.message || String(e)) + '. Δοκίμασε τη μηχανή του συστήματος από τις ρυθμίσεις (⚙).', null, true); return null; });
  proc.onaudioprocess = (ev) => {
    if (s.paused || session !== s) return;
    const d = ev.inputBuffer.getChannelData(0); let e = 0; for (let i = 0; i < d.length; i++) e += d[i] * d[i]; const rms = Math.sqrt(e / d.length); setLevel(rms);
    const ms = (d.length / rate) * 1000; const th = Math.max(0.012, noise * 2.8);
    if (!speaking) { noise = noise * 0.95 + rms * 0.05; pre.push(new Float32Array(d)); if (pre.length > 3) pre.shift(); }
    if (rms > th) { if (!speaking) { speaking = true; buf = [...pre]; speechMs = 0; } silentMs = 0; speechMs += ms; buf.push(new Float32Array(d)); setInterim('…'); }
    else if (speaking) { buf.push(new Float32Array(d)); silentMs += ms; if (silentMs > 750 || speechMs > 25000) { speaking = false; if (speechMs > 250) enqueue(s, buf, rate); buf = []; setInterim(''); } }
  };
}
function enqueue(s, chunks, rate) {
  const n = chunks.reduce((a, c) => a + c.length, 0); const all = new Float32Array(n); let o = 0; for (const c of chunks) { all.set(c, o); o += c.length; }
  // επαναδειγματοληψία σε 16 kHz
  const ratio = rate / 16000; const out = new Float32Array(Math.floor(n / ratio)); for (let i = 0; i < out.length; i++) { const x = i * ratio; const k = Math.floor(x); const f = x - k; out[i] = (all[k] || 0) * (1 - f) + (all[k + 1] || 0) * f; }
  s.queue.push(out); pump(s);
}
async function pump(s) {
  if (s.busy) return; s.busy = true;
  while (s.queue.length && session === s) {
    const audio = s.queue.shift(); setInterim('Αναγνώριση…');
    const p = await s.pipe; if (!p) break;
    try {
      const lang = LANGS[store.get('dictLang', 'el-GR')]?.whisper || 'greek';
      const r = await p(audio, { language: lang, task: 'transcribe' });
      const t = String(r.text || '').trim();
      if (t && !HALLU.test(t) && session === s) handle(t, true);
    } catch (e) { console.warn('dictation', e); }
  }
  s.busy = false; if (session === s) setInterim('');
}

/** Αναγνώριση του συστήματος (Web Speech API). */
function startSystem() {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) { toast('Η αναγνώριση ομιλίας του συστήματος δεν είναι διαθέσιμη· χρησιμοποιείται η τοπική.'); store.set('dictEngine', 'local'); return startLocal(); }
  const s = (session = { kind: 'system', paused: false }); const r = new SR(); s.rec = r; r.lang = store.get('dictLang', 'el-GR'); r.continuous = true; r.interimResults = true;
  r.onresult = (ev) => { let interim = ''; for (let k = ev.resultIndex; k < ev.results.length; k++) { const x = ev.results[k]; const t = x[0].transcript.trim(); if (!x.isFinal) interim += t; else handle(t); } setInterim(interim); };
  r.onerror = (ev) => { if (ev.error === 'no-speech' || ev.error === 'aborted') return; if (ev.error === 'network' || ev.error === 'not-allowed' || ev.error === 'service-not-allowed') { toast('Η αναγνώριση του συστήματος δεν είναι διαθέσιμη (' + escHtml(ev.error) + ')· γίνεται μετάβαση στην τοπική.'); store.set('dictEngine', 'local'); restart(); return; } setState('Σφάλμα: ' + ev.error); };
  r.onend = () => { if (session === s && !s.paused) { try { r.start(); } catch { /* */ } } };
  try { r.start(); } catch { /* */ }
}

function pause(on) {
  if (!session) return; session.paused = on;
  $('#dictBar')?.classList.toggle('paused', on); setState(on ? 'Σε παύση' : 'Ακούω…');
  if (session.kind === 'system') { if (on) session.rec?.stop(); else try { session.rec?.start(); } catch { /* */ } }
}
export function stop() {
  const s = session; session = null; if (s) { try { s.rec?.stop(); } catch { /* */ } s.proc && (s.proc.onaudioprocess = null); s.stream?.getTracks().forEach((t) => t.stop()); s.ctx?.close?.(); }
  $('#dictBar')?.remove(); $$('[data-cmd="dictateApp"],[data-cmd="dictate"]').forEach((b) => b.classList.remove('on'));
}
function restart() { const keep = !!session; stop(); if (keep) start(); }
export function start() {
  if (session) return stop();
  editor.commands.focus(); bar();
  $$('[data-cmd="dictateApp"],[data-cmd="dictate"]').forEach((b) => b.classList.add('on'));
  if (store.get('dictEngine', 'local') === 'system') startSystem(); else startLocal();
}
function help() {
  const g = (a) => a.map((x) => `<code>${x}</code>`).join(' ');
  dialog('Τι μπορώ να πω', `<div class="small dict-help">
    <p><b>Στίξη</b> (και μέσα στη φράση): ${g(['τελεία', 'κόμμα', 'ερωτηματικό', 'θαυμαστικό', 'άνω τελεία', 'άνω κάτω τελεία', 'αποσιωπητικά', 'παύλα', 'άνοιγμα/κλείσιμο εισαγωγικών', 'άνοιγμα/κλείσιμο παρένθεσης', 'νέα γραμμή', 'νέα παράγραφος'])}</p>
    <p><b>Διόρθωση:</b> ${g(['σβήσε αυτό', 'αναίρεση', 'διαγραφή τελευταίας λέξης', 'διαγραφή τελευταίας πρότασης', 'επιλογή τελευταίας λέξης', 'επιλογή παραγράφου'])}</p>
    <p><b>Μορφοποίηση:</b> ${g(['έντονα', 'πλάγια', 'υπογράμμιση', 'επισήμανση', 'κεφαλαία', 'πεζά', 'επικεφαλίδα ένα/δύο/τρία', 'κανονικό κείμενο', 'στοίχιση στο κέντρο/αριστερά/δεξιά', 'πλήρης στοίχιση'])}</p>
    <p><b>Λίστες:</b> ${g(['κουκκίδες', 'αριθμημένη λίστα', 'τέλος λίστας'])}</p>
    <p><b>Άλλα:</b> ${g(['πρόσθεσε σχόλιο …', 'αλλαγή σελίδας', 'μετάβαση στο τέλος', 'αποθήκευση', 'παύση υπαγόρευσης', 'διακοπή υπαγόρευσης'])}</p>
    <p class="muted">Οι ίδιες εντολές λειτουργούν και στα αγγλικά (π.χ. <code>comma</code>, <code>new paragraph</code>, <code>delete that</code>). Με το «Λεξιλόγιο…» ορίζεις δικές σου λέξεις.</p></div>`, [{ label: 'OK', value: 'ok', primary: true }]);
}
export function init() {
  if (import.meta.env.DEV || import.meta.env.VITE_SELFTEST) window.__grafidaDict = { processText, handle, insertSpoken };
  commands.dictateApp = start; commands.dictate = start; commands.dictationVocab = editVocab;
  document.addEventListener('keydown', (e) => { if (e.altKey && !e.ctrlKey && !e.shiftKey && e.code === 'Backquote') { e.preventDefault(); start(); } });
}
