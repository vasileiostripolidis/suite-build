// Απομαγνητοφώνηση (όπως το «Απομαγνητοφώνηση» του Word): ηχογράφηση ή αρχείο ήχου → κείμενο με χρονοσφραγίδες.
// Η αναγνώριση γίνεται τοπικά στον υπολογιστή με το μοντέλο Whisper (transformers.js, Apache-2.0)· το μοντέλο
// κατεβαίνει μία φορά και κρατιέται στην προσωρινή μνήμη. Ο ήχος δεν στέλνεται πουθενά.
import { $, commands, escHtml, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import * as P from '../core/platform.js';

const MODELS = { fast: 'onnx-community/whisper-base', accurate: 'onnx-community/whisper-small', best: 'onnx-community/whisper-large-v3-turbo' };
let pipe = null; let pipeKey = '';
export async function getPipe(quality, onProgress) {
  const key = quality; if (pipe && pipeKey === key) return pipe;
  const T = await import('@huggingface/transformers');
  T.env.allowLocalModels = false; T.env.useBrowserCache = true;
  T.env.backends.onnx.wasm.wasmPaths = new URL('ort/', location.href).href;
  T.env.backends.onnx.wasm.numThreads = self.crossOriginIsolated ? Math.min(4, navigator.hardwareConcurrency || 2) : 1;
  pipe = await T.pipeline('automatic-speech-recognition', MODELS[quality] || MODELS.fast, { dtype: quality === 'best' ? { encoder_model: 'q4', decoder_model_merged: 'q4' } : { encoder_model: 'q8', decoder_model_merged: 'q8' }, progress_callback: onProgress });
  pipeKey = key; return pipe;
}
/** Αποκωδικοποίηση οποιουδήποτε ήχου που υποστηρίζει ο browser σε 16 kHz μονοφωνικό. */
async function decode(buf) {
  const ctx = new (window.AudioContext || window.webkitAudioContext)(); const ab = await ctx.decodeAudioData(buf.slice(0)); ctx.close?.();
  const off = new OfflineAudioContext(1, Math.ceil(ab.duration * 16000), 16000); const src = off.createBufferSource(); src.buffer = ab; src.connect(off.destination); src.start(); const r = await off.startRendering();
  return { data: r.getChannelData(0), duration: ab.duration };
}
const ts = (s) => { s = Math.max(0, s || 0); const h = Math.floor(s / 3600); const m = Math.floor((s % 3600) / 60); const x = Math.floor(s % 60); return (h ? String(h).padStart(2, '0') + ':' : '') + String(m).padStart(2, '0') + ':' + String(x).padStart(2, '0'); };

let segs = []; let rec = null;
/** Κανονικοποίηση έντασης και φίλτρο υψιπερατό (~80 Hz) για καθαρότερη αναγνώριση. */
function cleanAudio(d) {
  const a = Math.exp((-2 * Math.PI * 80) / 16000); let y = 0; let xp = 0;
  for (let i = 0; i < d.length; i++) { const x = d[i]; y = a * (y + x - xp); xp = x; d[i] = y; }
  let peak = 0; for (let i = 0; i < d.length; i++) peak = Math.max(peak, Math.abs(d[i]));
  if (peak > 0.001 && peak < 0.9) { const g = Math.min(8, 0.9 / peak); for (let i = 0; i < d.length; i++) d[i] *= g; }
}
const applyVocab = (t) => { for (const { say, write } of store.get('dictVocab', [])) { if (!say) continue; t = t.replace(new RegExp(`(^|[^\\p{L}])${say.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?=$|[^\\p{L}])`, 'giu'), (_, pre) => pre + write); } return t; };
/** Διάκριση ομιλητών με το μοντέλο pyannote-segmentation-3.0 (τοπικά). */
async function speakers(audio) {
  const T = await import('@huggingface/transformers'); const id = 'onnx-community/pyannote-segmentation-3.0';
  const [model, proc] = await Promise.all([T.AutoModelForAudioFrameClassification.from_pretrained(id, { dtype: 'fp32' }), T.AutoProcessor.from_pretrained(id)]);
  const inputs = await proc(audio); const { logits } = await model(inputs);
  const res = proc.post_process_speaker_diarization(logits, audio.length)[0] || [];
  const turns = res.filter((r) => r.id > 0 && r.confidence > 0.5); // id 0 = σιωπή
  for (const s of segs) {
    const st = s.t; const en = s.e ?? st + 5; const score = new Map();
    for (const r of turns) { const ov = Math.min(en, r.end) - Math.max(st, r.start); if (ov > 0) score.set(r.id, (score.get(r.id) || 0) + ov); }
    const best = [...score].sort((x, y) => y[1] - x[1])[0]; if (best) s.spk = best[0];
  }
  // αρίθμηση με τη σειρά εμφάνισης
  const order = []; for (const s of segs) if (s.spk != null && !order.includes(s.spk)) order.push(s.spk);
  for (const s of segs) if (s.spk != null) s.speaker = `Ομιλητής ${order.indexOf(s.spk) + 1}`;
}
async function fixWithClaude() {
  if (!segs.length) return; const b = $('#trFix'); b.disabled = true; b.textContent = 'Διόρθωση…';
  try {
    const { callClaude } = await import('./claude.js');
    const vocab = store.get('dictVocab', []).map((v) => v.write).filter(Boolean);
    const out = await callClaude(`Διορθώνεις αυτόματη απομαγνητοφώνηση ομιλίας. Διόρθωσε λέξεις που αναγνωρίστηκαν λάθος (με βάση τα συμφραζόμενα), τη στίξη, τα κεφαλαία και τα κύρια ονόματα. ΜΗΝ αλλάζεις το νόημα, μην προσθέτεις ή αφαιρείς περιεχόμενο, μην συνοψίζεις. Επέστρεψε ΜΟΝΟ JSON πίνακα με τα διορθωμένα τμήματα, ίδιου μήκους και σειράς.${vocab.length ? ' Όροι που πρέπει να γράφονται έτσι: ' + vocab.join(', ') + '.' : ''}`, [{ role: 'user', content: JSON.stringify(segs.map((x) => x.text)) }], 16000);
    const arr = JSON.parse(out.slice(out.indexOf('['), out.lastIndexOf(']') + 1));
    if (Array.isArray(arr) && arr.length === segs.length) { arr.forEach((t, i) => { segs[i].text = String(t); }); render(); status('Το κείμενο διορθώθηκε. Έλεγξέ το πριν το προσθέσεις.'); }
    else status('Η διόρθωση δεν ολοκληρώθηκε (μη αναμενόμενη απάντηση).');
  } catch (e) { status(escHtml(e.message || String(e))); }
  b.disabled = false; b.textContent = '✨ Διόρθωση με Claude';
}
function pane() {
  let p = $('#trPane');
  if (!p) {
    document.body.insertAdjacentHTML('beforeend', `<aside id="trPane" class="tr-pane"><div class="side-h">Απομαγνητοφώνηση <button class="btn sm" id="trClose">×</button></div>
      <div class="tr-body"><p class="muted small">Η αναγνώριση γίνεται στον υπολογιστή σου· ο ήχος δεν στέλνεται πουθενά. Την πρώτη φορά κατεβαίνει το μοντέλο ομιλίας (περίπου 80–250 MB).</p>
      <div class="ms-row"><label>Γλώσσα</label><select id="trLang" class="select"><option value="greek">Ελληνικά</option><option value="english">Αγγλικά</option><option value="">Αυτόματη</option></select></div>
      <div class="ms-row"><label>Ποιότητα</label><select id="trQ" class="select"><option value="fast">Γρήγορη</option><option value="accurate">Ακριβέστερη (πιο αργή)</option><option value="best">Μέγιστη ακρίβεια (μεγάλο μοντέλο, ~600 MB)</option></select></div>
      <label class="tg small"><input type="checkbox" id="trSpk"> Διάκριση ομιλητών (έως 3)</label><br><label class="tg small"><input type="checkbox" id="trClean" checked> Βελτίωση ήχου (κανονικοποίηση έντασης, φίλτρο χαμηλών)</label>
      <div class="ms-row"><button class="pill primary" id="trUpload"><i data-lucide="file-up"></i> Αποστολή ήχου</button><button class="pill" id="trRec"><i data-lucide="mic"></i> Έναρξη εγγραφής</button></div>
      <div id="trStatus" class="muted small"></div><div id="trList" class="tr-list no-i18n"></div>
      <div class="ms-row" id="trActions" hidden><button class="pill primary" id="trAdd">Προσθήκη στο έγγραφο</button><button class="pill" id="trFix" title="Διόρθωση λέξεων που αναγνωρίστηκαν λάθος, στίξη και ονόματα, με βάση τα συμφραζόμενα">✨ Διόρθωση με Claude</button><label class="tg small"><input type="checkbox" id="trTimes" checked> Με χρονοσφραγίδες</label></div></div></aside>`);
    p = $('#trPane'); icons();
    $('#trClose').onclick = () => { p.hidden = true; };
    $('#trLang').value = store.get('trLang', 'greek'); $('#trLang').onchange = (e) => store.set('trLang', e.target.value);
    $('#trQ').value = store.get('trQ', 'fast'); $('#trQ').onchange = (e) => store.set('trQ', e.target.value);
    $('#trUpload').onclick = async () => { const f = await P.openFile(); if (!f) return; if (!/\.(mp3|wav|m4a|mp4|ogg|oga|webm|aac|flac|wma)$/i.test(f.name)) return toast('Επίλεξε αρχείο ήχου (mp3, wav, m4a, mp4, ogg, webm, flac).'); run(f.data, f.name); };
    $('#trRec').onclick = toggleRec;
    $('#trAdd').onclick = () => addToDoc($('#trTimes').checked);
    $('#trFix').onclick = fixWithClaude;
    $('#trSpk').checked = store.get('trSpk', false); $('#trSpk').onchange = (e) => store.set('trSpk', e.target.checked);
    $('#trClean').checked = store.get('trClean', true); $('#trClean').onchange = (e) => store.set('trClean', e.target.checked);
  }
  p.hidden = false; return p;
}
const status = (t) => { const s = $('#trStatus'); if (s) s.innerHTML = t; };
async function run(buf, name) {
  status('Αποκωδικοποίηση ήχου…');
  let audio; try { audio = await decode(buf); } catch { return status('Δεν ήταν δυνατή η ανάγνωση του αρχείου ήχου.'); }
  status(`Φόρτωση μοντέλου ομιλίας…`);
  let p; try { p = await getPipe(store.get('trQ', 'fast'), (e) => { if (e.status === 'progress' && e.total) status(`Λήψη μοντέλου: ${Math.round((e.loaded / e.total) * 100)}% (${escHtml(String(e.file || ''))})`); }); }
  catch (e) { return status('Δεν ήταν δυνατή η φόρτωση του μοντέλου: ' + escHtml(e.message || String(e))); }
  status(`Απομαγνητοφώνηση «${escHtml(name || 'εγγραφή')}» (${ts(audio.duration)})… Αυτό μπορεί να διαρκέσει όσο και ο ήχος.`);
  const lang = store.get('trLang', 'greek');
  try {
    if (store.get('trClean', true)) cleanAudio(audio.data);
    const out = await p(audio.data, { chunk_length_s: 30, stride_length_s: 5, return_timestamps: true, ...(lang ? { language: lang, task: 'transcribe' } : {}) });
    segs = (out.chunks || [{ text: out.text, timestamp: [0, audio.duration] }]).map((c) => ({ t: c.timestamp?.[0] ?? 0, e: c.timestamp?.[1] ?? null, text: applyVocab(String(c.text || '').trim()) })).filter((x) => x.text && !/^(\[.*\]|\(.*\)|♪+|υπότιτλοι.*|subtitles.*)$/i.test(x.text));
    if (store.get('trSpk', false)) { status('Διάκριση ομιλητών…'); try { await speakers(audio.data); } catch (e) { console.warn('diarization', e); status('Η διάκριση ομιλητών δεν ήταν δυνατή: ' + escHtml(e.message || String(e))); } }
    render(); status(`Ολοκληρώθηκε: ${segs.length} τμήματα.`);
  } catch (e) { status('Η απομαγνητοφώνηση απέτυχε: ' + escHtml(e.message || String(e))); }
}
function render() {
  $('#trList').innerHTML = segs.map((s, i) => `<div class="tr-seg"><span class="tr-t">${ts(s.t)}${s.speaker ? `<br><b class="tr-spk">${escHtml(s.speaker)}</b>` : ''}</span><div contenteditable="true" data-i="${i}">${escHtml(s.text)}</div><button class="btn sm" data-add="${i}" title="Προσθήκη αυτού του τμήματος">+</button></div>`).join('');
  $('#trList').querySelectorAll('[contenteditable]').forEach((el) => el.addEventListener('input', () => { segs[+el.dataset.i].text = el.textContent; }));
  $('#trList').querySelectorAll('[data-add]').forEach((b) => b.onclick = () => insert([segs[+b.dataset.add]], $('#trTimes').checked));
  $('#trActions').hidden = !segs.length;
}
function insert(list, times) { const html = list.map((s) => `<p>${times ? `<strong>${ts(s.t)}</strong> ` : ''}${s.speaker ? `<strong>${escHtml(s.speaker)}:</strong> ` : ''}${escHtml(s.text)}</p>`).join(''); editor.chain().focus().insertContent(html).run(); }
function addToDoc(times) { if (!segs.length) return; insert(segs, times); toast('Η απομαγνητοφώνηση προστέθηκε στο έγγραφο.'); }
async function toggleRec() {
  if (rec) { rec.stop(); return; }
  try {
    const stream = await navigator.mediaDevices.getUserMedia({ audio: true }); const chunks = []; rec = new MediaRecorder(stream);
    rec.ondataavailable = (e) => chunks.push(e.data);
    rec.onstop = async () => { stream.getTracks().forEach((t) => t.stop()); rec = null; $('#trRec').innerHTML = '<i data-lucide="mic"></i> Έναρξη εγγραφής'; icons(); const blob = new Blob(chunks, { type: chunks[0]?.type || 'audio/webm' }); run(await blob.arrayBuffer(), 'εγγραφή'); };
    rec.start(); $('#trRec').innerHTML = '<i data-lucide="square"></i> Διακοπή εγγραφής'; icons(); status('Εγγραφή… πάτησε «Διακοπή εγγραφής» όταν τελειώσεις.');
  } catch { toast('Δεν δόθηκε πρόσβαση στο μικρόφωνο.', null, true); }
}
export function init() {
  commands.transcribe = () => { closeMenus(); pane(); };
  const dict = document.querySelector('[data-cmd="dictate"]');
  if (dict && !document.querySelector('[data-cmd="transcribe"]')) dict.insertAdjacentHTML('afterend', '<button class="btn big" data-cmd="transcribe" title="Απομαγνητοφώνηση ήχου σε κείμενο (τοπικά)"><i data-lucide="audio-lines"></i><span>Απομαγνητοφώνηση</span></button>');
  icons();
}
