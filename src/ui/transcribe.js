// Απομαγνητοφώνηση (όπως το «Απομαγνητοφώνηση» του Word): ηχογράφηση ή αρχείο ήχου → κείμενο με χρονοσφραγίδες.
// Η αναγνώριση γίνεται τοπικά στον υπολογιστή με το μοντέλο Whisper (transformers.js, Apache-2.0)· το μοντέλο
// κατεβαίνει μία φορά και κρατιέται στην προσωρινή μνήμη. Ο ήχος δεν στέλνεται πουθενά.
import { $, commands, escHtml, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';
import * as P from '../core/platform.js';

const MODELS = { fast: 'onnx-community/whisper-base', accurate: 'onnx-community/whisper-small' };
let pipe = null; let pipeKey = '';
export async function getPipe(quality, onProgress) {
  const key = quality; if (pipe && pipeKey === key) return pipe;
  const T = await import('@huggingface/transformers');
  T.env.allowLocalModels = false; T.env.useBrowserCache = true;
  T.env.backends.onnx.wasm.wasmPaths = new URL('ort/', location.href).href;
  T.env.backends.onnx.wasm.numThreads = self.crossOriginIsolated ? Math.min(4, navigator.hardwareConcurrency || 2) : 1;
  pipe = await T.pipeline('automatic-speech-recognition', MODELS[quality] || MODELS.fast, { dtype: { encoder_model: 'q8', decoder_model_merged: 'q8' }, progress_callback: onProgress });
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
function pane() {
  let p = $('#trPane');
  if (!p) {
    document.body.insertAdjacentHTML('beforeend', `<aside id="trPane" class="tr-pane"><div class="side-h">Απομαγνητοφώνηση <button class="btn sm" id="trClose">×</button></div>
      <div class="tr-body"><p class="muted small">Η αναγνώριση γίνεται στον υπολογιστή σου· ο ήχος δεν στέλνεται πουθενά. Την πρώτη φορά κατεβαίνει το μοντέλο ομιλίας (περίπου 80–250 MB).</p>
      <div class="ms-row"><label>Γλώσσα</label><select id="trLang" class="select"><option value="greek">Ελληνικά</option><option value="english">Αγγλικά</option><option value="">Αυτόματη</option></select></div>
      <div class="ms-row"><label>Ποιότητα</label><select id="trQ" class="select"><option value="fast">Γρήγορη</option><option value="accurate">Ακριβέστερη (πιο αργή)</option></select></div>
      <div class="ms-row"><button class="pill primary" id="trUpload"><i data-lucide="file-up"></i> Αποστολή ήχου</button><button class="pill" id="trRec"><i data-lucide="mic"></i> Έναρξη εγγραφής</button></div>
      <div id="trStatus" class="muted small"></div><div id="trList" class="tr-list no-i18n"></div>
      <div class="ms-row" id="trActions" hidden><button class="pill primary" id="trAdd">Προσθήκη στο έγγραφο</button><label class="tg small"><input type="checkbox" id="trTimes" checked> Με χρονοσφραγίδες</label></div></div></aside>`);
    p = $('#trPane'); icons();
    $('#trClose').onclick = () => { p.hidden = true; };
    $('#trLang').value = store.get('trLang', 'greek'); $('#trLang').onchange = (e) => store.set('trLang', e.target.value);
    $('#trQ').value = store.get('trQ', 'fast'); $('#trQ').onchange = (e) => store.set('trQ', e.target.value);
    $('#trUpload').onclick = async () => { const f = await P.openFile(); if (!f) return; if (!/\.(mp3|wav|m4a|mp4|ogg|oga|webm|aac|flac|wma)$/i.test(f.name)) return toast('Επίλεξε αρχείο ήχου (mp3, wav, m4a, mp4, ogg, webm, flac).'); run(f.data, f.name); };
    $('#trRec').onclick = toggleRec;
    $('#trAdd').onclick = () => addToDoc($('#trTimes').checked);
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
    const out = await p(audio.data, { chunk_length_s: 30, stride_length_s: 5, return_timestamps: true, ...(lang ? { language: lang, task: 'transcribe' } : {}) });
    segs = (out.chunks || [{ text: out.text, timestamp: [0, audio.duration] }]).map((c) => ({ t: c.timestamp?.[0] ?? 0, text: String(c.text || '').trim() })).filter((x) => x.text);
    render(); status(`Ολοκληρώθηκε: ${segs.length} τμήματα.`);
  } catch (e) { status('Η απομαγνητοφώνηση απέτυχε: ' + escHtml(e.message || String(e))); }
}
function render() {
  $('#trList').innerHTML = segs.map((s, i) => `<div class="tr-seg"><span class="tr-t">${ts(s.t)}</span><div contenteditable="true" data-i="${i}">${escHtml(s.text)}</div><button class="btn sm" data-add="${i}" title="Προσθήκη αυτού του τμήματος">+</button></div>`).join('');
  $('#trList').querySelectorAll('[contenteditable]').forEach((el) => el.addEventListener('input', () => { segs[+el.dataset.i].text = el.textContent; }));
  $('#trList').querySelectorAll('[data-add]').forEach((b) => b.onclick = () => insert([segs[+b.dataset.add]], $('#trTimes').checked));
  $('#trActions').hidden = !segs.length;
}
function insert(list, times) { const html = list.map((s) => `<p>${times ? `<strong>${ts(s.t)}</strong> ` : ''}${escHtml(s.text)}</p>`).join(''); editor.chain().focus().insertContent(html).run(); }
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
