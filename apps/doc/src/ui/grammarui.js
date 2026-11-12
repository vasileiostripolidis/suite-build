// Γραμματικός έλεγχος: ρυθμίσεις, παράβλεψη, σύνδεση με τον επεξεργαστή.
import { $, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { grammarPlugin, grammarKey } from '../editor/grammar.js';

const ignored = new Set();
export function ignore(frag, msg) { ignored.add(frag + '|' + msg); refresh(); }
// «Να μη γίνεται έλεγχος για αυτό το ζήτημα»: ο κανόνας ταυτοποιείται από το μήνυμα (χωρίς τα στοιχεία σε «»)
export const ruleKey = (msg) => String(msg || '').replace(/«[^»]*»/g, '«»').replace(/“[^”]*”/g, '“”');
export function disableRule(msg) { const off = new Set(store.get('grammarOff', [])); off.add(ruleKey(msg)); store.set('grammarOff', [...off]); refresh(); }
export function refresh() { editor.view.dispatch(editor.state.tr.setMeta(grammarKey, 'rebuild').setMeta('addToHistory', false).setMeta('preventTrack', true)); }
export function init() {
  editor.registerPlugin(grammarPlugin({ enabled: () => store.get('grammarAsYouType', true) && !document.body.classList.contains('hide-grammar'), ignored: () => ignored, off: () => new Set(store.get('grammarOff', [])), ruleKey }));
  const spellRow = [...document.querySelectorAll('[data-opt-page="proofing"] .setting')].find((s) => /Έλεγχος ορθογραφίας κατά την πληκτρολόγηση/.test(s.textContent));
  spellRow?.insertAdjacentHTML('afterend', '<h3>Κατά τη διόρθωση της γραμματικής</h3><div class="setting"><div><b>Σήμανση γραμματικών λαθών κατά την πληκτρολόγηση</b><small>Ελληνικά (τελικό -ν, τονισμός μονοσύλλαβων, στίξη, κεφαλαία) και αγγλικά (a/an, συμφωνία υποκειμένου-ρήματος, than/then κ.ά.). Ο έλεγχος γίνεται στον υπολογιστή σου.</small></div><label class="switch"><input type="checkbox" id="optGrammar" /><span></span></label></div><div class="setting"><div><b>Απόκρυψη γραμματικών λαθών μόνο σε αυτό το έγγραφο</b></div><label class="switch"><input type="checkbox" id="optHideGrammar" /><span></span></label></div>');
  $('#optGrammar')?.closest('.setting')?.insertAdjacentHTML('afterend', '<div class="setting"><div><b>Ζητήματα που δεν ελέγχονται</b><small>Κανόνες που απενεργοποίησες με «Να μη γίνεται έλεγχος για αυτό το ζήτημα».</small></div><button type="button" class="pill sm" id="optGrammarReset">Επαναφορά</button></div>');
  const rs = $('#optGrammarReset'); if (rs) rs.onclick = () => { store.set('grammarOff', []); refresh(); rs.textContent = 'Έγινε επαναφορά'; };
  const g = $('#optGrammar'); if (g) { g.checked = store.get('grammarAsYouType', true); g.onchange = () => { store.set('grammarAsYouType', g.checked); refresh(); }; }
  const h = $('#optHideGrammar'); if (h) h.onchange = () => { document.body.classList.toggle('hide-grammar', h.checked); refresh(); };
  window.addEventListener('doc-opened', () => { ignored.clear(); if (h) h.checked = false; document.body.classList.remove('hide-grammar'); setTimeout(refresh, 300); });
}
