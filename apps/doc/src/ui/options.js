// Επιλογές εφαρμογής.
import { $, $$, commands, state, store } from '../app/context.js';
import { dialog, toast } from '../app/ui.js';
import { acCfg } from '../editor/autocorrect.js';
import { refreshClaudePane } from './claude.js';
import { clearDraft, openBackstage, refreshUser, save } from './file.js';
import { applyTheme, drawRuler, drawVRuler } from './page.js';
import * as P from '../core/platform.js';

export const OPTS = {
  userInitials: ['initials', ''], appTheme: ['appTheme', 'system'], uiLang: ['uiLang', 'el'], optNeverPageDark: ['neverPageDark', false], optMiniBar: ['miniBar', true], optStartScreen: ['startScreen', false],
  optMarks: ['alwaysMarks', false], optHidden: ['showHidden', true], optPrintBg: ['printBg', true], optPrintHidden: ['printHidden', false],
  acCaps: ['acCaps', true], acQuotes: ['acQuotes', true], acSymbols: ['acSymbols', true], acList: ['acList', 'κλπ = κ.λπ.\nπχ = π.χ.\nαπο = από\nκαι και = και'],
  autoSaveSec: ['autoSaveSec', '30'], defaultFormat: ['defaultFormat', 'docx'], optRecovery: ['recovery', true], defaultFont: ['defaultFont', 'Calibri'],
  defaultSize: ['defaultSize', 11], optUnit: ['unit', 'cm'], optRecentN: ['recentN', 12], optCtrlClick: ['ctrlClick', true],
  claudeKey: ['claudeKey', ''], claudeModel: ['claudeModel', 'claude-sonnet-5-5'], claudeTrack: ['claudeTrack', false], claudeDisabled: ['claudeDisabled', false], claudePreviewOpt: ['claudePreview', true], optRemoteImg: ['remoteImg', true], optBackup: ['backupCopy', false], optUpdFields: ['printUpdateFields', true], optReverse: ['printReverse', false], optDraft: ['printDraft', false], optFieldCodes: ['printFieldCodes', false], optScaleA4: ['printScaleA4', true], updChannel: ['updChannel', 'stable'],
};
export function loadOptions() {
  for (const [id, [k, d]] of Object.entries(OPTS)) { const el = document.getElementById(id); if (!el) continue; const v = store.get(k, d); if (el.type === 'checkbox') el.checked = !!v; else el.value = v; }
}
function applyOptions() {
  const t = store.get('appTheme', 'system');
  applyTheme();
  document.body.classList.toggle('show-marks', !!store.get('alwaysMarks', false));
  document.body.classList.toggle('hide-hidden', !store.get('showHidden', true));
  document.body.classList.toggle('print-no-bg', !store.get('printBg', true));
  document.body.classList.toggle('print-hidden', !!store.get('printHidden', false));
  acCfg.caps = store.get('acCaps', true); acCfg.quotes = store.get('acQuotes', true); acCfg.symbols = store.get('acSymbols', true);
  acCfg.list = Object.fromEntries(String(store.get('acList', OPTS.acList[1])).split('\n').map((l) => l.split('=').map((x) => x.trim())).filter((x) => x.length === 2 && x[0]));
  acCfg.lang = () => state.lang || 'el';
  refreshUser(); refreshClaudePane(); document.querySelectorAll('[data-cmd="claudePane"]').forEach((b) => { b.hidden = !!store.get('claudeDisabled', false); }); drawRuler(); drawVRuler();
}

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  /* ---------- Επιλογές ---------- */
  $('#optNav').addEventListener('click', (e) => {
    const b = e.target.closest('[data-opt]'); if (!b) return;
    $$('#optNav [data-opt]').forEach((x) => x.classList.toggle('on', x === b));
    $$('[data-opt-page]').forEach((p) => (p.hidden = p.dataset.optPage !== b.dataset.opt));
  });
  for (const [id, [k]] of Object.entries(OPTS)) {
    const el = document.getElementById(id); if (!el) continue;
    el.addEventListener('change', () => { store.set(k, el.type === 'checkbox' ? el.checked : el.value); applyOptions(); });
  }
  document.getElementById('uiLang')?.addEventListener('change', async (e) => {
    const r = await dialog(e.target.value === 'en' ? 'Display language' : 'Γλώσσα εμφάνισης', e.target.value === 'en' ? '<p>The app will restart in English. Your document is kept as a recovery copy.</p>' : '<p>Η εφαρμογή θα ξεκινήσει ξανά στα ελληνικά. Το έγγραφό σου κρατιέται ως αντίγραφο ανάκτησης.</p>', [{ label: e.target.value === 'en' ? 'Later' : 'Αργότερα', value: 'cancel' }, { label: e.target.value === 'en' ? 'Restart now' : 'Επανεκκίνηση τώρα', value: 'ok', primary: true }]);
    if (r === 'ok') { try { commands.saveDraftNow?.(); } catch { /* */ } location.reload(); }
  });
  commands.clearPrivate = async () => {
    const r = await dialog('Εκκαθάριση', '<p>Να διαγραφούν η λίστα πρόσφατων εγγράφων και τα αντίγραφα ανάκτησης;</p>', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Εκκαθάριση', value: 'ok', danger: true }]);
    if (r === 'ok') { store.set('recent', []); clearDraft(); toast('Έγινε εκκαθάριση.'); }
  };
  // αυτόματη αποθήκευση με επιλεγμένο διάστημα
  setInterval(() => {
    const sec = +store.get('autoSaveSec', 30); const now = Date.now();
    if (!state.dirty || !state.path || !P.isDesktop || !store.get('autoSave', true)) return;
    if (!/\.(docx|txt|html?|md)$/i.test(state.path)) return;
    if (now - (state.lastAuto || 0) >= sec * 1000) { state.lastAuto = now; save(); }
  }, 5000);
  loadOptions();
     applyOptions();
  if (store.get('startScreen', false)) setTimeout(() => { if (!state.path && !state.dirty) openBackstage('home'); }, 300);
}
