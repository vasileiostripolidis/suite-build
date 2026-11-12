// Πολιτικές διαχειριστή (Group Policy / Intune / αρχείο): ρυθμίσεις που επιβάλλει ο οργανισμός.
// Πηγές: μητρώο HKLM/HKCU\SOFTWARE\Policies\DOC (το HKLM υπερισχύει) και %ProgramData%\DOC\policies.json.
// Οι κλειδωμένες ρυθμίσεις δεν αλλάζουν από τον χρήστη (store.get επιστρέφει πάντα την τιμή της πολιτικής).
// η βιβλιοθήκη zip φορτώνεται μόνο όταν χρειαστεί (όχι στην εκκίνηση)
const zipLib = () => import('jszip').then((m) => m.default);
import { $$, commands, escHtml, policyLock, store } from '../app/context.js';
import { closeMenus, dialog, toast } from '../app/ui.js';
import * as P from '../core/platform.js';

/** Ορισμός κάθε πολιτικής: τύπος, περιγραφή και πώς εφαρμόζεται στις ρυθμίσεις. */
export const POLICIES = {
  DisableClaude: { type: 'bool', el: 'Απενεργοποίηση του Claude (όλες οι λειτουργίες AI)', en: 'Disable Claude (all AI features)', apply: (v) => ({ claudeDisabled: !!v }) },
  ClaudeApiKey: { type: 'text', el: 'Κλειδί API του Claude για όλους τους χρήστες', en: 'Claude API key for all users', apply: (v) => ({ claudeKey: String(v) }) },
  ClaudeModel: { type: 'text', el: 'Μοντέλο Claude', en: 'Claude model', apply: (v) => ({ claudeModel: String(v) }) },
  DisableUpdates: { type: 'bool', el: 'Απενεργοποίηση αυτόματων ενημερώσεων', en: 'Disable automatic updates', apply: () => ({}) },
  DisableOnlineContent: { type: 'bool', el: 'Απενεργοποίηση διαδικτυακού περιεχομένου (εικόνες online, Wikipedia, ορισμοί, βίντεο)', en: 'Disable online content (online pictures, Wikipedia, definitions, video)', apply: (v) => (v ? { remoteImg: false } : {}) },
  BlockMacroFiles: { type: 'bool', el: 'Αποκλεισμός ανοίγματος αρχείων με μακροεντολές (.docm/.dotm)', en: 'Block opening macro-enabled files (.docm/.dotm)', apply: (v) => (v ? { fileBlock: { ...store.raw('fileBlock', {}), docm: 'block' } } : {}) },
  BlockFileTypes: { type: 'text', el: 'Αποκλεισμός τύπων αρχείων (π.χ. doc,rtf,html)', en: 'Blocked file types (e.g. doc,rtf,html)', apply: (v) => { const fb = { ...store.raw('fileBlock', {}) }; for (const t of String(v).split(/[,;\s]+/).filter(Boolean)) fb[t.toLowerCase().replace(/^\./, '')] = 'block'; return { fileBlock: { ...(policyLock.fileBlock || {}), ...fb } }; } },
  VBAWarnings: { type: 'number', el: 'Ρυθμίσεις μακροεντολών VBA (1 = ενεργοποίηση όλων, 2 = απενεργοποίηση με ειδοποίηση, 4 = απενεργοποίηση όλων)', en: 'VBA macro settings (1 = enable all, 2 = disable with notification, 4 = disable all)', apply: (v) => ({ macroMode: +v === 1 ? 'enableAll' : +v === 4 ? 'disableAll' : 'notify' }) },
  ForceProtectedView: { type: 'bool', el: 'Υποχρεωτική Προστατευμένη προβολή για αρχεία από το διαδίκτυο και συνημμένα', en: 'Force Protected View for internet files and attachments', apply: (v) => (v ? { protectedView: { internet: true, unsafe: true, attachments: true } } : {}) },
  AutoSave: { type: 'bool', el: 'Αυτόματη αποθήκευση', en: 'AutoSave', apply: (v) => ({ autoSave: !!v }) },
  AutoRecoverMinutes: { type: 'number', el: 'Λεπτά αυτόματης ανάκτησης', en: 'AutoRecover interval (minutes)', apply: (v) => ({ recoveryMin: Math.max(1, +v || 2), recovery: true }) },
  DefaultSaveFormat: { type: 'text', el: 'Προεπιλεγμένη μορφή αποθήκευσης (docx, odt, pdf, rtf…)', en: 'Default save format (docx, odt, pdf, rtf…)', apply: (v) => ({ defaultFormat: String(v).toLowerCase() }) },
  UserName: { type: 'text', el: 'Όνομα χρήστη (συντάκτης)', en: 'User name (author)', apply: (v) => ({ user: String(v) }) },
  UserInitials: { type: 'text', el: 'Αρχικά χρήστη', en: 'User initials', apply: (v) => ({ initials: String(v) }) },
  TrustedLocations: { type: 'text', el: 'Αξιόπιστες θέσεις (φάκελοι χωρισμένοι με ;)', en: 'Trusted locations (folders separated by ;)', apply: (v) => ({ trustedLocations: String(v).split(';').map((x) => x.trim()).filter(Boolean) }) },
  DisableDictation: { type: 'bool', el: 'Απενεργοποίηση υπαγόρευσης', en: 'Disable dictation', apply: () => ({}) },
  KeepVersions: { type: 'number', el: 'Πλήθος εκδόσεων στο ιστορικό εκδόσεων', en: 'Number of versions kept in version history', apply: (v) => ({ keepVersions: Math.max(0, +v || 0) }) },
};
const ONLINE_CMDS = ['onlinePictures', 'stockImages', 'stockIcons', 'searchPane', 'defineWord', 'defineWordFor', 'onlineVideo', 'insertOnlineVideo', 'researcher', 'translatorPane'];
const DICT_CMDS = ['dictate', 'dictateApp'];

export let active = {};
/** Διαβάζει και εφαρμόζει τις πολιτικές. Καλείται πριν από την αρχικοποίηση της διεπαφής. */
export async function loadPolicies() {
  let raw = {};
  try {
    if (P.isDesktop) { const { invoke } = await import('@tauri-apps/api/core'); raw = JSON.parse(await invoke('read_policies')) || {}; }
    else raw = JSON.parse(localStorage.getItem('doc.devPolicies') || '{}');
  } catch (e) { console.warn('policies', e); }
  active = {};
  for (const [k, def] of Object.entries(POLICIES)) {
    const key = Object.keys(raw).find((x) => x.toLowerCase() === k.toLowerCase()); if (key == null) continue;
    let v = raw[key]; if (def.type === 'bool') v = v === true || v === 1 || /^(1|true|yes|ναι)$/i.test(String(v)); if (def.type === 'number') v = +v;
    active[k] = v;
  }
  window.__docPolicies = active;
  for (const k of Object.keys(policyLock)) delete policyLock[k];
  for (const [k, v] of Object.entries(active)) Object.assign(policyLock, POLICIES[k].apply(v));
  return active;
}

/** Μετά την αρχικοποίηση: κλείδωμα στοιχείων της διεπαφής και εντολών. */
export function applyPolicyUI(optsMap = {}) {
  if (!Object.keys(active).length) return;
  const locked = new Set(Object.keys(policyLock));
  for (const [id, [key]] of Object.entries(optsMap)) {
    if (!locked.has(key)) continue; const el = document.getElementById(id); if (!el) continue;
    const v = policyLock[key]; if (el.type === 'checkbox') el.checked = !!v; else el.value = v;
    el.disabled = true; el.title = 'Ρυθμίζεται από τον οργανισμό σας';
    el.closest('.setting')?.classList.add('policy-locked');
  }
  if (active.DisableUpdates) $$('[data-cmd="checkUpdates"], #updFreq, #updAuto').forEach((e) => { e.disabled = true; e.title = 'Οι ενημερώσεις διαχειρίζονται από τον οργανισμό σας'; });
  const block = (names, msg) => { for (const n of names) if (commands[n]) commands[n] = () => toast(msg); };
  if (active.DisableOnlineContent) block(ONLINE_CMDS, 'Το διαδικτυακό περιεχόμενο έχει απενεργοποιηθεί από τον οργανισμό σας.');
  if (active.DisableDictation) { block(DICT_CMDS, 'Η υπαγόρευση έχει απενεργοποιηθεί από τον οργανισμό σας.'); $$('[data-cmd="dictate"], [data-cmd="dictateApp"]').forEach((b) => { b.hidden = true; }); }
  if (active.DisableClaude) $$('[data-cmd="claudePane"], .claude-chips').forEach((b) => { b.hidden = true; });
  // ένδειξη στις Επιλογές
  const opt = document.querySelector('.options-body, #optionsDlg, [data-opt-page="general"]');
  if (opt && !document.getElementById('policyBanner')) opt.insertAdjacentHTML('afterbegin', '<div id="policyBanner" class="policy-banner">🏢 Ορισμένες ρυθμίσεις διαχειρίζεται ο οργανισμός σας. <button class="pill sm" data-cmd="policiesInfo">Λεπτομέρειες</button></div>');
}

async function policiesInfo() {
  closeMenus();
  const rows = Object.entries(active).map(([k, v]) => `<tr><td>${escHtml(POLICIES[k].el)}</td><td><code>${escHtml(k)}</code></td><td>${escHtml(POLICIES[k].type === 'bool' ? (v ? 'Ναι' : 'Όχι') : k === 'ClaudeApiKey' ? '••••••' : String(v))}</td></tr>`).join('');
  const r = await dialog('Πολιτικές οργανισμού', `${rows ? `<table class="src"><thead><tr><th>Ρύθμιση</th><th>Όνομα</th><th>Τιμή</th></tr></thead><tbody>${rows}</tbody></table>` : '<p>Δεν εφαρμόζονται πολιτικές οργανισμού σε αυτόν τον υπολογιστή.</p>'}
    <p class="muted small">Οι διαχειριστές ορίζουν πολιτικές στο μητρώο (<code>HKLM\\SOFTWARE\\Policies\\DOC</code>) μέσω Group Policy/Intune ή με το αρχείο <code>%ProgramData%\\DOC\\policies.json</code>.</p>`,
  [{ label: 'Πρότυπα για διαχειριστές…', value: 'admx' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r === 'admx') exportTemplates();
}

/** Πρότυπα πολιτικής για διαχειριστές: ADMX/ADML (Group Policy, Intune), δείγμα .reg και policies.json. */
export async function exportTemplates() {
  const zip = new (await zipLib())(); const esc = (t) => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  const pol = Object.entries(POLICIES);
  const admx = `<?xml version="1.0" encoding="utf-8"?>
<policyDefinitions xmlns="http://schemas.microsoft.com/GroupPolicy/2006/07/PolicyDefinitions" revision="1.0" schemaVersion="1.0">
  <policyNamespaces><target prefix="doc" namespace="Zefxis.Policies.DOC"/><using prefix="windows" namespace="Microsoft.Policies.Windows"/></policyNamespaces>
  <resources minRequiredRevision="1.0"/>
  <categories><category name="DOC" displayName="$(string.DOC)"/></categories>
  <policies>
${pol.map(([k, d]) => `    <policy name="${k}" class="Both" displayName="$(string.${k})" explainText="$(string.${k}_Help)"${d.type === 'bool' ? '' : ` presentation="$(presentation.${k})"`} key="SOFTWARE\\Policies\\DOC"${d.type === 'bool' ? ` valueName="${k}"` : ''}>
      <parentCategory ref="DOC"/><supportedOn ref="windows:SUPPORTED_Windows_10_0"/>
${d.type === 'bool' ? '      <enabledValue><decimal value="1"/></enabledValue><disabledValue><decimal value="0"/></disabledValue>' : `      <elements>${d.type === 'number' ? `<decimal id="${k}" valueName="${k}" minValue="0" maxValue="100000"/>` : `<text id="${k}" valueName="${k}"/>`}</elements>`}
    </policy>`).join('\n')}
  </policies>
</policyDefinitions>
`;
  const adml = (lang, field, title) => `<?xml version="1.0" encoding="utf-8"?>
<policyDefinitionResources xmlns="http://schemas.microsoft.com/GroupPolicy/2006/07/PolicyDefinitions" revision="1.0" schemaVersion="1.0">
  <displayName>DOC</displayName><description>DOC</description>
  <resources>
    <stringTable>
      <string id="DOC">DOC</string>
${pol.map(([k, d]) => `      <string id="${k}">${esc(d[field])}</string>\n      <string id="${k}_Help">${esc(d[field])}. ${title}</string>`).join('\n')}
    </stringTable>
    <presentationTable>
${pol.filter(([, d]) => d.type !== 'bool').map(([k, d]) => `      <presentation id="${k}">${d.type === 'number' ? `<decimalTextBox refId="${k}">${esc(d[field])}</decimalTextBox>` : `<textBox refId="${k}"><label>${esc(d[field])}</label></textBox>`}</presentation>`).join('\n')}
    </presentationTable>
  </resources>
</policyDefinitionResources>
`;
  zip.file('PolicyDefinitions/DOC.admx', admx);
  zip.file('PolicyDefinitions/el-GR/DOC.adml', adml('el-GR', 'el', 'Ρυθμίζεται κεντρικά και ο χρήστης δεν μπορεί να την αλλάξει.'));
  zip.file('PolicyDefinitions/en-US/DOC.adml', adml('en-US', 'en', 'Set centrally; users cannot change it.'));
  zip.file('policies.json', JSON.stringify({ DisableClaude: false, DisableUpdates: false, DisableOnlineContent: false, BlockMacroFiles: true, ForceProtectedView: true, AutoSave: true, AutoRecoverMinutes: 5, DefaultSaveFormat: 'docx' }, null, 2));
  zip.file('DOC-policies-example.reg', `Windows Registry Editor Version 5.00\r\n\r\n[HKEY_LOCAL_MACHINE\\SOFTWARE\\Policies\\DOC]\r\n"BlockMacroFiles"=dword:00000001\r\n"ForceProtectedView"=dword:00000001\r\n"AutoRecoverMinutes"=dword:00000005\r\n"DefaultSaveFormat"="docx"\r\n`);
  zip.file('README.txt', `Πολιτικές διαχειριστή για το DOC\r\n\r\n1. Group Policy: αντιγράψτε τον φάκελο PolicyDefinitions στο C:\\Windows\\PolicyDefinitions (ή στο Central Store του τομέα). Οι ρυθμίσεις εμφανίζονται στο Πρότυπα διαχείρισης → DOC.\r\n2. Intune: εισαγάγετε το DOC.admx ως «Imported ADMX» και δημιουργήστε προφίλ ρυθμίσεων.\r\n3. Χωρίς τομέα: αντιγράψτε το policies.json στο %ProgramData%\\DOC\\ ή εκτελέστε το .reg.\r\n\r\nΤο μητρώο (HKLM) υπερισχύει του HKCU και του αρχείου. Οι αλλαγές εφαρμόζονται στην επόμενη εκκίνηση του DOC.\r\n`);
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  const ok = await P.saveFile(bytes, { suggestedName: 'DOC-policies.zip' });
  if (ok) toast('Τα πρότυπα πολιτικής αποθηκεύτηκαν.');
}

export function init() { Object.assign(commands, { policiesInfo, policyTemplates: exportTemplates }); }
