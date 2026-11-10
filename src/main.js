// DOC — εκκίνηση της εφαρμογής.
import './core/migrate.js';
import './style.css';
import { $, $$, commands, defaultPage, escHtml, state, store } from './app/context.js';
import { editor, hooks } from './app/editor.js';
import { setDirty, setDocName, toast } from './app/ui.js';
import { icons } from './core/icons.js';
import { hasPendingUpdate, installPending, scheduleUpdates } from './core/updates.js';
import { layoutPageBreaks } from './editor/layout.js';
import { clearDraft, confirmDiscard, loadFile, noteChange, serialize, setDocContent, updateUI } from './ui/file.js';
import { refreshPages, refreshStatus, refreshToolbar, refreshWordsSoon } from './ui/home.js';
import { applyPage, applyTheme, drawRuler, drawVRulerSoon, editHeaderFooter, setZoom, syncLayoutFromDoc } from './ui/page.js';
import { init as initRuler } from './ui/ruler.js';
import { init as initContextMenu } from './ui/contextmenu.js';
import { init as initBackstage, whatsNew } from './ui/backstage.js';
import { init as initProperties } from './ui/properties.js';
import { init as initShare } from './ui/share.js';
import { init as initFindDialog } from './ui/finddialog.js';
import { init as initStyles } from './ui/styles.js';
import { init as initLists } from './ui/lists.js';
import { init as initClipboard } from './ui/clipboard.js';
import { init as initFields } from './ui/fields.js';
import { init as initInsertExtra } from './ui/insertextra.js';
import { init as initDesign2 } from './ui/design2.js';
import { init as initArrange } from './ui/arrange.js';
import { init as initPageSetup } from './ui/pagesetup.js';
import { init as initRefs2 } from './ui/refs2.js';
import { init as initMailings2 } from './ui/mailings2.js';
import { init as initReview2 } from './ui/review2.js';
import { init as initView2 } from './ui/view2.js';
import { init as initTables10 } from './ui/tables10.js';
import { init as initPicture10 } from './ui/picture10.js';
import { init as initDeveloper } from './ui/developer.js';
import { init as initEditing12 } from './ui/editing12.js';
import { init as initCollab13 } from './ui/collab13.js';
import { init as initLang15 } from './ui/lang15.js';
import { init as initA11y16 } from './ui/a11y16.js';
import { init as initDraw17 } from './ui/draw17.js';
import { init as initPageInk } from './ui/pageink.js';
import { init as initShapes13 } from './ui/shapes13.js';
import { init as initSignatures } from './ui/signatures.js';
import { init as initVba } from './vba/macros.js';
import { init as initGrammar } from './ui/grammarui.js';
import { init as initOle } from './ui/ole.js';
import { init as initTranscribe } from './ui/transcribe.js';
import { init as initDictation } from './ui/dictation.js';
import { init as initDocWin } from './ui/docwin.js';
import { init as initDocTranslate } from './ui/doctranslate.js';
import { init as initResearcher } from './ui/researcher.js';
import { init as initOffice } from './ui/office.js';
import { init as initActiveX } from './ui/activexui.js';
import { init as initCollab } from './ui/collab.js';
import { init as initFormats18 } from './ui/formats18.js';
import { init as initCustomize19 } from './ui/customize19.js';
import { init as initSec20 } from './ui/sec20.js';
import { init as initPartB1 } from './ui/partB1.js';
import { init as initPartB2 } from './ui/partB2.js';
import { init as initPartB3 } from './ui/partB3.js';
import { init as initPartB4 } from './ui/partB4.js';
import { init as initPartB5 } from './ui/partB5.js';
import { init as initPartB6 } from './ui/partB6.js';
import { init as initModel3d } from './ui/model3d.js';
import { init as initMultiWindow } from './ui/multiwindow.js';
import { init as initMasterDoc } from './ui/masterdoc.js';
import { highlightActiveComment, refreshSidesSoon } from './ui/panes.js';
import { renderReviewPaneSoon } from './ui/review.js';
import * as P from './core/platform.js';
import { init as initHome } from './ui/home.js';
import { init as initPage } from './ui/page.js';
import { init as initFile } from './ui/file.js';
import { init as initFind } from './ui/find.js';
import { init as initCommands } from './ui/commands.js';
import { init as initShortcuts } from './ui/shortcuts.js';
import { init as initMenus } from './ui/menus.js';
import { init as initInsert } from './ui/insert.js';
import { init as initDesign } from './ui/design.js';
import { init as initReferences } from './ui/references.js';
import { init as initReview } from './ui/review.js';
import { init as initView } from './ui/view.js';
import { init as initClaude } from './ui/claude.js';
import { init as initMailings } from './ui/mailings.js';
import { init as initOptions, OPTS } from './ui/options.js';
import { loadPolicies, applyPolicyUI, init as initPolicies } from './ui/policies.js';
await loadPolicies();
import { initI18n } from './core/i18n.js';
await initI18n();
import { init as initRibbon } from './ui/ribbon.js';
import { init as initPrint } from './ui/print.js';

// Σειρά αρχικοποίησης της διεπαφής
initHome();
initPage();
initFile();
initFind();
initCommands();
initShortcuts();
initMenus();
initInsert();
initDesign();
initReferences();
initReview();
initView();
initClaude();
initMailings();
initOptions();
initRibbon();
initPrint();
initRuler();
initContextMenu();
initBackstage();
initProperties();
initShare();
initFindDialog();
initStyles();
initLists();
initClipboard();
initFields();
initInsertExtra();
initDesign2();
initArrange();
initPageSetup();
initRefs2();
initMailings2();
initReview2();
initView2();
initTables10();
initPicture10();
initDeveloper();
initEditing12();
initCollab13();
initLang15();
initA11y16();
initDraw17();
initPageInk();
initFormats18();
initCustomize19();
initSec20();
initPartB1();
initPartB2();
initPartB3();
initPartB4();
initPartB5();
initPartB6();
initModel3d();
initMultiWindow();
initMasterDoc();
initShapes13();
initSignatures();
initVba();
initGrammar();
initOle();
initTranscribe();
initDictation();
initDocTranslate();
initResearcher();
initOffice();
initActiveX();
initCollab();
initDocWin();
initPolicies(); applyPolicyUI(OPTS);

if (import.meta.env.DEV || import.meta.env.VITE_SELFTEST) window.__doc = { editor, serialize, loadFile, state, applyPage, commands, pdfTools: () => import('./ui/print.js').then((m) => m.pdfTools), pdfLib: () => import('pdf-lib'), docx: async () => ({ ...(await import('./io/docx-export.js')), ...(await import('./io/docx-import.js')) }), pageForExport: () => import('./ui/file.js').then((m) => m.pageForExport?.()), layout: () => import('./editor/pagelayout.js') };
/* ================= Startup ================= */
hooks.update = () => {
  noteChange(); setDirty(true);
  refreshWordsSoon(); refreshPages(); refreshSidesSoon(); renderReviewPaneSoon(); drawVRulerSoon();
  layoutPageBreaks(editor);
};
hooks.selection = () => { refreshToolbar(); drawRuler(); highlightActiveComment(); if (editor.state.selection.empty) $('#miniBar').hidden = true; };
hooks.transaction = ({ transaction }) => { refreshToolbar(); if (transaction.docChanged) drawRuler(); if (transaction.getMeta('history$')) syncLayoutFromDoc(); if (transaction.getMeta('pageBreakLayout')) refreshPages(); };
hooks.headerClick = (e) => editHeaderFooter('header', { pageNumber: e?.pageNumber || 1 });
hooks.footerClick = (e) => editHeaderFooter('footer', { pageNumber: e?.pageNumber || 1 });
(async function start() {
  icons();
  if (P.isDesktop) { $('#winctl').hidden = false; P.fitWindowToScreen(); }
  else $$('[data-tauri-drag-region]').forEach((el) => el.removeAttribute('data-tauri-drag-region'));
  $('#rulerWrap').hidden = !store.get('ruler', true);
  if (store.get('appTheme', null) == null && store.get('dark', null) != null) store.set('appTheme', store.get('dark') ? 'black' : 'light');
  applyTheme();
  window.matchMedia?.('(prefers-color-scheme: dark)').addEventListener?.('change', applyTheme);
  // η εκτύπωση βγαίνει πάντα σε λευκό χαρτί
  window.addEventListener('beforeprint', () => document.documentElement.classList.remove('page-dark'));
  window.addEventListener('afterprint', applyTheme);
  applyPage(); setZoom(100); refreshToolbar(); refreshStatus();
  $('#appVersion').textContent = await P.appVersion().catch(() => '—');

  const secondary = new URLSearchParams(location.search).has('docview');
  const openArg = new URLSearchParams(location.search).get('open');
  const f = secondary ? null : openArg ? await P.readPath(openArg).catch(() => null) : await P.startupFile().catch(() => null);
  if (f) await loadFile(f);
  else if (!secondary) {
    const d = store.get('draft', null);
    if (d?.html && d.html !== '<p></p>') {
      toast(`Βρέθηκε μη αποθηκευμένο έγγραφο «${escHtml(d.name)}» (${new Date(d.at).toLocaleString('el-GR')}).`, [
        { label: 'Επαναφορά', primary: true, run: () => { setDocContent(d.html); state.page = { ...defaultPage(), ...(d.page || {}) }; applyPage(); setDocName(d.name, d.path); setDirty(true); refreshStatus(); } },
        { label: 'Απόρριψη', run: clearDraft },
      ]);
    }
  }
  setDocName(state.name, state.path); setDirty(state.dirty);

  P.onOpenFileRequest(async (file) => { if (await confirmDiscard()) loadFile(file); });
  P.onCloseRequested(async () => {
    if (secondary) return true;
    if (!(await confirmDiscard())) return false;
    clearDraft();
    if (hasPendingUpdate()) { try { await installPending(false); } catch (e) { console.warn(e); } }
    return true;
  });
  if (!secondary) { scheduleUpdates(updateUI); setTimeout(() => whatsNew(), 1500); }
})();
