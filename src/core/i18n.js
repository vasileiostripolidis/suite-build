// Γλώσσα εμφάνισης της εφαρμογής (Ελληνικά / English).
// Η διεπαφή είναι γραμμένη στα ελληνικά· στα αγγλικά μεταφράζονται τα κείμενα της διεπαφής (κείμενο, τίτλοι, placeholders)
// τη στιγμή που εμφανίζονται, χωρίς να αγγίζεται ποτέ το περιεχόμενο του εγγράφου.
const KEY = 'grafida.uiLang';
const GREEK = /[\u0370-\u03ff\u1f00-\u1fff]/;
const ATTRS = ['title', 'placeholder', 'aria-label', 'data-tip', 'data-title'];
// περιοχές με περιεχόμενο του χρήστη/εγγράφου που δεν μεταφράζονται ποτέ
const SKIP = '.ProseMirror, [contenteditable="true"], [contenteditable=""], textarea, script, style, .sd-doc, #printPages, .no-i18n, .cm-text, .comment-body, .hf-edit-area, #inkSvg, .preview-doc, #navList a, #commentList .who, #commentList .c-main, #commentList .quote, #commentList .replies .c-main, .fr-row .ctx, .fr-body .ctx, .rv-row .txt, .src-docs .sd-doc, .preview, .mm-preview, [data-doc-text]';

export function uiLang() { try { return JSON.parse(localStorage.getItem(KEY)) || 'el'; } catch { return 'el'; } }
export function setUiLang(l) { try { localStorage.setItem(KEY, JSON.stringify(l)); } catch { /* */ } }

let dict = null; let re = null; let lower = null;
const norm = (s) => s.replace(/\s+/g, ' ').trim();
function buildRe() {
  const keys = Object.keys(dict).filter((k) => k.length > 1).sort((a, b) => b.length - a.length);
  re = new RegExp('(?<![\\p{L}\\p{N}])(?:' + keys.map((k) => k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/ /g, '\\s+')).join('|') + ')(?![\\p{L}\\p{N}])', 'gu');
  lower = new Map(Object.keys(dict).map((k) => [k.toLocaleLowerCase('el'), dict[k]]));
}
/** Μετάφραση ενός κειμένου της διεπαφής (κρατά τα αρχικά/τελικά κενά). */
export function tr(s) {
  if (!dict || !s || !GREEK.test(s)) return s;
  const m = s.match(/^(\s*)([\s\S]*?)(\s*)$/); const core = norm(m[2]);
  const hit = dict[core]; if (hit != null) return m[1] + hit + m[3];
  if (!re) buildRe();
  const out = m[2].replace(re, (x) => dict[norm(x)] ?? lower.get(norm(x).toLocaleLowerCase('el')) ?? x);
  // μισομεταφρασμένο κείμενο (μείγμα ελληνικών/αγγλικών) είναι χειρότερο από το αρχικό
  if (GREEK.test(out)) return s;
  return m[1] + out + m[3];
}
const skip = (el) => !el || (el.closest && el.closest(SKIP));
function textNode(n) { const p = n.parentElement; if (skip(p)) return; const v = n.nodeValue; if (!GREEK.test(v)) return; const t = tr(v); if (t !== v) n.nodeValue = t; }
function element(el) {
  if (skip(el)) return;
  if (el.dataset?.en && el.textContent !== el.dataset.en) { el.textContent = el.dataset.en; return; }
  for (const a of ATTRS) { const v = el.getAttribute?.(a); if (v && GREEK.test(v)) { const t = tr(v); if (t !== v) el.setAttribute(a, t); } }
  if (el.tagName === 'INPUT' && (el.type === 'button' || el.type === 'submit') && GREEK.test(el.value)) el.value = tr(el.value);
}
function walk(root) {
  if (root.nodeType === 3) return textNode(root);
  if (root.nodeType !== 1 || skip(root)) return;
  element(root);
  const w = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, { acceptNode: (n) => (n.nodeType === 1 && n.matches?.(SKIP) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
  let n; while ((n = w.nextNode())) { if (n.nodeType === 3) textNode(n); else element(n); }
}

/** Ενεργοποιεί τα αγγλικά αν έχουν επιλεγεί. Καλείται νωρίς στην εκκίνηση. */
export async function initI18n() {
  if (uiLang() !== 'en') return false;
  dict = (await import('./i18n-en.json')).default;
  document.documentElement.lang = 'en';
  walk(document.body); document.title = tr(document.title);
  new MutationObserver((muts) => {
    for (const m of muts) {
      if (m.type === 'childList') m.addedNodes.forEach(walk);
      else if (m.type === 'characterData') textNode(m.target);
      else if (m.type === 'attributes') element(m.target);
    }
  }).observe(document.body, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ATTRS });
  new MutationObserver(() => { const t = tr(document.title); if (t !== document.title) document.title = t; }).observe(document.querySelector('title'), { childList: true, characterData: true, subtree: true });
  // εγγενή παράθυρα του προγράμματος περιήγησης
  for (const f of ['alert', 'confirm', 'prompt']) { const o = window[f].bind(window); window[f] = (msg, ...a) => o(tr(String(msg ?? '')), ...a); }
  window.__grafidaTr = tr;
  return true;
}
