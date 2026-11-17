// Προσβασιμότητα: Βοηθός προσβασιμότητας (παράθυρο με κάρτες, γρήγορες διορθώσεις, έλεγχος κατά την εργασία με ένδειξη στη
import { claudeKeyNow } from '../../../../shared/js/claudekey.js';
// γραμμή κατάστασης), διακοσμητικές εικόνες, εναλλακτικό κείμενο με AI, έλεγχος αντίθεσης, καρτέλα «Προσβασιμότητα»,
// επιλογές (ήχοι, συμβουλές οθόνης, υπογράμμιση συνδέσμων, μειωμένη κίνηση), F6 / Ctrl+F1, KeyTips (Alt), ανακοινώσεις.
import { $, $$, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, selectTab, setDirty, toast } from '../app/ui.js';
import { icons } from '../core/icons.js';

/* ---------- αντίθεση χρωμάτων ---------- */
function rgb(c) {
  if (!c) return null; c = String(c).trim();
  if (c.startsWith('#')) { let h = c.slice(1); if (h.length === 3) h = [...h].map((x) => x + x).join(''); return [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16)); }
  const m = c.match(/rgba?\(([^)]+)\)/); if (m) return m[1].split(',').slice(0, 3).map((x) => +x.trim());
  const named = { black: [0, 0, 0], white: [255, 255, 255], red: [255, 0, 0], yellow: [255, 255, 0], gray: [128, 128, 128], grey: [128, 128, 128], silver: [192, 192, 192], lightgray: [211, 211, 211] }; return named[c.toLowerCase()] || null;
}
const lum = ([r, g, b]) => { const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }; return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b); };
export const contrast = (a, b) => { const A = lum(a); const B = lum(b); return (Math.max(A, B) + 0.05) / (Math.min(A, B) + 0.05); };

/* ---------- έλεγχος ---------- */
function scan() {
  const out = []; let lastLevel = 0; let imgs = 0; let heads = 0; let words = 0;
  const pageBg = rgb(state.page.design?.pageColor) || [255, 255, 255];
  editor.state.doc.descendants((n, pos) => {
    if (n.type.name === 'image') {
      imgs++;
      if (!n.attrs.alt && !n.attrs.decorative) out.push({ sev: 'err', cat: 'Λείπει εναλλακτικό κείμενο', pos, text: `Εικόνα ${imgs}${n.attrs.objName ? ` («${n.attrs.objName}»)` : ''}`, fixes: ['alt', 'aiAlt', 'decorative'] });
      if (n.attrs.wrap && !['inline', null, undefined].includes(n.attrs.wrap)) out.push({ sev: 'warn', cat: 'Αντικείμενα εκτός κειμένου', pos, text: `Εικόνα ${imgs}: δεν είναι «Στη γραμμή με το κείμενο»`, fixes: ['inline'] });
    }
    if (n.type.name === 'heading') {
      heads++;
      if (!n.textContent.trim()) out.push({ sev: 'warn', cat: 'Κενές επικεφαλίδες', pos, text: 'Κενή επικεφαλίδα', fixes: ['delete'] });
      if (n.attrs.level > lastLevel + 1) out.push({ sev: 'warn', cat: 'Παράλειψη επιπέδου επικεφαλίδας', pos, text: `«${n.textContent.slice(0, 40)}» (από ${lastLevel || '—'} σε ${n.attrs.level})`, fixes: ['headLevel'], to: lastLevel + 1 });
      lastLevel = n.attrs.level;
    }
    if (n.type.name === 'table') {
      const first = n.firstChild; if (first && !first.firstChild?.type.name.includes('Header')) out.push({ sev: 'err', cat: 'Πίνακας χωρίς κεφαλίδα', pos, text: `Πίνακας με ${n.childCount} γραμμές`, fixes: ['tableHeader'] });
      let merged = false; n.descendants((c) => { if ((c.attrs?.colspan || 1) > 1 || (c.attrs?.rowspan || 1) > 1) merged = true; return !merged; }); if (merged) out.push({ sev: 'warn', cat: 'Συγχωνευμένα κελιά', pos, text: 'Ο πίνακας έχει συγχωνευμένα κελιά (δύσκολα για αναγνώστες οθόνης)', fixes: [] });
      if (!n.attrs.ttitle && !n.attrs.tdesc) out.push({ sev: 'tip', cat: 'Πίνακας χωρίς εναλλακτικό κείμενο', pos, text: 'Πρόσθεσε τίτλο/περιγραφή από τις Ιδιότητες πίνακα', fixes: ['tableProps'] });
    }
    if (n.isTextblock) { const t = n.textContent; words += (t.match(/\S+/g) || []).length; if (/ {4,}|\t{3,}/.test(t)) out.push({ sev: 'tip', cat: 'Επαναλαμβανόμενοι κενοί χαρακτήρες', pos, text: `«${t.slice(0, 40)}…»: κενά για στοίχιση`, fixes: [] }); }
    if (n.isText) {
      const link = n.marks.find((m) => m.type.name === 'link');
      if (link && /^(εδώ|here|πατήστε εδώ|κάντε κλικ εδώ|click here|link|σύνδεσμος|https?:\/\/\S+)$/i.test(n.text.trim())) out.push({ sev: 'warn', cat: 'Μη περιγραφικό κείμενο συνδέσμου', pos, text: `«${n.text.slice(0, 50)}»`, fixes: ['linkText'] });
      const ts = n.marks.find((m) => m.type.name === 'textStyle'); const hl = n.marks.find((m) => m.type.name === 'highlight');
      const fg = rgb(ts?.attrs.color); const bg = rgb(hl?.attrs.color) || (hl ? [255, 255, 0] : pageBg);
      if (fg) { const cr = contrast(fg, bg); const big = parseFloat(ts?.attrs.fontSize) >= 18; if (cr < (big ? 3 : 4.5)) out.push({ sev: 'warn', cat: 'Χρώμα κειμένου δυσανάγνωστο', pos, len: n.nodeSize, text: `«${n.text.slice(0, 40)}» (αντίθεση ${cr.toFixed(1)}:1)`, fixes: ['contrast'] }); }
      const fs = parseFloat(ts?.attrs.fontSize); if (fs && fs < 8) out.push({ sev: 'tip', cat: 'Πολύ μικρό μέγεθος γραμματοσειράς', pos, text: `«${n.text.slice(0, 30)}» (${fs}pt)`, fixes: [] });
    }
    return true;
  });
  if (!state.page.props?.title) out.push({ sev: 'tip', cat: 'Λείπει ο τίτλος εγγράφου', pos: 0, text: 'Ο τίτλος (Ιδιότητες) διαβάζεται από τους αναγνώστες οθόνης', fixes: ['title'] });
  if (words > 400 && !heads) out.push({ sev: 'tip', cat: 'Χωρίς επικεφαλίδες', pos: 0, text: 'Μεγάλο έγγραφο χωρίς επικεφαλίδες για πλοήγηση', fixes: [] });
  // διπλότυπα ανά θέση στην ίδια κατηγορία
  const seen = new Set(); return out.filter((x) => { const k = x.cat + x.pos; if (seen.has(k)) return false; seen.add(k); return true; });
}

/* ---------- διορθώσεις ---------- */
async function rasterize(src) {
  const im = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = src; });
  const k = Math.min(1, 1024 / Math.max(im.naturalWidth || 400, im.naturalHeight || 300)); const cv = document.createElement('canvas'); cv.width = Math.max(1, (im.naturalWidth || 400) * k); cv.height = Math.max(1, (im.naturalHeight || 300) * k);
  const x = cv.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, cv.width, cv.height); x.drawImage(im, 0, 0, cv.width, cv.height); return cv.toDataURL('image/jpeg', 0.85).split(',')[1];
}
export async function aiAltText(pos) {
  const n = editor.state.doc.nodeAt(pos); if (!n?.attrs.src) return null;
  const { callClaude } = await import('./claude.js');
  const data = await rasterize(n.attrs.src);
  const out = await callClaude('Γράφεις εναλλακτικό κείμενο (alt text) για εικόνες εγγράφων: μία σύντομη, περιγραφική πρόταση στα ελληνικά (έως 125 χαρακτήρες), χωρίς «Εικόνα που δείχνει». Επέστρεψε μόνο το κείμενο.', [{ role: 'user', content: [{ type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data } }, { type: 'text', text: 'Εναλλακτικό κείμενο:' }] }], 200);
  return out.trim().replace(/^["«]|["»]$/g, '');
}
const setNode = (pos, patch) => { const n = editor.state.doc.nodeAt(pos); if (n) editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...patch })); setDirty(true); };
async function applyFix(it, fix) {
  const n = editor.state.doc.nodeAt(it.pos);
  if (fix === 'alt') { const r = await dialog('Εναλλακτικό κείμενο', `<textarea id="a11yAlt" rows="3" style="width:100%">${escHtml(n?.attrs.alt || '')}</textarea><label class="tg"><input type="checkbox" id="a11yDec"> Σήμανση ως διακοσμητικής</label>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (r === 'ok') setNode(it.pos, $('#a11yDec').checked ? { decorative: true, alt: null } : { alt: $('#a11yAlt').value.trim() || null }); }
  if (fix === 'aiAlt') { toast('Το Claude περιγράφει την εικόνα…'); try { const t = await aiAltText(it.pos); if (t) { setNode(it.pos, { alt: t }); toast(`Εναλλακτικό κείμενο: «${escHtml(t)}»`); } } catch (e) { toast(escHtml(e.message || String(e)), null, true); } }
  if (fix === 'decorative') setNode(it.pos, { decorative: true, alt: null });
  if (fix === 'inline') setNode(it.pos, { wrap: null, posX: 0, posY: 0 });
  if (fix === 'delete') editor.view.dispatch(editor.state.tr.delete(it.pos, it.pos + n.nodeSize));
  if (fix === 'headLevel') setNode(it.pos, { level: it.to });
  if (fix === 'tableHeader') { editor.chain().setTextSelection(it.pos + 3).run(); editor.commands.toggleHeaderRow?.(); }
  if (fix === 'tableProps') { editor.chain().focus().setTextSelection(it.pos + 3).run(); commands.tableProps?.(); }
  if (fix === 'linkText') { const r = await dialog('Κείμενο συνδέσμου', '<label>Περιγραφικό κείμενο</label><input type="text" id="a11yLt">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); const v = $('#a11yLt')?.value.trim(); if (r === 'ok' && v) { const marks = n.marks; editor.view.dispatch(editor.state.tr.replaceWith(it.pos, it.pos + n.nodeSize, editor.schema.text(v, marks))); } }
  if (fix === 'contrast') { const ts = n.marks.find((m) => m.type.name === 'textStyle'); if (ts) editor.view.dispatch(editor.state.tr.addMark(it.pos, it.pos + n.nodeSize, ts.type.create({ ...ts.attrs, color: null }))); }
  if (fix === 'title') { const r = await dialog('Τίτλος εγγράφου', `<input type="text" id="a11yTitle" value="${escHtml(state.name.replace(/\.[^.]+$/, ''))}">`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]); if (r === 'ok') { state.page.props = { ...(state.page.props || {}), title: $('#a11yTitle').value.trim() }; setDirty(true); } }
  refreshPane();
}
const FIX_LABEL = { alt: 'Προσθήκη περιγραφής', aiAlt: '✨ Περιγραφή με Claude', decorative: 'Σήμανση ως διακοσμητικής', inline: 'Στη γραμμή με το κείμενο', delete: 'Διαγραφή', headLevel: 'Διόρθωση επιπέδου', tableHeader: 'Πρώτη γραμμή ως κεφαλίδα', tableProps: 'Ιδιότητες πίνακα…', linkText: 'Αλλαγή κειμένου', contrast: 'Αυτόματο χρώμα', title: 'Ορισμός τίτλου' };

/* ---------- παράθυρο ---------- */
let cache = [];
function pane() {
  let p = $('#a11yPane');
  if (!p) { p = document.createElement('aside'); p.id = 'a11yPane'; p.className = 'side a11y-pane'; p.hidden = true; $('.workspace').appendChild(p); p.addEventListener('click', onPane); }
  return p;
}
function renderGroups(groups, sevName) {
  let html = '';
  for (const sev of ['err', 'warn', 'tip']) {
    const gs = Object.entries(groups).filter(([k]) => k.startsWith(sev)); if (!gs.length) continue;
    html += `<div class="a11y-sev ${sev}">${sevName[sev]}</div>`;
    for (const [k, ids] of gs) {
      const cat = k.split('|')[1];
      const quick = ids.length > 1 && cache[ids[0]].fixes.some((f) => ['decorative', 'tableHeader', 'contrast', 'inline'].includes(f));
      const items = ids.map((i) => {
        const fx = cache[i].fixes.filter((f) => f !== 'aiAlt' || claudeKeyNow()).map((f) => `<button class="pill sm" data-fix="${f}" data-i="${i}">${FIX_LABEL[f]}</button>`).join('');
        return `<div class="a11y-item" data-i="${i}"><div>${escHtml(cache[i].text)}</div><div class="ai-acts">${fx}</div></div>`;
      }).join('');
      html += `<details class="a11y-cat" open><summary>${escHtml(cat)} <span class="ed-n">${ids.length}</span></summary>${quick ? `<button class="pill sm" data-a11y="quick" data-cat="${escHtml(cat)}">Γρήγορη διόρθωση όλων</button>` : ''}${items}</details>`;
    }
  }
  return html;
}
function refreshPane() {
  const p = pane(); if (p.hidden) return; cache = scan();
  const groups = {}; cache.forEach((x, i) => { (groups[x.sev + '|' + x.cat] ||= []).push(i); });
  const sevName = { err: 'Σφάλματα', warn: 'Προειδοποιήσεις', tip: 'Συμβουλές' };
  p.innerHTML = `<div class="side-h">Προσβασιμότητα <button class="btn sm" data-a11y="close"><i data-lucide="x"></i></button></div>
    <div class="a11y-sum">${cache.length ? `${cache.filter((x) => x.sev === 'err').length} σφάλματα · ${cache.filter((x) => x.sev === 'warn').length} προειδοποιήσεις · ${cache.filter((x) => x.sev === 'tip').length} συμβουλές` : '✓ Δεν βρέθηκαν προβλήματα προσβασιμότητας.'}</div>
    ${renderGroups(groups, sevName)}
    <div class="ms-row" style="padding:8px 14px"><label class="tg small"><input type="checkbox" id="a11yLive" ${store.get('a11yLive', true) ? 'checked' : ''}> Έλεγχος κατά την εργασία</label></div>`;
  $('#a11yLive').onchange = (e) => { store.set('a11yLive', e.target.checked); live(); };
  icons();
}
async function onPane(e) {
  const b = e.target.closest('[data-a11y],[data-fix]'); const it = e.target.closest('.a11y-item');
  if (b?.dataset.a11y === 'close') { pane().hidden = true; $('#a11yTab') && ($('#a11yTab').hidden = true); return; }
  if (b?.dataset.a11y === 'quick') { const cat = b.dataset.cat; const list = cache.filter((x) => x.cat === cat).sort((a, c) => c.pos - a.pos); for (const x of list) { const f = x.fixes.find((k) => ['decorative', 'tableHeader', 'contrast', 'inline'].includes(k)); if (f) await applyFix(x, f); } toast(`Διορθώθηκαν ${list.length} προβλήματα.`); refreshPane(); return; }
  if (b?.dataset.fix) { e.stopPropagation(); await applyFix(cache[+b.dataset.i], b.dataset.fix); return; }
  if (it) { const x = cache[+it.dataset.i]; editor.chain().focus().setTextSelection(Math.min(x.pos + 1, editor.state.doc.content.size)).scrollIntoView().run(); try { const dom = editor.view.nodeDOM(x.pos); (dom?.nodeType === 1 ? dom : dom?.parentElement)?.classList.add('flash-cite'); setTimeout(() => (dom?.nodeType === 1 ? dom : dom?.parentElement)?.classList.remove('flash-cite'), 1600); } catch { /* */ } }
}
function openA11y() { closeMenus(); const p = pane(); p.hidden = false; $('#a11yTab').hidden = false; selectTab('a11y'); refreshPane(); }

/* ---------- έλεγχος κατά την εργασία ---------- */
let liveT = null;
function live() {
  clearTimeout(liveT);
  liveT = setTimeout(() => {
    let b = $('#stA11y'); if (!b) { $('#stLang')?.insertAdjacentHTML('afterend', '<button class="st-item" id="stA11y" data-cmd="accessibility"></button>'); b = $('#stA11y'); }
    if (!store.get('a11yLive', true)) { b.hidden = true; return; }
    const n = scan().filter((x) => x.sev !== 'tip').length; b.hidden = false; b.textContent = n ? `♿ Προσβασιμότητα: Διερεύνηση (${n})` : '♿ Προσβασιμότητα: Καλή'; b.classList.toggle('warn', !!n);
    if (!pane().hidden) refreshPane();
  }, 1200);
}

/* ---------- επιλογές ---------- */
let audio = null;
export function feedback(kind = 'click') {
  if (!store.get('a11ySound', false)) return;
  try { audio ||= new AudioContext(); const o = audio.createOscillator(); const g = audio.createGain(); o.frequency.value = { click: 660, ok: 880, err: 220, undo: 440 }[kind] || 660; g.gain.value = 0.04; o.connect(g); g.connect(audio.destination); o.start(); o.stop(audio.currentTime + 0.06); } catch { /* */ }
}
export function announce(msg) { let r = $('#srLive'); if (!r) { r = document.createElement('div'); r.id = 'srLive'; r.className = 'sr-only'; r.setAttribute('aria-live', 'polite'); document.body.appendChild(r); } r.textContent = ''; setTimeout(() => { r.textContent = msg; }, 30); }
function applyA11yOpts() {
  document.body.classList.toggle('a11y-underline-links', store.get('a11yUnderline', false));
  document.body.classList.toggle('a11y-reduce-motion', store.get('a11yReduceMotion', false));
  document.body.classList.toggle('a11y-no-tips', !store.get('a11yTips', true));
}
async function a11yOptions() {
  closeMenus();
  const opts = [['a11yLive', 'Να εκτελείται ο έλεγχος προσβασιμότητας κατά την εργασία', true], ['a11ySound', 'Ήχοι ανάδρασης', false], ['a11yReduceMotion', 'Χωρίς κινήσεις/εφέ ανάδρασης', false], ['a11yTips', 'Εμφάνιση συμβουλών οθόνης (επεξηγήσεις κουμπιών)', true], ['a11yUnderline', 'Πάντα υπογράμμιση συνδέσμων', false], ['a11yKeyTips', 'KeyTips με το πλήκτρο Alt', true]];
  const r = await dialog('Επιλογές προσβασιμότητας', opts.map(([k, l, d]) => `<label class="tg"><input type="checkbox" data-ao="${k}" ${store.get(k, d) ? 'checked' : ''}> ${l}</label><br>`).join(''), [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return; $$('[data-ao]').forEach((c) => store.set(c.dataset.ao, c.checked)); applyA11yOpts(); live();
}

/* ---------- F6 / Ctrl+F1 / KeyTips ---------- */
function cycleRegions(back) {
  const regions = [$('.tabs .tab.active') || $('.tabs .tab'), editor.view.dom, ...$$('.workspace > aside.side:not([hidden])').map((a) => a.querySelector('button, input, textarea, select, [tabindex]')), $('.statusbar button')].filter(Boolean);
  const cur = regions.findIndex((r) => r === document.activeElement || r.contains?.(document.activeElement));
  const next = regions[(cur + (back ? -1 : 1) + regions.length) % regions.length];
  if (next === editor.view.dom) editor.commands.focus(); else next.focus();
  announce(next === editor.view.dom ? 'Έγγραφο' : next.closest('.tabs') ? 'Κορδέλα' : next.closest('.statusbar') ? 'Γραμμή κατάστασης' : 'Παράθυρο');
}
function toggleRibbon() { const on = !document.body.classList.contains('ribbon-min'); document.body.classList.toggle('ribbon-min', on); store.set('ribbonMin', on); setTimeout(() => commands.fitRibbon?.(), 0); announce(on ? 'Η κορδέλα συμπτύχθηκε' : 'Η κορδέλα αναπτύχθηκε'); }
const TAB_KEYS = { file: 'F', home: 'H', insert: 'N', design: 'G', layout: 'P', references: 'S', mailings: 'M', review: 'R', view: 'W', developer: 'L', a11y: 'Y', table: 'JT', tablelayout: 'JL', picture: 'JP' };
let kt = null;
function codes(n) { const L = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'; const out = []; for (let i = 0; i < n; i++) out.push(n <= 26 ? L[i] : L[Math.floor(i / 26) % 26] + L[i % 26]); return out; }
function clearTips() { $$('.keytip').forEach((x) => x.remove()); kt = null; }
function badge(el, code) { const r = el.getBoundingClientRect(); if (!r.width) return; const b = document.createElement('div'); b.className = 'keytip'; b.textContent = code; Object.assign(b.style, { left: r.left + r.width / 2 - 8 + 'px', top: r.bottom - 8 + 'px' }); document.body.appendChild(b); }
function showTabTips() {
  clearTips(); kt = { level: 'tabs', map: {}, typed: '' };
  for (const t of $$('.tabs .tab')) { if (t.hidden || !t.offsetParent) continue; const k = TAB_KEYS[t.dataset.tab]; if (!k) continue; kt.map[k] = t; badge(t, k); }
  const qat = $$('.qbtn').filter((b) => b.offsetParent); qat.forEach((b, i) => { const k = String(i + 1); kt.map[k] = b; badge(b, k); });
}
function showPanelTips() {
  $$('.keytip').forEach((x) => x.remove()); const panel = $('.panel.active'); if (!panel) return clearTips();
  const btns = [...panel.querySelectorAll('button:not([hidden]), select, input')].filter((b) => b.offsetParent && !b.closest('.menu'));
  const cs = codes(btns.length); kt = { level: 'panel', map: {}, typed: '' }; btns.forEach((b, i) => { kt.map[cs[i]] = b; badge(b, cs[i]); });
}
function keyTips() {
  let altAlone = false;
  document.addEventListener('keydown', (e) => {
    if (kt) {
      if (e.key === 'Escape') { e.preventDefault(); if (kt.level === 'panel') showTabTips(); else clearTips(); return; }
      const ch = e.code.startsWith('Key') ? e.code.slice(3) : e.code.startsWith('Digit') ? e.code.slice(5) : null; if (!ch) { clearTips(); return; }
      e.preventDefault(); kt.typed += ch; const hit = kt.map[kt.typed]; const prefix = Object.keys(kt.map).some((k) => k.startsWith(kt.typed) && k !== kt.typed);
      if (hit) { const lvl = kt.level; if (lvl === 'tabs' && hit.classList.contains('tab')) { hit.click(); setTimeout(showPanelTips, 60); } else { clearTips(); hit.focus(); hit.click(); } }
      else if (!prefix) clearTips();
      return;
    }
    altAlone = e.key === 'Alt' && !e.ctrlKey && !e.shiftKey;
  }, true);
  document.addEventListener('keyup', (e) => { if (e.key === 'Alt' && altAlone && store.get('a11yKeyTips', true) && !document.querySelector('#dlg[open]')) { e.preventDefault(); if (kt) clearTips(); else showTabTips(); } altAlone = false; }, true);
  document.addEventListener('mousedown', () => { if (kt) clearTips(); }, true);
  window.addEventListener('blur', () => { if (kt) clearTips(); });
}

export function init() {
  applyA11yOpts(); if (store.get('ribbonMin', false)) document.body.classList.add('ribbon-min');
  commands.accessibility = openA11y;
  // καρτέλα «Προσβασιμότητα» (εμφανίζεται με τον έλεγχο)
  $('[data-tab="view"]').insertAdjacentHTML('afterend', '<button class="tab contextual" data-tab="a11y" id="a11yTab" hidden>Προσβασιμότητα</button>');
  $('#a11yTab').addEventListener('click', () => { selectTab('a11y'); setTimeout(() => commands.fitRibbon?.(), 0); });
  $('[data-panel="view"]').insertAdjacentHTML('afterend', `<div class="panel" data-panel="a11y">
    <div class="group"><div class="row"><button class="btn big" data-cmd="accessibility"><i data-lucide="scan-search"></i><span>Έλεγχος προσβασιμότητας</span></button></div><label>Έλεγχος</label></div>
    <div class="group"><div class="row"><button class="btn big" data-cmd="a11yAlt"><i data-lucide="text"></i><span>Εναλλακτικό κείμενο</span></button><div class="col"><button class="btn lbl" data-cmd="a11yDecorative"><i data-lucide="image"></i><span>Διακοσμητική εικόνα</span></button><button class="btn lbl" data-cmd="a11yAiAltAll"><i data-lucide="sparkles"></i><span>Περιγραφή όλων με Claude</span></button></div></div><label>Εικόνες</label></div>
    <div class="group"><div class="row"><div class="col"><button class="btn lbl" data-cmd="a11yHeaderRow"><i data-lucide="table"></i><span>Γραμμή κεφαλίδας πίνακα</span></button><button class="btn lbl" data-cmd="a11yContrastAll"><i data-lucide="contrast"></i><span>Διόρθωση αντίθεσης</span></button><button class="btn lbl" data-cmd="navPane"><i data-lucide="list-tree"></i><span>Παράθυρο περιήγησης</span></button></div></div><label>Δομή</label></div>
    <div class="group"><div class="row"><button class="btn big" data-cmd="readAloud"><i data-lucide="volume-2"></i><span>Ανάγνωση φωναχτά</span></button><button class="btn big" data-cmd="a11yOptions"><i data-lucide="settings-2"></i><span>Επιλογές</span></button></div><label>Άλλα</label></div></div>`);
  icons();
  editor.on('update', live); window.addEventListener('doc-opened', live); live();
  keyTips();
  document.addEventListener('keydown', (e) => {
    if (e.key === 'F6' && !e.ctrlKey && !e.altKey) { e.preventDefault(); cycleRegions(e.shiftKey); }
    if (e.key === 'F1' && e.ctrlKey) { e.preventDefault(); toggleRibbon(); }
  });
  $$('.tabs .tab').forEach((t) => t.addEventListener('dblclick', toggleRibbon));
  // στην κατάσταση συμπτυγμένης κορδέλας, το κλικ σε καρτέλα την ανοίγει προσωρινά
  document.addEventListener('click', (e) => { if (!document.body.classList.contains('ribbon-min')) return; if (e.target.closest('.tabs .tab')) document.body.classList.add('ribbon-peek'); else if (!e.target.closest('.ribbon, .menu')) document.body.classList.remove('ribbon-peek'); }, true);
  // ήχοι/ανακοινώσεις σε βασικές ενέργειες
  $('#toasts')?.setAttribute('aria-live', 'polite');
  document.addEventListener('mouseover', (e) => { const el = e.target.closest?.('[title]'); if (el && document.body.classList.contains('a11y-no-tips') && !el.closest('.ProseMirror')) { el.setAttribute('aria-label', el.getAttribute('aria-label') || el.title); el.dataset.tip = el.title; el.removeAttribute('title'); } }, true);
  document.addEventListener('click', (e) => { if (e.target.closest('[data-cmd]')) feedback('click'); }, true);
  const sel = () => editor.state.selection.node?.type.name === 'image' ? editor.state.selection.from : null;
  Object.assign(commands, {
    a11yOptions, toggleRibbon,
    a11yAlt: () => { const p = sel(); if (p == null) return toast('Επίλεξε μια εικόνα.'); applyFix({ pos: p }, 'alt'); },
    a11yDecorative: () => { const p = sel(); if (p == null) return toast('Επίλεξε μια εικόνα.'); const n = editor.state.doc.nodeAt(p); setNode(p, { decorative: !n.attrs.decorative, ...(n.attrs.decorative ? {} : { alt: null }) }); toast(n.attrs.decorative ? 'Η εικόνα δεν είναι πλέον διακοσμητική.' : 'Η εικόνα σημειώθηκε ως διακοσμητική.'); },
    a11yAiAltAll: async () => { const list = []; editor.state.doc.descendants((n, pos) => { if (n.type.name === 'image' && !n.attrs.alt && !n.attrs.decorative) list.push(pos); return true; }); if (!list.length) return toast('Όλες οι εικόνες έχουν περιγραφή.'); toast(`Το Claude περιγράφει ${list.length} εικόνες…`); let k = 0; for (const p of list.reverse()) { try { const t = await aiAltText(p); if (t) { setNode(p, { alt: t }); k++; } } catch (e) { toast(escHtml(e.message || String(e)), null, true); break; } } if (k) toast(`Προστέθηκε περιγραφή σε ${k} εικόνες.`); live(); },
    a11yHeaderRow: () => { if (!editor.isActive('table')) return toast('Τοποθέτησε τον δρομέα σε πίνακα.'); editor.chain().focus().toggleHeaderRow().run(); },
    a11yContrastAll: () => { const list = scan().filter((x) => x.fixes.includes('contrast')).sort((a, b) => b.pos - a.pos); list.forEach((x) => applyFix(x, 'contrast')); toast(list.length ? `Διορθώθηκε η αντίθεση σε ${list.length} σημεία.` : 'Δεν βρέθηκαν προβλήματα αντίθεσης.'); },
  });
}
