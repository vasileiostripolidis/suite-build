// Μέρος Β — Κεντρική: πινέλο (συνεχής χρήση, Ctrl+Shift+C/V, μορφή παραγράφου), υπογράμμιση (χρώμα, στυλ), χρώματα θέματος
// και διαβάθμιση, επιπλέον πεδία στους διαλόγους Παράγραφος/Γραμματοσειρά, κουμπί επιλογών επικόλλησης, ταξινόμηση με κλειδιά,
// Περιγράμματα και σκίαση παραγράφου.
import { undo } from '@tiptap/pm/history';
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast } from '../app/ui.js';
import { copyFormat, pasteFormat, togglePainter } from './commands.js';
import { THEMES } from './design.js';
import { insertPlain, mergeHtml, textToImage } from './clipboard.js';

/** Όταν ανοίγει διάλογος με συγκεκριμένο τίτλο, εκτελεί inject(d)· η apply() καλείται μετά το OK. */
function hookDialog(title, inject, apply) {
  new MutationObserver(() => {
    const d = $('#dlg'); if (!d?.open || $('#dlgTitle')?.textContent !== title || d.dataset.hooked === title) return;
    d.dataset.hooked = title; const vals = inject(d) || (() => ({}));
    const ok = d.querySelector('#dlgActions .pill.primary');
    ok?.addEventListener('click', () => { const v = vals(); setTimeout(() => apply(v), 30); });
    d.addEventListener('close', () => { delete d.dataset.hooked; }, { once: true });
  }).observe($('#dlg'), { attributes: true, attributeFilter: ['open'] });
}

/* ---------- πινέλο ---------- */
let fmtClip = null;
function painterWire() {
  $$('[data-cmd="painter"]').forEach((b) => b.addEventListener('dblclick', (e) => { e.preventDefault(); if (state.painter) togglePainter(); togglePainter(true); toast('Πινέλο σε συνεχή χρήση· Esc για τερματισμό.'); }));
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && state.painter) { togglePainter(); return; }
    if (!e.ctrlKey || !e.shiftKey || e.altKey) return;
    if (e.code === 'KeyC' && editor.isFocused) { e.preventDefault(); fmtClip = copyFormat(); toast('Η μορφοποίηση αντιγράφηκε (Ctrl+Shift+V για επικόλληση).'); }
    if (e.code === 'KeyV' && editor.isFocused && fmtClip) { e.preventDefault(); e.stopImmediatePropagation(); pasteFormat(fmtClip, editor.state.selection.empty); }
  }, true);
}

/* ---------- υπογράμμιση / χρώματα ---------- */
function underlineMenu() {
  const m = $('#ulMenu'); if (!m) return;
  m.insertAdjacentHTML('beforeend', `<button data-ul="dotDash"><u style="text-decoration-style:dashed">Τελεία-παύλα</u></button><button data-ul="dotDotDash"><u style="text-decoration-style:dotted">Τελεία-τελεία-παύλα</u></button><button data-ul="longDash"><u style="text-decoration-style:dashed">Μεγάλη παύλα</u></button><button data-ul="words"><u>Μόνο λέξεις</u></button>
    <div class="menu-sep"></div><div class="menu-h">Χρώμα υπογράμμισης</div><div class="pal-row">${['#000000', '#c00000', '#1f4e79', '#00b050', '#ffc000', '#7030a0', '#808080'].map((c) => `<button class="sw" data-ulc="${c}" style="background:${c}"></button>`).join('')}<button class="sw" data-ulc="" title="Αυτόματο" style="background:linear-gradient(135deg,#fff 45%,#c00 50%,#fff 55%)"></button></div>`);
  m.addEventListener('click', (e) => { const b = e.target.closest('[data-ulc]'); if (!b) return; closeMenus(); let c = ch(); if (!editor.isActive('underline') && !editor.getAttributes('textStyle').underlineStyle) c = c.setUnderline(); c.setMark('textStyle', { underlineColor: b.dataset.ulc || null }).run(); });
}
function colorMenuExtras() {
  const m = $('#colorMenu'); if (!m) return;
  const shade = (hex, f) => { const n = parseInt(hex.slice(1), 16); const ch2 = (v) => Math.round(f > 0 ? v + (255 - v) * f : v * (1 + f)); return '#' + [n >> 16, (n >> 8) & 255, n & 255].map((v) => ch2(v).toString(16).padStart(2, '0')).join(''); };
  const render = () => {
    m.querySelector('.theme-colors')?.remove(); m.querySelector('.grad-colors')?.remove();
    const t = THEMES[state.page.design?.theme] || THEMES.grafida; const base = ['#000000', '#ffffff', t.h1 || '#1f3864', t.h2 || '#2e74b5', t.accent || '#1b5cb8', t.h3 || '#5b9bd5', '#c00000', '#00b050'].map((c) => (/^#[0-9a-f]{6}$/i.test(c) ? c : '#808080'));
    m.insertAdjacentHTML('afterbegin', `<div class="theme-colors"><div class="menu-h">Χρώματα θέματος</div>${[0, 0.8, 0.6, 0.4, -0.25, -0.5].map((f) => `<div class="pal-row">${base.map((c) => { const v = f ? shade(c, f) : c; return `<button class="sw" data-pal="${v}" style="background:${v}" title="${v}"></button>`; }).join('')}</div>`).join('')}<div class="menu-h">Βασικά χρώματα</div></div>`);
    m.insertAdjacentHTML('beforeend', `<div class="grad-colors"><div class="menu-h">Διαβάθμιση</div><div class="pal-row">${['#1b5cb8,#7b2ff7', '#ff512f,#f09819', '#11998e,#38ef7d', '#c00000,#ffc000', '#000000,#808080', '#7030a0,#ff6fd8'].map((g) => `<button class="sw" data-grad="${g}" style="background:linear-gradient(90deg,${g})"></button>`).join('')}<button class="sw" data-grad="" title="Χωρίς διαβάθμιση">×</button></div></div>`);
  };
  render(); m.addEventListener('click', (e) => { const g = e.target.closest('[data-grad]'); if (g) { closeMenus(); ch().setMark('textStyle', { gradient: g.dataset.grad || null }).run(); } }, true);
  $('[data-cmd="colorMenu"]')?.addEventListener('mousedown', render);
}

/* ---------- Παράγραφος ---------- */
function paragraphHooks() {
  hookDialog('Παράγραφος', (d) => {
    const a = editor.isActive('heading') ? editor.getAttributes('heading') : editor.getAttributes('paragraph');
    const lh = String(a.lineHeight || '1.15'); const rule = a.lineRule || (/pt$/.test(lh) ? 'exact' : ['1', '1.5', '2'].includes(lh) ? 'auto' : 'multiple');
    const grid = d.querySelector('[data-ptp="1"] .grid2');
    grid.lastElementChild?.remove();
    grid.insertAdjacentHTML('beforeend', `<div><label>Σε</label><div class="ms-row"><select id="pdRule"><option value="auto">Προκαθορισμένο</option><option value="atLeast">Τουλάχιστον</option><option value="exact">Ακριβώς</option><option value="multiple">Πολλαπλό</option></select><input type="number" id="pdLhVal" step="0.5" min="0" style="width:70px" value="${parseFloat(lh) || 1.15}"></div></div>
      <div><label>Επίπεδο διάρθρωσης</label><select id="pdOutline"><option value="">Σώμα κειμένου</option>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => `<option value="${n}">Επίπεδο ${n}</option>`).join('')}</select></div>
      <div><label class="tg"><input type="checkbox" id="pdCollapsed" ${a.collapsedDefault ? 'checked' : ''}> Συμπτυγμένο από προεπιλογή</label></div>
      <div><label class="tg"><input type="checkbox" id="pdMirror" ${a.mirrorIndents ? 'checked' : ''}> Κατοπτρικές εσοχές</label></div>
      <div><label class="tg"><input type="checkbox" id="pdCtx" ${a.contextual ? 'checked' : ''}> Χωρίς διάστημα μεταξύ παραγράφων του ίδιου στυλ</label></div>`);
    d.querySelector('#pdRule').value = rule; d.querySelector('#pdOutline').value = a.outlineLvl || (editor.isActive('heading') ? a.level : '');
    if (editor.isActive('heading')) d.querySelector('#pdOutline').disabled = true;
    d.querySelector('[data-ptp="2"] .checks2')?.insertAdjacentHTML('afterend', `<label class="tg"><input type="checkbox" id="pdNoHyph" ${a.noHyphen ? 'checked' : ''}> Χωρίς συλλαβισμό</label><br><label class="tg"><input type="checkbox" id="pdNoLn" ${a.noLineNum ? 'checked' : ''}> Απόκρυψη αριθμών γραμμών</label>`);
    d.querySelector('#pdLh').addEventListener('change', (e) => { d.querySelector('#pdRule').value = 'auto'; d.querySelector('#pdLhVal').value = e.target.value; });
    return () => ({ rule: $('#pdRule').value, val: +$('#pdLhVal').value, outline: $('#pdOutline').value, collapsed: $('#pdCollapsed').checked, mirror: $('#pdMirror').checked, ctx: $('#pdCtx').checked, noHyph: $('#pdNoHyph').checked, noLn: $('#pdNoLn').checked });
  }, (v) => {
    const patch = { outlineLvl: v.outline ? +v.outline : null, collapsedDefault: v.collapsed || null, mirrorIndents: v.mirror || null, contextual: v.ctx || null, noHyphen: v.noHyph || null, noLineNum: v.noLn || null };
    if (v.rule === 'exact' || v.rule === 'atLeast') Object.assign(patch, { lineHeight: (v.val || 12) + 'pt', lineRule: v.rule });
    else if (v.rule === 'multiple') Object.assign(patch, { lineHeight: String(v.val || 1), lineRule: null }); else patch.lineRule = null;
    let c = ch(); for (const t of ['paragraph', 'heading']) c = c.updateAttributes(t, patch); c.run();
  });
}

/* ---------- Γραμματοσειρά: Για προχωρημένους + εφέ κειμένου ---------- */
function fontHooks() {
  hookDialog('Γραμματοσειρά', (d) => {
    const ts = editor.getAttributes('textStyle');
    d.querySelector('#fdPrev')?.insertAdjacentHTML('beforebegin', `<details class="fd-adv"><summary>Για προχωρημένους (κλίμακα, θέση, kerning, OpenType, εφέ)</summary><div class="grid3">
      <div><label>Κλίμακα (%)</label><input type="number" id="fdScale" min="10" max="600" value="${ts.charScale || 100}"></div>
      <div><label>Θέση (pt, + ανύψωση / − χαμήλωμα)</label><input type="number" id="fdPos" step="0.5" value="${ts.position || 0}"></div>
      <div><label class="tg" style="margin-top:22px"><input type="checkbox" id="fdKern" ${ts.kerning ? 'checked' : ''}> Kerning</label></div>
      <div><label>Συνδέσεις γραμμάτων</label><select id="fdLiga"><option value="">Προεπιλογή</option><option value="none">Καμία</option><option value="standard">Μόνο τυπικές</option><option value="contextual">Τυπικές και συμφραζόμενες</option><option value="historical">Ιστορικές</option><option value="all">Όλες</option></select></div>
      <div><label>Μορφή αριθμών</label><select id="fdNum"><option value="">Προεπιλογή</option><option value="lining-nums">Γραμμικοί</option><option value="oldstyle-nums">Παλαιού στυλ</option><option value="tabular-nums">Πινακοειδείς</option><option value="proportional-nums">Αναλογικοί</option></select></div>
      <div><label>Στιλιστικό σύνολο</label><select id="fdSs"><option value="">Προεπιλογή</option>${Array.from({ length: 20 }, (_, i) => `<option value="${i + 1}">${i + 1}</option>`).join('')}</select></div>
      <div><label>Περίγραμμα κειμένου</label><div class="ms-row"><input type="color" id="fdOutC" value="#1f1f1f"><input type="number" id="fdOutW" min="0" max="4" step="0.25" value="${parseFloat(ts.textOutline) || 0}" style="width:60px"> px</div></div>
      <div><label>Σκιά / Λάμψη</label><select id="fdShadow"><option value="">Καμία</option><option value="2px 2px 3px rgba(0,0,0,.45)">Σκιά εξωτερική</option><option value="0 0 2px rgba(0,0,0,.6)">Σκιά απαλή</option><option value="0 0 6px #ffd54f, 0 0 10px #ffd54f">Λάμψη χρυσή</option><option value="0 0 6px #5b9bd5, 0 0 10px #5b9bd5">Λάμψη μπλε</option><option value="1px 1px 0 #fff, -1px -1px 0 rgba(0,0,0,.4)">Ανάγλυφο</option></select></div>
      <div><label class="tg" style="margin-top:22px"><input type="checkbox" id="fdRefl" ${ts.reflection ? 'checked' : ''}> Αντανάκλαση</label></div></div></details>`);
    d.querySelector('#fdLiga').value = ts.ligatures || ''; d.querySelector('#fdNum').value = ts.numForm || ''; d.querySelector('#fdSs').value = ts.stylisticSet || ''; d.querySelector('#fdShadow').value = ts.textShadow || '';
    if (ts.textOutline) d.querySelector('#fdOutC').value = (ts.textOutline.match(/#[0-9a-f]{6}/i) || ['#1f1f1f'])[0];
    return () => ({ scale: +$('#fdScale').value, pos: +$('#fdPos').value, kern: $('#fdKern').checked, liga: $('#fdLiga').value, num: $('#fdNum').value, ss: $('#fdSs').value, outW: +$('#fdOutW').value, outC: $('#fdOutC').value, shadow: $('#fdShadow').value, refl: $('#fdRefl').checked });
  }, (v) => {
    ch().setMark('textStyle', { charScale: v.scale && v.scale !== 100 ? v.scale : null, position: v.pos || null, kerning: v.kern || null, ligatures: v.liga || null, numForm: v.num || null, stylisticSet: v.ss || null, textOutline: v.outW ? `${v.outW}px ${v.outC}` : null, textShadow: v.shadow || null, reflection: v.refl || null }).run();
  });
}

/* ---------- κουμπί επιλογών επικόλλησης ---------- */
let lastClip = null;
function pasteOptions() {
  editor.view.dom.addEventListener('paste', (e) => { lastClip = { html: e.clipboardData?.getData('text/html') || '', text: e.clipboardData?.getData('text/plain') || '' }; }, true);
  editor.on('transaction', ({ transaction: tr }) => {
    if (tr.getMeta('uiEvent') !== 'paste' || !lastClip || !store.get('pasteButton', true)) return;
    setTimeout(() => {
      let b = $('#pasteOpt'); if (!b) { b = document.createElement('div'); b.id = 'pasteOpt'; b.className = 'paste-opt'; document.body.appendChild(b); }
      const c = editor.view.coordsAtPos(editor.state.selection.to);
      b.innerHTML = `<button class="po-main" title="Επιλογές επικόλλησης (Ctrl)">📋 (Ctrl) ▾</button><div class="po-menu" hidden><div class="menu-h">Επιλογές επικόλλησης:</div><button data-po="keep">Διατήρηση μορφοποίησης προέλευσης</button><button data-po="merge">Συγχώνευση μορφοποίησης</button><button data-po="dest">Χρήση στυλ προορισμού</button><button data-po="pic">Εικόνα</button><button data-po="text">Διατήρηση μόνο κειμένου</button><div class="menu-sep"></div><button data-po="def">Ορισμός προεπιλεγμένης επικόλλησης…</button></div>`;
      Object.assign(b.style, { left: c.left + 4 + 'px', top: c.bottom + 4 + 'px' }); b.hidden = false;
      b.querySelector('.po-main').onmousedown = (ev) => { ev.preventDefault(); const m = b.querySelector('.po-menu'); m.hidden = !m.hidden; };
      b.querySelector('.po-menu').onmousedown = (ev) => {
        const x = ev.target.closest('[data-po]'); if (!x) return; ev.preventDefault(); b.hidden = true; const k = x.dataset.po; const clip = lastClip;
        if (k === 'def') return commands.openOptions?.('advanced') || toast('Αρχείο → Επιλογές → Για προχωρημένους → Αποκοπή, αντιγραφή και επικόλληση.');
        undo(editor.state, editor.view.dispatch);
        if (k === 'keep') ch().insertContent(clip.html || clip.text).run();
        else if (k === 'merge') ch().insertContent(mergeHtml(clip.html || clip.text)).run();
        else if (k === 'dest') { const d = document.createElement('div'); d.innerHTML = clip.html; d.querySelectorAll('[style],[class],font,span').forEach((el) => { el.removeAttribute('style'); el.removeAttribute('class'); }); ch().insertContent(d.innerHTML || clip.text).run(); }
        else if (k === 'pic') ch().setImage({ src: textToImage(clip.text) }).run();
        else insertPlain(clip.text);
      };
      clearTimeout(b._t); const hide = (ev) => { if (!b.contains(ev.target)) { b.hidden = true; document.removeEventListener('mousedown', hide, true); } }; setTimeout(() => document.addEventListener('mousedown', hide, true), 50);
      document.addEventListener('keydown', function k1(ev) { if (ev.key === 'Control' && !b.hidden) { b.querySelector('.po-menu').hidden = false; } if (ev.key !== 'Control') { b.hidden = true; document.removeEventListener('keydown', k1, true); } }, true);
    }, 30);
  });
}

/* ---------- ταξινόμηση κειμένου ---------- */
async function sortText() {
  closeMenus(); if (editor.isActive('table')) return commands.sortTable?.();
  const { state: st } = editor; const { $from, $to } = st.selection;
  const depth = Math.max(0, Math.min($from.depth, $to.depth) - 1); const parent = $from.node(depth); if (!parent) return;
  const start = $from.index(depth); const end = Math.min($to.index(depth), parent.childCount - 1);
  if (end <= start) return toast('Επίλεξε τις παραγράφους που θέλεις να ταξινομήσεις.');
  const keyRow = (n) => `<div class="grid3"><div><label>${n === 1 ? 'Ταξινόμηση κατά' : 'Έπειτα κατά'}</label><select id="sk${n}"><option value="">${n === 1 ? 'Παράγραφοι' : '(κανένα)'}</option>${[1, 2, 3, 4, 5].map((i) => `<option value="${i}">Πεδίο ${i}</option>`).join('')}</select></div><div><label>Τύπος</label><select id="st${n}"><option value="text">Κείμενο</option><option value="num">Αριθμός</option><option value="date">Ημερομηνία</option></select></div><div><label>Σειρά</label><select id="so${n}"><option value="1">Αύξουσα</option><option value="-1">Φθίνουσα</option></select></div></div>`;
  const r = await dialog('Ταξινόμηση κειμένου', `${keyRow(1)}${keyRow(2)}${keyRow(3)}<div class="grid3"><div><label>Διαχωρισμός πεδίων με</label><select id="sSep"><option value="\t">Στηλοθέτες</option><option value=",">Κόμματα</option><option value=";">Ερωτηματικά</option><option value=" ">Κενά</option></select></div><div><label class="tg" style="margin-top:22px"><input type="checkbox" id="sHead"> Η λίστα έχει γραμμή κεφαλίδων</label></div><div><label class="tg" style="margin-top:22px"><input type="checkbox" id="sCase"> Διάκριση πεζών-κεφαλαίων</label></div></div>`, [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }]);
  if (r !== 'ok') return;
  const keys = [1, 2, 3].map((n) => ({ f: $(`#sk${n}`).value, t: $(`#st${n}`).value, o: +$(`#so${n}`).value })).filter((k, i) => i === 0 || k.f);
  const sep = $('#sSep').value; const cs = $('#sCase').checked; const { parseDateLoose, parseNum } = await import('../editor/fieldengine.js');
  const kids = []; for (let i = start; i <= end; i++) kids.push(parent.child(i));
  const head = $('#sHead').checked ? kids.shift() : null;
  const val = (n, k) => { const t = k.f ? (n.textContent.split(sep)[+k.f - 1] || '').trim() : n.textContent; if (k.t === 'num') return parseNum?.(t) ?? (parseFloat(t.replace(/\./g, '').replace(',', '.')) || 0); if (k.t === 'date') { const d = parseDateLoose?.(t); return d ? +d : 0; } return cs ? t : t.toLocaleLowerCase('el'); };
  kids.sort((x, y) => { for (const k of keys) { const a = val(x, k); const b = val(y, k); const c = typeof a === 'number' ? a - b : String(a).localeCompare(String(b), 'el', { numeric: true, sensitivity: cs ? 'case' : 'base' }); if (c) return c * k.o; } return 0; });
  if (head) kids.unshift(head);
  const from = $from.posAtIndex(start, depth); const to = $to.posAtIndex(end + 1, depth);
  editor.view.dispatch(st.tr.replaceWith(from, to, kids));
}

/* ---------- Περιγράμματα και σκίαση ---------- */
async function bordersDialog() {
  closeMenus(); const a = editor.isActive('heading') ? editor.getAttributes('heading') : editor.getAttributes('paragraph'); const b = a.pBorder || {};
  const r = await dialog('Περιγράμματα και σκίαση', `<div class="grid2"><div><label>Ρύθμιση</label><div class="bd-presets">${[['none', 'Κανένα'], ['box', 'Πλαίσιο'], ['shadow', 'Σκιά'], ['custom', 'Προσαρμογή']].map(([k, l]) => `<button type="button" class="pill sm" data-bdp="${k}">${l}</button>`).join('')}</div>
      <label>Στυλ</label><select id="bdStyle"><option value="solid">─────</option><option value="dotted">·······</option><option value="dashed">- - - -</option><option value="double">═════</option><option value="groove">Ανάγλυφο</option><option value="ridge">Εγχάρακτο</option></select>
      <label>Χρώμα</label><input type="color" id="bdColor" value="${b.color || '#000000'}"><label>Πάχος (px)</label><select id="bdW">${[0.5, 1, 1.5, 2, 3, 4, 6].map((w) => `<option ${w === (b.width || 1) ? 'selected' : ''}>${w}</option>`).join('')}</select>
      <label>Απόσταση από το κείμενο (px)</label><input type="number" id="bdPad" min="0" max="40" value="${b.pad ?? 4}"></div>
    <div><label>Προεπισκόπηση (κλικ στις πλευρές)</label><div class="bd-prev" id="bdPrev"><button type="button" data-side="top">▔</button><button type="button" data-side="left">▏</button><div class="bd-sample">Κείμενο παραγράφου</div><button type="button" data-side="right">▕</button><button type="button" data-side="bottom">▁</button></div>
      <label>Σκίαση</label><div class="ms-row"><input type="color" id="bdShade" value="${b.shade || '#ffffff'}"><label class="tg"><input type="checkbox" id="bdShadeOn" ${b.shade ? 'checked' : ''}> Γέμισμα</label></div>
      <label>Εφαρμογή σε</label><select id="bdApply"><option value="para">Παράγραφο</option><option value="text">Κείμενο</option></select></div></div>
    <div class="ms-row"><button type="button" class="pill sm" id="bdPage">Περίγραμμα σελίδας…</button><button type="button" class="pill sm" id="bdHr">Οριζόντια γραμμή</button></div>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    const sides = { top: !!b.top, bottom: !!b.bottom, left: !!b.left, right: !!b.right };
    d.querySelector('#bdStyle').value = b.style || 'solid';
    const draw = () => { const s = d.querySelector('.bd-sample'); const w = d.querySelector('#bdW').value; const st = d.querySelector('#bdStyle').value; const c = d.querySelector('#bdColor').value; for (const k of Object.keys(sides)) s.style['border' + k[0].toUpperCase() + k.slice(1)] = sides[k] ? `${w}px ${st} ${c}` : '1px dashed #ddd'; s.style.padding = d.querySelector('#bdPad').value + 'px'; s.style.background = d.querySelector('#bdShadeOn').checked ? d.querySelector('#bdShade').value : ''; d.querySelectorAll('[data-side]').forEach((x) => x.classList.toggle('on', sides[x.dataset.side])); };
    d.querySelectorAll('[data-side]').forEach((x) => x.addEventListener('click', () => { sides[x.dataset.side] = !sides[x.dataset.side]; draw(); }));
    d.querySelectorAll('[data-bdp]').forEach((x) => x.addEventListener('click', () => { const v = x.dataset.bdp !== 'none'; for (const k of Object.keys(sides)) sides[k] = v; if (x.dataset.bdp === 'shadow') d.querySelector('#bdW').value = '2'; draw(); }));
    d.querySelectorAll('input,select').forEach((x) => x.addEventListener('input', draw));
    d.querySelector('#bdPage').onclick = () => d.close('page'); d.querySelector('#bdHr').onclick = () => d.close('hr');
    d._sides = sides; draw();
  });
  if (r === 'page') return commands.pageBordersDialog?.() || commands.pageBorderMenu?.();
  if (r === 'hr') return ch().setHorizontalRule().run();
  if (r !== 'ok') return;
  const s = $('#dlg')._sides; const any = Object.values(s).some(Boolean) || $('#bdShadeOn').checked;
  if ($('#bdApply').value === 'text') { ch().setMark('textStyle', { charBorder: any ? true : null, ...($('#bdShadeOn').checked ? { backgroundColor: $('#bdShade').value } : {}) }).run(); return; }
  const pb = any ? { ...s, style: $('#bdStyle').value, color: $('#bdColor').value, width: +$('#bdW').value, pad: +$('#bdPad').value, shade: $('#bdShadeOn').checked ? $('#bdShade').value : null } : null;
  let c = ch(); for (const t of ['paragraph', 'heading']) c = c.updateAttributes(t, { pBorder: pb }); c.run();
}

export function init() {
  painterWire(); underlineMenu(); colorMenuExtras(); paragraphHooks(); fontHooks(); pasteOptions();
  commands.sort = sortText;
  commands.bordersShading = bordersDialog;
  $('#bordersMenu, #borderMenu')?.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div><button data-cmd="bordersShading">Περιγράμματα και σκίαση…</button>');
  // κουμπιά δεξί/εσωτερικά/όλα στα περιγράμματα παραγράφου
  $('#bordersMenu, #borderMenu')?.insertAdjacentHTML('afterbegin', '<button data-pbs="right">Δεξί περίγραμμα</button><button data-pbs="all">Όλα τα περιγράμματα</button><button data-pbs="inside">Εσωτερικά περιγράμματα</button>');
  document.addEventListener('click', (e) => { const b = e.target.closest('[data-pbs]'); if (!b) return; closeMenus(); const cur = editor.getAttributes('paragraph').pBorder || { style: 'solid', color: '#000', width: 1 }; const k = b.dataset.pbs; const nb = k === 'all' ? { ...cur, top: true, bottom: true, left: true, right: true } : k === 'inside' ? { ...cur, bottom: true } : { ...cur, right: !cur.right }; let c = ch(); for (const t of ['paragraph', 'heading']) c = c.updateAttributes(t, { pBorder: nb }); c.run(); });
}
