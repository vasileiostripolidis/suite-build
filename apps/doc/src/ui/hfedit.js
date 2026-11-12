// Επεξεργασία κεφαλίδας/υποσέλιδου: τρεις θέσεις (αριστερά/κέντρο/δεξιά) με μορφοποίηση, εικόνες και πεδία,
// ανά ενότητα με «Σύνδεση με προηγούμενο», διαφορετική πρώτη σελίδα και μονές/ζυγές· έτοιμες συλλογές.
import { $, escHtml, state } from '../app/context.js';
import { editor } from '../app/editor.js';
import { dialog, setDirty, toast } from '../app/ui.js';
import { layoutState } from '../editor/pagelayout.js';
import * as P from '../core/platform.js';

const GALLERY = {
  header: [
    ['Κενό', { left: '', center: '', right: '' }],
    ['Τίτλος αριστερά', { left: '<b>{title}</b>', right: '' }],
    ['Τίτλος στο κέντρο', { center: '<b>{title}</b>', left: '', right: '' }],
    ['Τίτλος και ημερομηνία', { left: '{title}', right: '{date}' }],
    ['Τρεις στήλες', { left: '{title}', center: '', right: 'Σελίδα {page}' }],
    ['Ion (έγχρωμο)', { left: '<span style="color:#1f6feb"><b>{title}</b></span>', right: '<span style="color:#1f6feb">{page}</span>' }],
  ],
  footer: [
    ['Κενό', { left: '', center: '', right: '' }],
    ['Αριθμός στο κέντρο', { center: '{page}', left: '', right: '' }],
    ['Αριθμός δεξιά', { right: '{page}', left: '' }],
    ['Σελίδα Χ από Υ', { right: 'Σελίδα {page} από {total}', left: '' }],
    ['Τίτλος και αριθμός', { left: '{title}', right: '{page}' }],
    ['Με παύλες', { center: '- {page} -', left: '', right: '' }],
  ],
};
const FIELDS = [['{page}', 'Αριθμός σελίδας'], ['{total}', 'Σύνολο σελίδων'], ['{section}', 'Ενότητα'], ['{sectionpages}', 'Σελίδες ενότητας'], ['{date}', 'Ημερομηνία'], ['{title}', 'Τίτλος εγγράφου']];

/** Σε ποια ενότητα/παραλλαγή ανήκει η σελίδα. */
function pageInfo(pageNumber) {
  const si = layoutState.secOf?.[pageNumber] || 0; const secs = layoutState.secs || [];
  const s = secs[si] || { startPage: 1 }; const num = layoutState.nums?.[pageNumber] ?? pageNumber;
  return { si, isFirst: pageNumber === s.startPage, isEven: num % 2 === 0, breakPos: s.breakPos };
}
const plain = (h) => (/<[a-z]/i.test(h || '') ? h : escHtml(h || ''));

export async function editHeaderFooter(kind = 'header', opts = {}) {
  const pageNumber = opts.pageNumber || 1; const info = pageInfo(pageNumber); const su = (state.page.setup ||= {});
  const sectNode = info.si ? editor.state.doc.nodeAt(info.breakPos) : null; const sect = sectNode ? { ...(sectNode.attrs.sect || {}) } : null;
  const firstDiff = info.si ? (sect.firstDiff ?? su.firstDiff) : su.firstDiff;
  const variant = info.isFirst && firstDiff ? 'First' : info.isEven && su.oddEven ? 'Even' : '';
  const slot = kind + variant; const label = { '': '', First: ' — πρώτη σελίδα', Even: ' — ζυγές σελίδες' }[variant] + (info.si ? ` — Ενότητα ${info.si + 1}` : '');
  const docVal = () => (variant ? su[slot] : state.page[kind]) || { left: '', right: '' };
  const linked = info.si ? !(sect.hf && sect.hf[slot]) : false;
  // τιμή σε ισχύ (ακολουθώντας τη σύνδεση)
  const resolve = () => { for (let i = info.si; i > 0; i--) { const n = editor.state.doc.nodeAt(layoutState.secs[i].breakPos); const v = n?.attrs.sect?.hf?.[slot]; if (v) return v; } return docVal(); };
  const cur = { left: '', center: '', right: '', ...resolve() };
  const box = (k, l) => `<div class="hfe-col"><label>${l}</label><div class="hfe-box" contenteditable="true" data-k="${k}">${plain(cur[k])}</div></div>`;
  const r = await dialog((kind === 'header' ? 'Κεφαλίδα' : 'Υποσέλιδο') + label, `
    <div class="hfe-bar">
      <button type="button" class="pill sm" data-x="bold"><b>B</b></button><button type="button" class="pill sm" data-x="italic"><i>I</i></button><button type="button" class="pill sm" data-x="underline"><u>U</u></button>
      <input type="color" id="hfeColor" value="#666666" title="Χρώμα"><select id="hfeSize" title="Μέγεθος"><option value="">Μέγεθος</option>${[7, 8, 9, 10, 11, 12, 14, 16, 18].map((n) => `<option>${n}</option>`).join('')}</select>
      <button type="button" class="pill sm" data-x="img">Εικόνα…</button>
      <select id="hfeField"><option value="">Πεδίο…</option>${FIELDS.map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select>
      <select id="hfeGal"><option value="">Συλλογή…</option>${GALLERY[kind].map(([l], i) => `<option value="${i}">${l}</option>`).join('')}</select>
    </div>
    <div class="hfe-grid">${box('left', 'Αριστερά')}${box('center', 'Κέντρο')}${box('right', 'Δεξιά')}</div>
    <div class="hfe-opts">
      ${info.si ? `<label class="tg"><input type="checkbox" id="hfeLink" ${linked ? 'checked' : ''}> Σύνδεση με προηγούμενο</label>` : ''}
      <label class="tg"><input type="checkbox" id="hfeFirst" ${firstDiff ? 'checked' : ''}> Διαφορετική πρώτη σελίδα${info.si ? ' (ενότητας)' : ''}</label>
      <label class="tg"><input type="checkbox" id="hfeOE" ${su.oddEven ? 'checked' : ''}> Διαφορετικά σε μονές και ζυγές</label>
      <div class="grid2"><div><label>Από την άκρη (cm)</label><input type="number" id="hfeDist" step="0.05" min="0" value="${(kind === 'header' ? su.headerDist : su.footerDist) ?? 1.25}"></div></div>
    </div>`, [{ label: 'Αφαίρεση', value: 'remove', danger: true }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => {
    let last = d.querySelector('.hfe-box[data-k="left"]'); let range = null;
    d.querySelectorAll('.hfe-box').forEach((b) => { b.addEventListener('focus', () => { last = b; }); b.addEventListener('keyup', save); b.addEventListener('mouseup', save); });
    function save() { const s = getSelection(); if (s.rangeCount && last.contains(s.anchorNode)) range = s.getRangeAt(0).cloneRange(); }
    const restore = () => { last.focus(); if (range) { const s = getSelection(); s.removeAllRanges(); s.addRange(range); } };
    const ins = (html) => { restore(); document.execCommand('insertHTML', false, html); save(); };
    d.querySelectorAll('[data-x]').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));
    d.querySelectorAll('[data-x]').forEach((b) => b.addEventListener('click', async () => {
      const x = b.dataset.x;
      if (x === 'img') { const src = await P.pickImage(); if (src) ins(`<img src="${src}" style="height:40px">`); return; }
      restore(); document.execCommand(x); save();
    }));
    d.querySelector('#hfeColor').addEventListener('change', (e) => { restore(); document.execCommand('styleWithCSS', false, true); document.execCommand('foreColor', false, e.target.value); });
    d.querySelector('#hfeSize').addEventListener('change', (e) => { if (!e.target.value) return; const sel = getSelection(); restore(); const t = String(getSelection()); if (t) ins(`<span style="font-size:${e.target.value}pt">${escHtml(t)}</span>`); e.target.value = ''; void sel; });
    d.querySelector('#hfeField').addEventListener('change', (e) => { if (e.target.value) ins(e.target.value); e.target.value = ''; });
    d.querySelector('#hfeGal').addEventListener('change', (e) => { const g = GALLERY[kind][+e.target.value]; if (!g) return; for (const k of ['left', 'center', 'right']) d.querySelector(`.hfe-box[data-k="${k}"]`).innerHTML = g[1][k] || ''; e.target.value = ''; d.querySelector('#hfeLink') && (d.querySelector('#hfeLink').checked = false); });
    d.querySelectorAll('.hfe-box').forEach((b) => b.addEventListener('input', () => { const l = d.querySelector('#hfeLink'); if (l) l.checked = false; }));
  });
  if (r !== 'ok' && r !== 'remove') return;
  const read = (k) => { const el = $(`.hfe-box[data-k="${k}"]`); if (!el) return ''; let h = el.innerHTML.replace(/<br>$/, '').trim(); if (!/<(?!br)[a-z]/i.test(h)) h = el.innerText.replace(/\n+$/, '').trim(); return h; };
  const val = r === 'remove' ? { left: '', center: '', right: '' } : { left: read('left'), center: read('center'), right: read('right') };
  if (!val.center) delete val.center;
  const firstNow = $('#hfeFirst')?.checked; const oeNow = $('#hfeOE')?.checked; const dist = parseFloat($('#hfeDist')?.value);
  su.oddEven = !!oeNow; if (!isNaN(dist)) su[kind === 'header' ? 'headerDist' : 'footerDist'] = dist;
  if (info.si) {
    const hf = { ...(sect.hf || {}) }; const link = $('#hfeLink')?.checked && r !== 'remove';
    if (link) delete hf[slot]; else hf[slot] = val;
    const ns = { ...sect, hf: Object.keys(hf).length ? hf : undefined, firstDiff: firstNow === (su.firstDiff || false) ? undefined : firstNow };
    for (const k of Object.keys(ns)) if (ns[k] === undefined) delete ns[k];
    editor.view.dispatch(editor.state.tr.setNodeMarkup(info.breakPos, undefined, { ...sectNode.attrs, sect: Object.keys(ns).length ? ns : null }));
  } else {
    su.firstDiff = !!firstNow;
    if (variant) su[slot] = val; else state.page[kind] = val;
  }
  (await import('./page.js')).applyPage(); setDirty(true);
  if (r === 'remove') toast(kind === 'header' ? 'Η κεφαλίδα αφαιρέθηκε.' : 'Το υποσέλιδο αφαιρέθηκε.');
}
