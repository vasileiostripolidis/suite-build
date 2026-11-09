// Σχεδίαση (συμπληρώματα): δικά σου χρώματα και γραμματοσειρές θέματος, προσαρμοσμένο διάστημα παραγράφων,
// αποθήκευση/άνοιγμα θέματος (.thmx), επαναφορά θέματος, αποθήκευση ως νέου συνόλου στυλ, εφέ θέματος, Σχεδιαστής.
import { $, $$, ch, commands, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { THEMES, applyDesign } from './design.js';
import { refreshAll as refreshStyles } from './styles.js';
import * as P from '../core/platform.js';

const hex = (c) => (c || '#000000').replace('#', '').slice(0, 6).toUpperCase();

/* ---------- Χρώματα θέματος ---------- */
export function registerThemes() {
  Object.assign(THEMES, store.get('customThemes', {}), state.page.themeDefs || {});
}
async function customColors(editId = null) {
  closeMenus();
  const base = THEMES[editId || state.page.design.theme] || THEMES.grafida;
  const fields = [['h1', 'Κείμενο/φόντο – Σκούρο 2 (Επικεφαλίδα 1)'], ['h2', 'Έμφαση 1 (Επικεφαλίδα 2)'], ['h3', 'Επικεφαλίδα 3'], ['accent', 'Έμφαση (περιγράμματα, γραμμές)'], ['sw2', 'Έμφαση 3'], ['sw3', 'Έμφαση 4'], ['link', 'Υπερ-σύνδεση']];
  const val = { h1: base.h1, h2: base.h2, h3: base.h3, accent: base.accent, sw2: base.sw?.[2] || '#93c5fd', sw3: base.sw?.[3] || '#f59e0b', link: base.link || '#1a5fd0' };
  const r = await dialog('Δημιουργία νέων χρωμάτων θέματος', `<div class="tc-grid">${fields.map(([k, l]) => `<label>${l}</label><input type="color" data-tc="${k}" value="${val[k]}">`).join('')}</div>
    <label>Δείγμα</label><div class="preview" id="tcPrev" style="display:block;text-align:left"></div><label>Όνομα</label><input type="text" id="tcName" value="${escHtml(editId ? base.name : 'Προσαρμοσμένο ' + (Object.keys(store.get('customThemes', {})).length + 1))}">`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Αποθήκευση', value: 'ok', primary: true }], (d) => {
    const prev = () => { const v = Object.fromEntries([...d.querySelectorAll('[data-tc]')].map((i) => [i.dataset.tc, i.value])); d.querySelector('#tcPrev').innerHTML = `<div style="font-size:18px;font-weight:600;color:${v.h1}">Επικεφαλίδα 1</div><div style="font-size:15px;font-weight:600;color:${v.h2}">Επικεφαλίδα 2</div><div style="color:${v.h3};font-weight:600">Επικεφαλίδα 3</div><div>Κείμενο με <a style="color:${v.link}">υπερ-σύνδεση</a></div><div class="tsw" style="margin-top:6px">${[v.h1, v.accent, v.sw2, v.sw3].map((x) => `<i style="background:${x};display:inline-block;width:22px;height:14px;margin-right:3px"></i>`).join('')}</div>`; };
    d.querySelectorAll('[data-tc]').forEach((i) => i.addEventListener('input', prev)); prev();
  });
  if (r !== 'ok') return;
  const v = Object.fromEntries($$('[data-tc]').map((i) => [i.dataset.tc, i.value]));
  const id = editId && editId.startsWith('c_') ? editId : 'c_' + Date.now().toString(36);
  const def = { name: $('#tcName').value.trim() || 'Προσαρμοσμένο', h1: v.h1, h2: v.h2, h3: v.h3, accent: v.accent, link: v.link, sw: [v.h1, v.accent, v.sw2, v.sw3], custom: true };
  store.set('customThemes', { ...store.get('customThemes', {}), [id]: def });
  state.page.themeDefs = { ...(state.page.themeDefs || {}), [id]: def };
  registerThemes(); state.page.design.theme = id; applyDesign(); setDirty(true); renderColorsMenu();
}
function renderColorsMenu() {
  const m = $('#colorsMenu'); if (!m) return;
  m.innerHTML = '<div class="menu-h">Χρώματα θέματος</div>' + Object.entries(THEMES).map(([k, t]) => `<button data-theme-colors="${k}"><span class="tsw">${t.sw.map((x) => `<i style="background:${x}"></i>`).join('')}</span>${escHtml(t.name)}${t.custom ? ` <span class="tc-edit" data-tc-edit="${k}" title="Επεξεργασία">✎</span>` : ''}</button>`).join('')
    + '<div class="menu-sep"></div><button data-cmd="customColors">Προσαρμογή χρωμάτων…</button>';
}

/* ---------- Γραμματοσειρές θέματος ---------- */
async function customFonts() {
  closeMenus();
  const d0 = state.page.design;
  const r = await dialog('Δημιουργία νέων γραμματοσειρών θέματος', `<div class="grid2"><div><label>Γραμματοσειρά επικεφαλίδων</label><input type="text" id="cfHead" list="defaultFontList" value="${escHtml(d0.headFont || 'Calibri Light')}"></div>
    <div><label>Γραμματοσειρά σώματος</label><input type="text" id="cfBody" list="defaultFontList" value="${escHtml(d0.bodyFont || 'Calibri')}"></div></div>
    <label>Δείγμα</label><div class="preview" id="cfPrev" style="display:block;text-align:left"></div><label>Όνομα</label><input type="text" id="cfName" value="Προσαρμοσμένες ${store.get('customFonts', []).length + 1}">`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Αποθήκευση', value: 'ok', primary: true }], (d) => {
    const prev = () => { d.querySelector('#cfPrev').innerHTML = `<div style="font-family:'${d.querySelector('#cfHead').value}';font-size:20px">Επικεφαλίδα</div><div style="font-family:'${d.querySelector('#cfBody').value}'">Το κείμενο σώματος γράφεται εδώ. Αβγ 123.</div>`; };
    d.querySelectorAll('input').forEach((i) => i.addEventListener('input', prev)); prev();
  });
  if (r !== 'ok') return;
  const def = { name: $('#cfName').value.trim() || 'Προσαρμοσμένες', head: $('#cfHead').value.trim(), body: $('#cfBody').value.trim() };
  store.set('customFonts', [...store.get('customFonts', []).filter((f) => f.name !== def.name), def]);
  Object.assign(state.page.design, { headFont: def.head, bodyFont: def.body }); applyDesign(); setDirty(true); renderFontsMenu();
}
function renderFontsMenu() {
  const m = $('#themeFontsMenu'); if (!m) return; m.querySelectorAll('.cf-x').forEach((x) => x.remove());
  const list = store.get('customFonts', []);
  m.insertAdjacentHTML('beforeend', `${list.length ? '<div class="menu-sep cf-x"></div><div class="menu-h cf-x">Προσαρμοσμένες</div>' : ''}${list.map((f) => `<button class="cf-x" data-tfont="${escHtml(f.body)}|${escHtml(f.head)}"><b style="font-family:'${escHtml(f.head)}'">${escHtml(f.name)}</b> <small>${escHtml(f.body)}</small></button>`).join('')}<div class="menu-sep cf-x"></div><button class="cf-x" data-cmd="customFonts">Προσαρμογή γραμματοσειρών…</button>`);
}

/* ---------- Διάστημα παραγράφων ---------- */
async function customSpacing() {
  closeMenus();
  const [after, lh, before] = (state.page.design.pspace || '8|1.08').split('|');
  const r = await dialog('Διαχείριση στυλ — Ορισμός προεπιλογών (διάστημα παραγράφων)', `<div class="grid2"><div><label>Πριν (pt)</label><input type="number" id="csB" min="0" step="1" value="${before || 0}"></div><div><label>Μετά (pt)</label><input type="number" id="csA" min="0" step="1" value="${after}"></div>
    <div><label>Διάστιχο</label><select id="csL"><option value="1">Μονό</option><option value="1.08">1,08</option><option value="1.15">1,15</option><option value="1.5">1,5 γραμμές</option><option value="2">Διπλό</option><option value="custom">Πολλαπλό…</option></select></div><div><label>Πολλαπλό</label><input type="number" id="csM" min="0.5" max="5" step="0.05" value="${lh}"></div></div>
    <label class="tg"><input type="radio" name="csScope" value="doc" checked> Μόνο σε αυτό το έγγραφο</label><label class="tg"><input type="radio" name="csScope" value="all"> Νέα έγγραφα που βασίζονται σε αυτό το πρότυπο</label>`,
  [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { const s = d.querySelector('#csL'); s.value = ['1', '1.08', '1.15', '1.5', '2'].includes(lh) ? lh : 'custom'; s.addEventListener('change', () => { if (s.value !== 'custom') d.querySelector('#csM').value = s.value; }); });
  if (r !== 'ok') return;
  state.page.design.pspace = `${Math.max(0, +$('#csA').value || 0)}|${+$('#csM').value || 1.15}|${Math.max(0, +$('#csB').value || 0)}`;
  applyDesign(); setDirty(true);
  if (document.querySelector('input[name="csScope"]:checked')?.value === 'all') store.set('defaultDesign', { ...(store.get('defaultDesign', {}) || {}), pspace: state.page.design.pspace });
}

/* ---------- Θέμα: αποθήκευση/άνοιγμα .thmx, επαναφορά ---------- */
function themeXml(t, name, head, body) {
  const c = (tag, v) => `<a:${tag}><a:srgbClr val="${hex(v)}"/></a:${tag}>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${escHtml(name)}"><a:themeElements><a:clrScheme name="${escHtml(name)}"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>${c('dk2', t.h1)}${c('lt2', '#E8E8E8')}${c('accent1', t.h2)}${c('accent2', t.sw?.[3] || t.accent)}${c('accent3', t.sw?.[2] || t.accent)}${c('accent4', t.accent)}${c('accent5', t.h3)}${c('accent6', t.sw?.[1] || t.accent)}${c('hlink', t.link || '#1A5FD0')}${c('folHlink', '#954F72')}</a:clrScheme>
<a:fontScheme name="${escHtml(name)}"><a:majorFont><a:latin typeface="${escHtml(head)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${escHtml(body)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
}
async function saveTheme() {
  closeMenus();
  const d = state.page.design; const t = THEMES[d.theme] || THEMES.grafida; const name = (t.name || 'Θέμα') + ' DOC';
  const { default: JSZip } = await import('jszip');
  const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/theme/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>');
  z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme/theme1.xml"/></Relationships>');
  z.file('theme/theme/theme1.xml', themeXml(t, name, d.headFont || 'Calibri Light', d.bodyFont || 'Calibri'));
  z.file('docProps/doc-design.json', JSON.stringify({ theme: t, design: { pspace: d.pspace, styleSet: d.styleSet, effects: d.effects } }));
  const bytes = await z.generateAsync({ type: 'uint8array' });
  await P.saveFile(bytes, { suggestedName: name + '.thmx' });
}
export async function loadThemeFile(data) {
  const { default: JSZip } = await import('jszip');
  const z = await JSZip.loadAsync(data);
  const path = Object.keys(z.files).find((p) => /theme\/theme\d*\.xml$/i.test(p)); if (!path) throw new Error('Δεν βρέθηκε θέμα στο αρχείο.');
  const x = new DOMParser().parseFromString(await z.file(path).async('string'), 'application/xml');
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const col = (tag) => { const el = x.getElementsByTagNameNS(A, tag)[0]; const c = el?.getElementsByTagNameNS(A, 'srgbClr')[0]?.getAttribute('val') || el?.getElementsByTagNameNS(A, 'sysClr')[0]?.getAttribute('lastClr'); return c ? '#' + c : null; };
  const font = (tag) => x.getElementsByTagNameNS(A, tag)[0]?.getElementsByTagNameNS(A, 'latin')[0]?.getAttribute('typeface') || null;
  const name = x.documentElement.getAttribute('name') || 'Θέμα';
  const extra = z.file('docProps/doc-design.json') ? JSON.parse(await z.file('docProps/doc-design.json').async('string')) : null;
  const t = extra?.theme || { name, h1: col('dk2') || '#1e3a8a', h2: col('accent1') || '#1f6feb', h3: col('accent5') || col('dk2') || '#374151', accent: col('accent1') || '#1f6feb', link: col('hlink'), sw: [col('dk2') || '#1e3a8a', col('accent1') || '#1f6feb', col('accent3') || '#93c5fd', col('accent2') || '#f59e0b'] };
  return { t: { ...t, custom: true }, head: font('majorFont'), body: font('minorFont'), extra };
}
async function browseTheme() {
  closeMenus();
  const f = await P.openFile(); if (!f) return;
  try {
    const { t, head, body, extra } = await loadThemeFile(f.data);
    const id = 'c_' + Date.now().toString(36);
    store.set('customThemes', { ...store.get('customThemes', {}), [id]: t }); state.page.themeDefs = { ...(state.page.themeDefs || {}), [id]: t }; registerThemes();
    Object.assign(state.page.design, { theme: id, ...(head ? { headFont: head } : {}), ...(body ? { bodyFont: body } : {}), ...(extra?.design || {}) });
    applyDesign(); setDirty(true); renderColorsMenu(); toast(`Εφαρμόστηκε το θέμα «${escHtml(t.name)}».`);
  } catch (e) { toast('Δεν ήταν δυνατό το άνοιγμα του θέματος: ' + escHtml(e.message || ''), null, true); }
}
function resetTheme() {
  closeMenus();
  const def = store.get('defaultDesign', null);
  Object.assign(state.page.design, { theme: 'grafida', bodyFont: '', headFont: '', styleSet: '', pspace: '8|1.08', effects: '' }, def ? { theme: def.theme, bodyFont: def.bodyFont, headFont: def.headFont, styleSet: def.styleSet, pspace: def.pspace } : {});
  applyDesign(); setDirty(true); toast('Έγινε επαναφορά στο θέμα του προτύπου.');
}

/* ---------- Σύνολα στυλ ---------- */
async function saveStyleSet() {
  closeMenus();
  const r = await dialog('Αποθήκευση ως νέου συνόλου στυλ', '<label>Όνομα συνόλου στυλ</label><input type="text" id="ssName" value="Το σύνολό μου">', [{ label: 'Άκυρο', value: 'cancel' }, { label: 'Αποθήκευση', value: 'ok', primary: true }]);
  const name = $('#ssName')?.value.trim(); if (r !== 'ok' || !name) return;
  const d = state.page.design;
  store.set('customStyleSets', [...store.get('customStyleSets', []).filter((s) => s.name !== name), { name, styles: JSON.parse(JSON.stringify(state.page.styles || {})), styleSet: d.styleSet || '', pspace: d.pspace, bodyFont: d.bodyFont, headFont: d.headFont, theme: d.theme }]);
  renderStyleSets(); toast(`Το σύνολο στυλ «${escHtml(name)}» αποθηκεύτηκε.`);
}
function applyStyleSet(i) {
  const s = store.get('customStyleSets', [])[i]; if (!s) return;
  state.page.styles = JSON.parse(JSON.stringify(s.styles || {}));
  Object.assign(state.page.design, { styleSet: s.styleSet, pspace: s.pspace, bodyFont: s.bodyFont, headFont: s.headFont, ...(THEMES[s.theme] ? { theme: s.theme } : {}) });
  applyDesign(); refreshStyles?.(); setDirty(true);
}
function renderStyleSets() {
  const g = $('#styleSetsGallery'); if (!g) return; g.querySelectorAll('.css-x').forEach((x) => x.remove());
  store.get('customStyleSets', []).forEach((s, i) => g.insertAdjacentHTML('beforeend', `<button class="theme-card style-set css-x" data-custom-set="${i}" title="${escHtml(s.name)}"><span class="ss-prev" style="font-family:'${escHtml(s.bodyFont || 'Calibri')}'"><b style="font-family:'${escHtml(s.headFont || 'Calibri Light')}'">Τίτλος</b>Επικεφαλίδα 1<br>Κείμενο κείμενο</span><small>${escHtml(s.name)}</small></button>`));
}

/* ---------- Εφέ θέματος ---------- */
const EFFECTS = { '': 'Χωρίς εφέ', subtle: 'Διακριτικά', shadow: 'Σκιά', glow: 'Λάμψη', soft: 'Μαλακές άκρες', reflection: 'Αντανάκλαση', bevel: 'Ανάγλυφο' };
function applyEffects() { const el = editor.view.dom; el.className = el.className.replace(/\bfx-\w+\b/g, '').trim(); if (state.page.design?.effects) el.classList.add('fx-' + state.page.design.effects); }

/* ---------- Σχεδιαστής (Designer) ---------- */
function suggestions() {
  const out = []; const doc = editor.state.doc;
  const blocks = []; doc.forEach((n, pos) => blocks.push({ n, pos }));
  // 1. παράγραφοι που μοιάζουν με επικεφαλίδες
  const heads = blocks.filter(({ n }, i) => {
    if (n.type.name !== 'paragraph' || !n.textContent.trim()) return false;
    const t = n.textContent.trim(); if (t.length > 70 || /[.;:,!?]$/.test(t)) return false;
    let allBold = true; n.forEach((c) => { if (c.isText && !c.marks.some((m) => m.type.name === 'bold')) allBold = false; });
    const big = n.firstChild?.marks?.some((m) => m.type.name === 'textStyle' && parseFloat(m.attrs.fontSize) >= 13);
    const nextIsBody = blocks[i + 1]?.n.textContent.length > 80;
    return (allBold || big) && (nextIsBody || t.split(/\s+/).length <= 8);
  });
  if (heads.length) out.push({ id: 'heads', title: `Μετατροπή ${heads.length} ${heads.length === 1 ? 'γραμμής' : 'γραμμών'} σε Επικεφαλίδες`, text: 'Μερικές σύντομες έντονες γραμμές μοιάζουν με τίτλους ενοτήτων. Ως Επικεφαλίδες εμφανίζονται στο παράθυρο Περιήγησης και στον Πίνακα περιεχομένων.', apply: () => { const tr = editor.state.tr; for (const { n, pos } of heads) { tr.setNodeMarkup(pos, editor.schema.nodes.heading, { level: 1 }); tr.removeMark(pos + 1, pos + n.nodeSize - 1, editor.schema.marks.bold); } editor.view.dispatch(tr); } });
  // 2. γραμμές που ξεκινούν με - ή 1. → λίστες
  const listy = blocks.filter(({ n }) => n.type.name === 'paragraph' && /^\s*([-–•*]|\d+[.)])\s+/.test(n.textContent));
  if (listy.length >= 2) out.push({ id: 'lists', title: `Μετατροπή ${listy.length} γραμμών σε λίστες`, text: 'Γραμμές που αρχίζουν με παύλα ή αριθμό γίνονται κανονικές λίστες με κουκκίδες ή αρίθμηση.', apply: () => {
    for (const { pos } of [...listy].reverse()) {
      const n = editor.state.doc.nodeAt(pos); const m = n.textContent.match(/^\s*([-–•*]|\d+[.)])\s+/); if (!m) continue;
      editor.chain().setTextSelection(pos + 1).deleteRange({ from: pos + 1, to: pos + 1 + m[0].length }).run();
      editor.chain().setTextSelection(pos + 1).command(({ commands: c }) => (/\d/.test(m[1]) ? c.toggleOrderedList() : c.toggleBulletList())).run();
    }
  } });
  // 3. εικόνες όχι στοιχισμένες στο κέντρο
  const imgs = []; doc.descendants((n, pos) => { if (n.type.name === 'image' && !n.attrs.align) imgs.push(pos); return true; });
  if (imgs.length) out.push({ id: 'imgs', title: `Στοίχιση ${imgs.length} ${imgs.length === 1 ? 'εικόνας' : 'εικόνων'} στο κέντρο`, text: 'Οι κεντραρισμένες εικόνες δίνουν πιο καθαρή εικόνα στη σελίδα.', apply: () => { const tr = editor.state.tr; for (const p of imgs) { const n = tr.doc.nodeAt(p); tr.setNodeMarkup(p, undefined, { ...n.attrs, align: 'center' }); } editor.view.dispatch(tr); } });
  // 4. εικόνες χωρίς εναλλακτικό κείμενο
  const noAlt = []; doc.descendants((n) => { if (n.type.name === 'image' && !n.attrs.alt) noAlt.push(n); return true; });
  if (noAlt.length) out.push({ id: 'alt', title: 'Προσθήκη εναλλακτικού κειμένου', text: `${noAlt.length} ${noAlt.length === 1 ? 'εικόνα δεν έχει' : 'εικόνες δεν έχουν'} περιγραφή για άτομα με προβλήματα όρασης. Ζήτα από το Claude να τις περιγράψει ή γράψε τες με δεξί κλικ → Εναλλακτικό κείμενο.`, apply: null });
  // 5. πολύ μεγάλες παράγραφοι
  const longP = blocks.filter(({ n }) => n.type.name === 'paragraph' && n.textContent.split(/\s+/).length > 180).length;
  if (longP) out.push({ id: 'long', title: 'Χώρισε τις μεγάλες παραγράφους', text: `${longP} ${longP === 1 ? 'παράγραφος έχει' : 'παράγραφοι έχουν'} πάνω από 180 λέξεις· οι μικρότερες παράγραφοι διαβάζονται ευκολότερα.`, apply: null });
  // 6. χωρίς τίτλο
  if (!blocks.some(({ n }) => n.type.name === 'heading' || n.attrs?.titleStyle) && blocks[0]?.n.textContent.trim() && blocks[0].n.textContent.length < 90) out.push({ id: 'title', title: 'Κάνε την πρώτη γραμμή Τίτλο', text: 'Η πρώτη γραμμή μοιάζει με τίτλο του εγγράφου.', apply: () => { editor.chain().setTextSelection(1).run(); commands.applyStyleById?.('title') ?? editor.chain().setNode('heading', { level: 1 }).run(); } });
  return out;
}
function designer() {
  let pane = $('#designerPane');
  if (!pane) {
    pane = document.createElement('aside'); pane.id = 'designerPane'; pane.className = 'side designer-pane'; pane.hidden = true;
    pane.innerHTML = '<div class="side-h">Σχεδιαστής <button class="btn sm" data-dz="close"><i data-lucide="x"></i></button></div><div class="dz-body" id="dzBody"></div>';
    $('.workspace').appendChild(pane);
    pane.addEventListener('click', (e) => {
      const b = e.target.closest('[data-dz]'); if (!b) return;
      if (b.dataset.dz === 'close') { pane.hidden = true; return; }
      if (b.dataset.dz.startsWith('theme:')) { Object.assign(state.page.design, JSON.parse(b.dataset.dz.slice(6))); applyDesign(); setDirty(true); return; }
      const s = pane._list?.find((x) => x.id === b.dataset.dz); s?.apply?.(); setTimeout(render, 50);
    });
    import('../core/icons.js').then((m) => m.icons());
  }
  const render = () => {
    const list = suggestions(); pane._list = list;
    const themes = [['grafida', 'Calibri', 'Calibri Light'], ['office', 'Cambria', 'Cambria'], ['ocean', 'Segoe UI', 'Segoe UI Semibold'], ['sunset', 'Georgia', 'Georgia']].map(([t, b, h]) => ({ theme: t, bodyFont: b, headFont: h }));
    $('#dzBody').innerHTML = `${list.length ? list.map((s) => `<div class="dz-card"><b>${escHtml(s.title)}</b><p>${escHtml(s.text)}</p>${s.apply ? `<button class="pill sm primary" data-dz="${s.id}">Εφαρμογή</button>` : ''}</div>`).join('') : '<p class="muted small" style="padding:0 14px">Δεν υπάρχουν προτάσεις· το έγγραφο φαίνεται καλά οργανωμένο.</p>'}
      <div class="menu-h" style="padding:8px 14px 4px">Ιδέες εμφάνισης</div><div class="dz-themes">${themes.map((t) => { const c = THEMES[t.theme]; return `<button class="dz-theme" data-dz='theme:${JSON.stringify(t)}'><b style="color:${c.h1};font-family:'${t.headFont}'">Επικεφαλίδα</b><span style="font-family:'${t.bodyFont}'">Κείμενο κείμενο</span><i style="background:${c.accent}"></i></button>`; }).join('')}</div>`;
  };
  pane.hidden = !pane.hidden; if (!pane.hidden) render();
}

export function init() {
  registerThemes(); renderColorsMenu(); renderFontsMenu(); renderStyleSets(); applyEffects();
  // μενού Θέματα: αποθήκευση/αναζήτηση/επαναφορά
  $('#docThemesMenu')?.insertAdjacentHTML('beforeend', '<div class="dt-actions"><button data-cmd="resetTheme">Επαναφορά στο θέμα από το πρότυπο</button><button data-cmd="browseTheme">Αναζήτηση για θέματα (.thmx)…</button><button data-cmd="saveTheme">Αποθήκευση τρέχοντος θέματος…</button></div>');
  $('#paraSpacingMenu')?.insertAdjacentHTML('beforeend', '<div class="menu-sep"></div><button data-cmd="customSpacing">Προσαρμοσμένο διάστημα παραγράφων…</button>');
  $('#styleSetsGallery')?.insertAdjacentHTML('afterend', '');
  document.addEventListener('click', (e) => {
    const ed = e.target.closest('[data-tc-edit]'); if (ed) { e.stopPropagation(); e.preventDefault(); customColors(ed.dataset.tcEdit); return; }
    const cs = e.target.closest('[data-custom-set]'); if (cs) { applyStyleSet(+cs.dataset.customSet); return; }
    const fx = e.target.closest('[data-fx-theme]'); if (fx) { closeMenus(); state.page.design.effects = fx.dataset.fxTheme; applyEffects(); setDirty(true); }
  }, true);
  editor.on('create', applyEffects);
  Object.assign(commands, {
    customColors: () => customColors(), customFonts, customSpacing, saveTheme, browseTheme, resetTheme, saveStyleSet,
    resetStyleSet: () => { state.page.design.styleSet = ''; applyDesign(); setDirty(true); },
    designer, applyEffects,
  });
  void ch;
}
export { EFFECTS };
