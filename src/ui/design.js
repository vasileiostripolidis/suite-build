// Σχεδίαση: θέματα, χρώματα, γραμματοσειρές, υδατογράφημα, χρώμα/περίγραμμα σελίδας.
import { $, $$, PAGE_SIZES, commands, defaultPage, escHtml, state, store } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, setDirty, toast } from '../app/ui.js';
import { citeCfg } from '../editor/references.js';
import { svgToDataUrl } from '../graphics/svg.js';
import { applyPage, drawVRulerSoon, pageDims, changeLayout } from './page.js';

/* ---------- Σχεδίαση εγγράφου ---------- */
export const THEMES = {
  grafida: { name: 'DOC', h1: '#1e3a8a', h2: '#1d4ed8', h3: '#374151', accent: '#1f6feb', sw: ['#1e3a8a', '#1f6feb', '#93c5fd', '#f59e0b'] },
  office: { name: 'Κλασικό', h1: '#2f5496', h2: '#2f5496', h3: '#1f3763', accent: '#4472c4', sw: ['#2f5496', '#4472c4', '#ed7d31', '#a5a5a5'] },
  forest: { name: 'Δάσος', h1: '#166534', h2: '#15803d', h3: '#14532d', accent: '#16a34a', sw: ['#14532d', '#16a34a', '#84cc16', '#a16207'] },
  ocean: { name: 'Ωκεανός', h1: '#0e7490', h2: '#0891b2', h3: '#155e75', accent: '#06b6d4', sw: ['#164e63', '#0891b2', '#22d3ee', '#0ea5e9'] },
  sunset: { name: 'Ηλιοβασίλεμα', h1: '#c2410c', h2: '#ea580c', h3: '#9a3412', accent: '#f97316', sw: ['#9a3412', '#ea580c', '#fbbf24', '#e11d48'] },
  rose: { name: 'Τριαντάφυλλο', h1: '#be185d', h2: '#db2777', h3: '#9d174d', accent: '#ec4899', sw: ['#9d174d', '#db2777', '#f9a8d4', '#7c3aed'] },
  mono: { name: 'Μονόχρωμο', h1: '#111827', h2: '#374151', h3: '#4b5563', accent: '#374151', sw: ['#111827', '#4b5563', '#9ca3af', '#e5e7eb'] },
};
/** Φυσικό ύψος γραμμής της γραματοσειράς του εγγράφου (όπως το «Μονό» διάστιχο του Word), ως λόγος του μεγέθους. */
export function measureLhr() {
  const el = editor.view.dom; const ff = getComputedStyle(el).fontFamily;
  const s = document.createElement('span'); s.style.cssText = `position:absolute;visibility:hidden;white-space:nowrap;font-family:${ff};font-size:100px;line-height:normal`; s.textContent = 'Hg';
  document.body.appendChild(s); const r = s.getBoundingClientRect().height / 100; s.remove();
  if (r > 0.8 && r < 2) el.style.setProperty('--lhr', r.toFixed(4));
  if (document.fonts && !measureLhr.hooked) { measureLhr.hooked = true; document.fonts.ready.then(() => measureLhr()); }
}
export function applyDesign() {
  const d = state.page.design || (state.page.design = defaultPage().design);
  Object.assign(THEMES, store.get('customThemes', {}), state.page.themeDefs || {});
  const t = THEMES[d.theme] || THEMES.grafida;
  const el = editor.view.dom;
  el.style.setProperty('--h1', t.h1); el.style.setProperty('--h2', t.h2); el.style.setProperty('--h3', t.h3); el.style.setProperty('--doc-accent', t.accent);
  if (d.bodyFont) el.style.setProperty('--doc-font', `"${d.bodyFont}", Calibri, sans-serif`); else el.style.removeProperty('--doc-font');
  if (d.headFont) el.style.setProperty('--doc-head-font', `"${d.headFont}", "Calibri Light", sans-serif`); else el.style.removeProperty('--doc-head-font');
  el.style.fontSize = (d.bodySize || 11) + 'pt';
  const [after, lh, before] = (d.pspace || '8|1.08').split('|');
  el.style.setProperty('--p-after', after + 'pt'); el.style.setProperty('--p-lh', lh); el.style.setProperty('--p-before', (before || 0) + 'pt');
  measureLhr();
  $$('.theme-card').forEach((c) => c.classList.toggle('on', c.dataset.themeId === d.theme));
  document.body.classList.toggle('line-numbers', !!d.lineNumbers);
  document.body.classList.toggle('hyphenate', !!d.hyphen);
  // φόντο ανά σελίδα: χρώμα, περίγραμμα, υδατογράφημα
  const pd = pageDims(); const stride = pd.h + 28;
  el.style.backgroundColor = d.pageColor || '';
  if (d.wm || d.pageBorder) {
    const bc = { thin: ['#555', 1, ''], thick: ['#333', 4, ''], double: ['#444', 1, 'double'], dashed: ['#666', 1.5, '6 4'], accent: [t.accent, 3, ''] }[d.pageBorder];
    let svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${pd.w}" height="${stride}">`;
    if (bc) {
      const inset = 24;
      svg += `<rect x="${inset}" y="${inset}" width="${pd.w - 2 * inset}" height="${pd.h - 2 * inset}" fill="none" stroke="${bc[0]}" stroke-width="${bc[1]}" ${bc[2] && bc[2] !== 'double' ? `stroke-dasharray="${bc[2]}"` : ''}/>`;
      if (bc[2] === 'double') svg += `<rect x="${inset + 4}" y="${inset + 4}" width="${pd.w - 2 * inset - 8}" height="${pd.h - 2 * inset - 8}" fill="none" stroke="${bc[0]}" stroke-width="1"/>`;
    }
    if (d.wm) svg += `<text x="${pd.w / 2}" y="${pd.h / 2}" transform="rotate(-40 ${pd.w / 2} ${pd.h / 2})" text-anchor="middle" dominant-baseline="middle" font-family="Calibri, sans-serif" font-weight="600" font-size="${Math.min(110, (pd.w * 1.2) / Math.max(4, d.wm.length))}" fill="rgba(140,140,150,.22)">${escHtml(d.wm)}</text>`;
    svg += '</svg>';
    el.style.backgroundImage = `url("${svgToDataUrl(svg)}")`;
    el.classList.add('has-page-bg');
  } else { el.style.backgroundImage = ''; el.classList.remove('has-page-bg'); }
  $('#wmPrint').innerHTML = d.wm ? `<span>${escHtml(d.wm)}</span>` : '';
  $$('[data-cmd="lineNumbers"]').forEach((b) => b.classList.toggle('on', !!d.lineNumbers));
  $$('[data-cmd="hyphenation"]').forEach((b) => b.classList.toggle('on', !!d.hyphen));
  // σύνολο στυλ και στυλ παραπομπών
  el.className = el.className.replace(/\bss-\w+\b/g, '').trim();
  if (d.styleSet) el.classList.add('ss-' + d.styleSet);
  el.className = el.className.replace(/\bfx-\w+\b/g, '').trim(); if (d.effects) el.classList.add('fx-' + d.effects);
  $$('[data-style-set]').forEach((b) => b.classList.toggle('on', (b.dataset.styleSet || '') === (d.styleSet || '')));
  citeCfg.style = d.citeStyle || 'apa'; $('#citeStyle').value = citeCfg.style;
  drawVRulerSoon();
}
/* ---------- Σχεδίαση: θέματα, χρώματα, σύνολα στυλ ---------- */
const DOC_THEMES = {
  grafida: { name: 'DOC', colors: 'grafida', body: 'Calibri', head: 'Calibri Light', set: '' },
  office: { name: 'Κλασικό γραφείο', colors: 'office', body: 'Calibri', head: 'Calibri Light', set: '' },
  facet: { name: 'Όψη', colors: 'forest', body: 'Trebuchet MS', head: 'Trebuchet MS', set: 'lined' },
  ion: { name: 'Ιόν', colors: 'ocean', body: 'Century Gothic', head: 'Century Gothic', set: 'caps' },
  retro: { name: 'Αναδρομή', colors: 'sunset', body: 'Georgia', head: 'Georgia', set: 'elegant' },
  slice: { name: 'Τομή', colors: 'rose', body: 'Segoe UI', head: 'Segoe UI Semibold', set: 'shaded' },
  mono: { name: 'Λιτό', colors: 'mono', body: 'Arial', head: 'Arial', set: 'centered' },
  paper: { name: 'Χαρτί', colors: 'office', body: 'Cambria', head: 'Cambria', set: 'elegant' },
  modern: { name: 'Σύγχρονο', colors: 'grafida', body: 'Aptos', head: 'Aptos Display', set: 'basic' },
};
const STYLE_SETS = { '': 'Προεπιλογή', basic: 'Βασικό', lined: 'Με γραμμή', shaded: 'Σκίαση', caps: 'Κεφαλαία', elegant: 'Κομψό', centered: 'Κεντραρισμένο' };

/** Συνδέει τα στοιχεία της διεπαφής (καλείται μία φορά στην εκκίνηση). */
export function init() {
  Object.assign(commands, {
    lineNumbers: () => { state.page.design.lineNumbers = !state.page.design.lineNumbers; applyDesign(); setDirty(true); },
    hyphenation: () => { state.page.design.hyphen = !state.page.design.hyphen; applyDesign(); setDirty(true); },
    pageSetupDialog: async () => {
      closeMenus();
      const pd = pageDims(); const cmv = (px) => (px / (96 / 2.54)).toFixed(2);
      const r = await dialog('Διαμόρφωση σελίδας', `<label>Περιθώρια (cm)</label><div class="grid2">
        <div><label>Πάνω</label><input type="number" id="psT" step="0.1" min="0" max="15" value="${cmv(pd.mt)}"></div>
        <div><label>Κάτω</label><input type="number" id="psB" step="0.1" min="0" max="15" value="${cmv(pd.mb)}"></div>
        <div><label>Αριστερά</label><input type="number" id="psL" step="0.1" min="0" max="15" value="${cmv(pd.ml)}"></div>
        <div><label>Δεξιά</label><input type="number" id="psR" step="0.1" min="0" max="15" value="${cmv(pd.mr)}"></div></div><div class="grid2">
        <div><label>Προσανατολισμός</label><select id="psO"><option value="portrait">Κατακόρυφος</option><option value="landscape">Οριζόντιος</option></select></div>
        <div><label>Μέγεθος χαρτιού</label><select id="psS">${Object.keys(PAGE_SIZES).map((k) => `<option>${k}</option>`).join('')}</select></div></div>`,
      [{ label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], (d) => { d.querySelector('#psO').value = state.page.orientation; d.querySelector('#psS').value = state.page.size; });
      if (r !== 'ok') return;
      const px = (id) => Math.round(Math.max(0, +$(id).value || 0) * (96 / 2.54));
      changeLayout({ margins: 'custom', custom: { t: px('#psT'), b: px('#psB'), l: px('#psL'), r: px('#psR') }, orientation: $('#psO').value, size: $('#psS').value });
    },
  });
  $('#docThemesMenu').innerHTML = Object.entries(DOC_THEMES).map(([k, t]) => {
    const c = THEMES[t.colors];
    return `<button class="dt-card" data-doc-theme="${k}"><b style="font-family:'${t.head}';color:${c.h1}">Αα</b><span style="font-family:'${t.body}'">Κείμενο</span><div class="tsw">${c.sw.map((x) => `<i style="background:${x}"></i>`).join('')}</div><span class="dt-name">${t.name}</span></button>`;
  }).join('');
  $('#colorsMenu').innerHTML = '<div class="menu-h">Χρώματα θέματος</div>' + Object.entries(THEMES).map(([k, t]) => `<button data-theme-colors="${k}"><span class="tsw">${t.sw.map((x) => `<i style="background:${x}"></i>`).join('')}</span>${t.name}</button>`).join('');
  $('#styleSetsGallery').innerHTML = Object.entries(STYLE_SETS).map(([k, n]) => `<button class="theme-card style-set ss-card-${k || 'default'}" data-style-set="${k}" title="${n}"><span class="ss-prev"><b>Τίτλος</b>Επικεφαλίδα 1<br>Κείμενο κείμενο κείμενο</span><small>${n}</small></button>`).join('');
  document.addEventListener('click', (e) => {
    const dt = e.target.closest('[data-doc-theme]'); const tc = e.target.closest('[data-theme-colors]'); const ss = e.target.closest('[data-style-set]');
    const d = state.page.design;
    if (dt) { const t = DOC_THEMES[dt.dataset.docTheme]; Object.assign(d, { theme: t.colors, bodyFont: t.body, headFont: t.head, styleSet: t.set }); closeMenus(); applyDesign(); setDirty(true); }
    if (tc) { d.theme = tc.dataset.themeColors; closeMenus(); applyDesign(); setDirty(true); }
    if (ss) { d.styleSet = ss.dataset.styleSet; applyDesign(); setDirty(true); }
  });
  commands.setDefaultDesign = () => { store.set('defaultDesign', { ...state.page.design, wm: '' }); toast('Η τρέχουσα σχεδίαση ορίστηκε ως προεπιλογή για τα νέα έγγραφα.'); };
}
