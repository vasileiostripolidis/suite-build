// Διάταξη σελίδας → Θέματα: συλλογή θεμάτων, Χρώματα, Γραμματοσειρές (με αναίρεση).
import { S, toast, emit } from './state.js';
import { render } from './grid.js';
import { registerMenu } from './menus.js';
import { THEMES, themeOf, applyTheme, syncDefaultFont } from '../core/themes.js';
import { Doc } from '../core/doc.js';
Doc.hooks.push((doc, e, kind) => { if (kind !== 'push' && e.type === 'snap' && doc.wb === S.wb) syncDefaultFont(S.wb); });

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const sw = (t, n = 6) => t.colors.slice(4, 4 + n).map((c) => `<i style="background:#${c}"></i>`).join('');
function apply(t, opts, label) {
  S.doc.structural(label, () => applyTheme(S.wb, t, opts));
  emit('changed'); render(); toast(`Θέμα: ${themeOf(S.wb).name}`);
}
const cur = () => themeOf(S.wb);
registerMenu('plThemes', () => [{ header: 'Θέματα του Office και του XLS' }, { cols: 3, grid: THEMES.map((t) => ({ title: `${t.name} (${t.major} / ${t.minor})`, html: `<div class="theme-tile${cur().id === t.id ? ' on' : ''}"><div class="tt-aa" style="font-family:'${esc(t.minor)}';color:#${t.colors[3]}">Aa</div><div class="tt-sw">${sw(t)}</div><small>${esc(t.name)}</small></div>`, fn: () => apply(t, {}, 'Θέμα') })) }]);
registerMenu('plColors', () => [{ header: 'Χρώματα θέματος' }, ...THEMES.map((t) => ({ html: `<span class="tc-sw">${sw(t, 8)}</span> ${esc(t.name)}${cur().colors.join() === t.colors.join() ? ' ✓' : ''}`, fn: () => apply(t, { fonts: false }, 'Χρώματα θέματος') }))]);
registerMenu('plFonts', () => [{ header: 'Γραμματοσειρές θέματος' }, ...THEMES.filter((t, i, a) => a.findIndex((x) => x.major === t.major && x.minor === t.minor) === i).map((t) => ({ html: `<span class="tf"><b style="font-family:'${esc(t.major)}'">${esc(t.major)}</b><span style="font-family:'${esc(t.minor)}'">${esc(t.minor)}</span></span>${cur().minor === t.minor && cur().major === t.major ? ' ✓' : ''}`, fn: () => apply(t, { colors: false }, 'Γραμματοσειρές θέματος') }))]);
