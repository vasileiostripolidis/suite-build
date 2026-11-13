// Καρτέλα «Κινήσεις»: συλλογή εφέ, επιλογές εφέ, προσθήκη κίνησης, τμήμα κινήσεων, χρονισμός, προεπισκόπηση,
// και αριθμημένα σήματα πάνω στα σχήματα όταν είναι ανοιχτή η καρτέλα (όπως στο PowerPoint).
import { S, $, $$, on, emit, slide, selected, commands, toast, esc } from './state.js';
import { EFFECTS, FX, CLASS_LABEL, DIR_LABEL, START_LABEL, newAnim, animsOf, orderNumbers, stepsOf } from '../core/anim.js';
import { registerMenu } from './menus.js';
import { icons } from './icons.js';
import { drawSlide, drawShape } from '../core/render.js';
import { imageGetter } from './images.js';
import { select } from './stage.js';

const images = imageGetter();
const change = (label, fn) => S.hist.change(label, fn);
const COLOR = { entr: '#2e9e5b', emph: '#d9a400', exit: '#c4373c' };
let current = null; // id της επιλεγμένης κίνησης (στο τμήμα κινήσεων)

const anims = () => (slide() ? animsOf(slide()) : []);
const ensure = (sl) => { if (!sl.anims) sl.anims = []; return sl.anims; };
/** Η «τρέχουσα» κίνηση: η επιλεγμένη στο τμήμα, αλλιώς η τελευταία του επιλεγμένου σχήματος. */
function cur() {
  const list = anims(); const c = list.find((a) => a.id === current); if (c && (!S.sel.length || S.sel.includes(c.sp))) return c;
  const sel = new Set(S.sel); return list.filter((a) => sel.has(a.sp)).at(-1) || null;
}
const curOfSelected = () => { const sel = new Set(S.sel); return anims().filter((a) => sel.has(a.sp)); };
const shapeName = (id) => { const s = slide()?.shapes.find((x) => x.id === id); if (!s) return '?'; const t = s.text?.paras?.map((p) => p.runs?.map((r) => r.t).join('')).join(' ').trim(); return s.name || t?.slice(0, 30) || (s.kind === 'pic' ? 'Εικόνα' : 'Σχήμα'); };

/** Εφαρμογή εφέ από τη συλλογή: αντικαθιστά τις κινήσεις των επιλεγμένων σχημάτων (όπως στο PowerPoint). */
function apply(fx) {
  const sl = slide(); const sel = selected(); if (!sel.length) { toast('Επιλέξτε πρώτα ένα ή περισσότερα σχήματα.'); return; }
  change(fx ? `Κίνηση: ${FX[fx].label}` : 'Κατάργηση κίνησης', () => {
    const list = ensure(sl); const ids = new Set(sel.map((s) => s.id));
    const keep = list.filter((a) => !ids.has(a.sp));
    const added = fx ? sel.map((s, i) => { const old = list.find((a) => a.sp === s.id); const a = newAnim(s.id, fx, i ? 'with' : old?.start || 'click'); if (old) { a.dur = FX[old.fx] && FX[old.fx].cls === FX[fx].cls ? old.dur : a.dur; a.delay = old.delay; } return a; }) : [];
    // στη θέση της πρώτης παλιάς κίνησης (αν υπήρχε), αλλιώς στο τέλος
    const at = list.findIndex((a) => ids.has(a.sp)); const before = at < 0 ? keep : keep.filter((a) => list.indexOf(a) < at); const after = at < 0 ? [] : keep.filter((a) => list.indexOf(a) > at);
    sl.anims = [...before, ...added, ...after]; current = added[0]?.id || null;
  });
  emit('changed'); refresh(); if (fx) preview(cur());
}
/** Προσθήκη κίνησης (επιπλέον, στο τέλος της σειράς). */
function add(fx) {
  const sl = slide(); const sel = selected(); if (!sel.length) { toast('Επιλέξτε πρώτα ένα σχήμα.'); return; }
  let first = null;
  change(`Προσθήκη κίνησης: ${FX[fx].label}`, () => { for (const [i, s] of sel.entries()) { const a = newAnim(s.id, fx, i ? 'with' : 'click'); ensure(sl).push(a); first ||= a; } });
  current = first?.id; emit('changed'); refresh(); preview(first);
}
function setProp(k, v, label) {
  const a = cur(); if (!a) return; const sl = slide();
  change(label, () => { const x = sl.anims.find((y) => y.id === a.id); x[k] = v; }); emit('changed'); refresh();
}
function move(d) {
  const a = cur(); if (!a) return; const sl = slide(); const list = sl.anims; const i = list.findIndex((x) => x.id === a.id); const j = i + d; if (j < 0 || j >= list.length) return;
  change(d < 0 ? 'Μετακίνηση κίνησης νωρίτερα' : 'Μετακίνηση κίνησης αργότερα', () => { [list[i], list[j]] = [list[j], list[i]]; }); emit('changed'); refresh();
}
function remove(id) { const sl = slide(); change('Κατάργηση κίνησης', () => { sl.anims = sl.anims.filter((a) => a.id !== id); }); if (current === id) current = null; emit('changed'); refresh(); }

/* ---------- προεπισκόπηση μέσα στην επεξεργασία ---------- */
let previewing = null;
/** Παίζει τις κινήσεις της διαφάνειας (ή μόνο μία) πάνω στον καμβά επεξεργασίας. */
export async function preview(only) {
  const sl = slide(); if (!sl) return; const list = only ? [only] : animsOf(sl); if (!list.length) { toast('Αυτή η διαφάνεια δεν έχει κινήσεις.'); return; }
  previewing?.abort?.(); const ctl = new AbortController(); previewing = ctl;
  const stage = $('#stage'); const base = $('#slideCanvas'); const z = S.zoom; const W = Math.round(S.pres.size.w * z); const H = Math.round(S.pres.size.h * z);
  const host = document.createElement('div'); Object.assign(host.style, { position: 'absolute', left: base.offsetLeft + 'px', top: base.offsetTop + 'px', width: W + 'px', height: H + 'px', overflow: 'hidden', zIndex: 4, pointerEvents: 'none' }); stage.appendChild(host);
  const dpr = window.devicePixelRatio || 1; const mk = (fn) => { const c = document.createElement('canvas'); c.width = Math.round(W * dpr); c.height = Math.round(H * dpr); Object.assign(c.style, { position: 'absolute', left: 0, top: 0, width: W + 'px', height: H + 'px' }); const x = c.getContext('2d'); x.setTransform(dpr, 0, 0, dpr, 0, 0); fn(x); return c; };
  // σενάριο: αν παίζει όλη η διαφάνεια, τα βήματα διαδοχικά με μικρή παύση στη θέση του κλικ
  const steps = only ? [{ items: [{ a: only, t: 0 }] }] : stepsOf(sl);
  const hidden = new Set(); if (!only) { for (const a of list) if (!hidden.has(a.sp) && a.cls === 'entr' && list.find((x) => x.sp === a.sp) === a) hidden.add(a.sp); } else if (only.cls === 'entr') hidden.add(only.sp);
  const bg = mk((x) => drawSlide(x, S.pres, sl, { scale: z, images, hidden: new Set([...hidden, ...steps[0].items.map((i) => i.a.sp)]) })); host.appendChild(bg);
  const { animateItem } = await import('./show.js');
  for (const st of steps) {
    if (ctl.signal.aborted) break;
    const els = []; const runs = [];
    for (const { a, t } of st.items) {
      const sp = sl.shapes.find((x) => x.id === a.sp); if (!sp) continue;
      const cv = mk((x) => { x.scale(z, z); drawShape(x, S.pres, sl, sp, { images }); }); host.appendChild(cv); els.push(cv);
      runs.push(animateItem(cv, a, t, { x: sp.x * z, y: sp.y * z, w: sp.w * z, h: sp.h * z }, W, H));
    }
    try { await Promise.all(runs.map((r) => r.finished)); } catch { /* */ }
    for (const { a } of st.items) { if (a.cls === 'entr') hidden.delete(a.sp); else if (a.cls === 'exit') hidden.add(a.sp); }
    const next = steps[steps.indexOf(st) + 1];
    const nb = mk((x) => drawSlide(x, S.pres, sl, { scale: z, images, hidden: new Set([...hidden, ...(next?.items.map((i) => i.a.sp) || [])]) }));
    host.replaceChild(nb, host.firstChild); for (const e of els) e.remove();
    if (next) await new Promise((r) => setTimeout(r, 350));
  }
  await new Promise((r) => setTimeout(r, 250)); host.remove(); if (previewing === ctl) previewing = null;
}

/* ---------- κορδέλα ---------- */
function galleryHtml(list, act) {
  return list.map((e) => `<button class="gal-item anim-item" data-${act}="${e.fx}" title="${CLASS_LABEL[e.cls]}: ${e.label}"><i data-lucide="${e.icon}" style="color:${COLOR[e.cls]}"></i><span>${e.label}</span></button>`).join('');
}
export function renderAnimRibbon() {
  const g = $('#animGal'); if (!g) return;
  const a = cur(); const fxNow = a?.fx;
  g.innerHTML = `<button class="gal-item anim-item" data-apply="" title="Χωρίς κίνηση"><i data-lucide="ban"></i><span>Καμία</span></button>${galleryHtml(EFFECTS.filter((e) => ['appear', 'fade', 'fly', 'float', 'split', 'wipe', 'zoom', 'pulse', 'spin', 'fadeOut', 'flyOut'].includes(e.fx)), 'apply')}`;
  $$('[data-apply]', g).forEach((b) => b.classList.toggle('on', (b.dataset.apply || null) === (curOfSelected().length ? fxNow : null)));
  icons(g);
  const has = !!a; const sel = S.sel.length > 0;
  $('#animStart').disabled = !has; $('#animDur').disabled = !has; $('#animDelay').disabled = !has;
  $$('[data-cmd="animEarlier"], [data-cmd="animLater"]').forEach((b) => { b.disabled = !has; });
  $$('[data-menu="animDirMenu"]').forEach((b) => { b.disabled = !has || !FX[a.fx].dirs; });
  $$('[data-menu="addAnimMenu"]').forEach((b) => { b.disabled = !sel; });
  if (has) { $('#animStart').value = a.start; if (document.activeElement !== $('#animDur')) $('#animDur').value = a.dur; if (document.activeElement !== $('#animDelay')) $('#animDelay').value = a.delay || 0; }
}
function renderPane() {
  const p = $('#animPane'); if (!p || p.hidden) return;
  const sl = slide(); const list = anims(); const nums = sl ? orderNumbers(sl) : new Map(); const c = cur();
  p.querySelector('.ap-list').innerHTML = list.length ? list.map((a) => `<div class="ap-row${c?.id === a.id ? ' on' : ''}" data-id="${a.id}"><span class="ap-n">${a.start === 'click' ? nums.get(a.id) : ''}</span><span class="ap-ic" style="background:${COLOR[a.cls]}" title="${CLASS_LABEL[a.cls]}"></span><span class="ap-t"><b>${esc(shapeName(a.sp))}</b><small>${esc(FX[a.fx].label)}${a.dir ? ' · ' + DIR_LABEL[a.dir] : ''} · ${START_LABEL[a.start]} · ${a.dur} δ.</small></span><button class="ap-x" data-del="${a.id}" title="Κατάργηση"><i data-lucide="x"></i></button></div>`).join('') : '<div class="ap-empty">Επιλέξτε ένα σχήμα και ένα εφέ από την καρτέλα «Κινήσεις».</div>';
  icons(p);
}
function refresh() { renderAnimRibbon(); renderPane(); emit('animsChanged'); }

/** Σήματα με τη σειρά κίνησης πάνω στα σχήματα (μόνο όταν είναι ανοιχτή η καρτέλα «Κινήσεις»). */
export function animBadges(ov, z) {
  if ($('.tab.active')?.dataset.tab !== 'animations') return; const sl = slide(); if (!sl) return;
  const nums = orderNumbers(sl); const seen = new Map();
  for (const a of animsOf(sl)) {
    const s = sl.shapes.find((x) => x.id === a.sp); if (!s) continue; const k = seen.get(s.id) || 0; seen.set(s.id, k + 1);
    const b = document.createElement('div'); b.className = 'anim-badge' + (a.id === current ? ' on' : ''); b.textContent = a.start === 'click' ? nums.get(a.id) : nums.get(a.id) || '0';
    b.style.left = 40 + s.x * z - 22 + k * 20 + 'px'; b.style.top = 40 + s.y * z + 'px'; b.style.background = COLOR[a.cls]; ov.appendChild(b);
  }
}

Object.assign(commands, {
  previewAnims: () => preview(),
  animPane: () => { const p = $('#animPane'); p.hidden = !p.hidden; $$('[data-cmd="animPane"]').forEach((b) => b.classList.toggle('on', !p.hidden)); renderPane(); },
  animEarlier: () => move(-1), animLater: () => move(1),
  removeAnims: () => apply(null),
});
registerMenu('addAnimMenu', () => ['entr', 'emph', 'exit'].flatMap((c) => [{ header: CLASS_LABEL[c] }, ...EFFECTS.filter((e) => e.cls === c).map((e) => ({ label: e.label, icon: e.icon, fn: () => add(e.fx) }))]));
registerMenu('animDirMenu', () => { const a = cur(); if (!a || !FX[a.fx].dirs) return [{ label: 'Δεν υπάρχουν επιλογές για αυτό το εφέ', disabled: true }]; return [{ header: 'Κατεύθυνση' }, ...FX[a.fx].dirs.map((d) => ({ label: DIR_LABEL[d], checked: a.dir === d, fn: () => setProp('dir', d, 'Επιλογές εφέ') }))]; });
registerMenu('animMoreMenu', () => ['entr', 'emph', 'exit'].flatMap((c) => [{ header: CLASS_LABEL[c] }, ...EFFECTS.filter((e) => e.cls === c).map((e) => ({ label: e.label, icon: e.icon, fn: () => apply(e.fx) }))]));

export function initAnims() {
  document.addEventListener('click', (e) => { const b = e.target.closest('[data-apply]'); if (b) apply(b.dataset.apply || null); });
  $('#animStart').addEventListener('change', (e) => setProp('start', e.target.value, 'Έναρξη κίνησης'));
  $('#animDur').addEventListener('change', (e) => setProp('dur', Math.max(0, Math.min(60, +e.target.value || 0)), 'Διάρκεια κίνησης'));
  $('#animDelay').addEventListener('change', (e) => setProp('delay', Math.max(0, Math.min(60, +e.target.value || 0)), 'Καθυστέρηση κίνησης'));
  const p = $('#animPane');
  p.addEventListener('click', (e) => {
    const del = e.target.closest('[data-del]'); if (del) { remove(del.dataset.del); return; }
    if (e.target.closest('[data-a="play"]')) { preview(); return; }
    if (e.target.closest('[data-a="close"]')) { commands.animPane(); return; }
    if (e.target.closest('[data-a="up"]')) { move(-1); return; } if (e.target.closest('[data-a="down"]')) { move(1); return; }
    const row = e.target.closest('.ap-row'); if (row) { current = row.dataset.id; const a = anims().find((x) => x.id === current); if (a) select([a.sp]); refresh(); emit('selection'); }
  });
  p.addEventListener('dblclick', (e) => { const row = e.target.closest('.ap-row'); if (row) { const a = anims().find((x) => x.id === row.dataset.id); if (a) preview(a); } });
  on('selection', () => { const c = anims().find((a) => a.id === current); if (c && !S.sel.includes(c.sp)) current = null; refresh(); });
  on('slide', () => { current = null; refresh(); });
  on('changed', () => { renderAnimRibbon(); renderPane(); });
}
