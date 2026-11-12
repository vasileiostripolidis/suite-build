// Ορθογραφικός έλεγχος (F7) με τα λεξικά των Windows (ίδια με του Office/DOC). Ελέγχει τα κελιά κειμένου
// του φύλλου (όχι τύπους), από το ενεργό κελί και μετά, όπως το Excel.
import { S, $, sheet, toast, emit, commands } from './state.js';
import { render } from './grid.js';
import { selectCell } from './sel.js';
import { isDesktop } from './files.js';
import { keyRow, keyCol } from '../engine/address.js';
import { lockedIn } from './guard.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const LANGS = [['el-GR', 'Ελληνικά'], ['en-US', 'Αγγλικά (ΗΠΑ)'], ['en-GB', 'Αγγλικά (Ηνωμένο Βασίλειο)'], ['de-DE', 'Γερμανικά'], ['fr-FR', 'Γαλλικά']];
const store = { get: (k, d) => { try { const v = localStorage.getItem('xls.' + k); return v == null ? d : JSON.parse(v); } catch { return d; } }, set: (k, v) => { try { localStorage.setItem('xls.' + k, JSON.stringify(v)); } catch { /* */ } } };
const invoke = async (cmd, args) => (await import('@tauri-apps/api/core')).invoke(cmd, args);
/** Γλώσσα λέξης: ελληνικά αν έχει ελληνικούς χαρακτήρες, αλλιώς η επιλεγμένη «ξένη» γλώσσα. */
const langOf = (w, other) => (/[Ͱ-Ͽἀ-῿]/.test(w) ? 'el-GR' : other);
const WORD = /[\p{L}\p{M}][\p{L}\p{M}'’-]*/gu;
const cache = new Map();
async function check(word, lang) {
  const k = lang + '|' + word; if (cache.has(k)) return cache.get(k);
  let r; try { const [ok, sugg] = await invoke('spell_check', { word, lang }); r = { ok, sugg }; } catch { r = { ok: true, sugg: [], unsupported: true }; }
  cache.set(k, r); return r;
}
/** Λέξεις που δεν ελέγχονται: με ψηφία, ΚΕΦΑΛΑΙΑ (αν έχει επιλεγεί), διευθύνσεις web/email. */
function skip(w, text) { if (w.length < 2) return true; if (store.get('spellIgnoreUpper', true) && w === w.toLocaleUpperCase('el') && /\p{L}{2}/u.test(w)) return true; return /https?:|www\.|@/.test(text) && /[./@]/.test(text); }

export async function spellCheck() {
  if (!isDesktop) return toast('Ο ορθογραφικός έλεγχος χρησιμοποιεί τα λεξικά των Windows και είναι διαθέσιμος στην εφαρμογή για υπολογιστή.', 4500);
  if (S.editing) return;
  const si = S.si; const sh = sheet(); const ignore = new Set(store.get('spellIgnoreAll', []).map((x) => x.toLowerCase()));
  let other = store.get('spellLang', 'en-US');
  // κελιά κειμένου ταξινομημένα κατά γραμμή, από το ενεργό κελί και μετά (με αναδίπλωση στην αρχή)
  const sel = S.sel.ranges[0]; const multi = sel.r1 !== sel.r2 || sel.c1 !== sel.c2;
  const cells = [...sh.cells.entries()].filter(([k, c]) => c.f == null && typeof c.v === 'string' && !c.dt).map(([k]) => [keyRow(k), keyCol(k)])
    .filter(([r, c]) => !multi || (r >= sel.r1 && r <= sel.r2 && c >= sel.c1 && c <= sel.c2))
    .sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const start = cells.findIndex(([r, c]) => r > S.sel.r || (r === S.sel.r && c >= S.sel.c)); const order = start > 0 ? [...cells.slice(start), ...cells.slice(0, start)] : cells;
  const changeAll = new Map(); let changed = 0; let tested = 0; let unsupported = false;
  for (const [r, c] of order) {
    let text = String(sh.cell(r, c)?.v ?? ''); let m; WORD.lastIndex = 0; const words = [];
    while ((m = WORD.exec(text))) words.push([m[0], m.index]);
    let shift = 0;
    for (const [w0, at] of words) {
      const w = w0.replace(/['’-]+$/, ''); if (skip(w, text) || ignore.has(w.toLowerCase())) continue;
      if (changeAll.has(w)) { const to = changeAll.get(w); text = text.slice(0, at + shift) + to + text.slice(at + shift + w.length); shift += to.length - w.length; continue; }
      const lang = langOf(w, other); const res = await check(w, lang); tested++; if (res.unsupported) { unsupported = true; continue; } if (res.ok) continue;
      selectCell(r, c); render();
      const act = await ask(w, res.sugg, text, lang, other);
      if (!act) { if (changed) { toast(`Ο έλεγχος σταμάτησε. Έγιναν ${changed} αλλαγές.`); } return; }
      if (act.lang && act.lang !== other) { other = act.lang; store.set('spellLang', other); cache.clear(); }
      if (act.a === 'ignoreAll') { ignore.add(w.toLowerCase()); store.set('spellIgnoreAll', [...ignore].slice(-2000)); }
      if (act.a === 'add') { try { await invoke('spell_add', { word: w, lang }); cache.delete(lang + '|' + w); } catch { toast('Δεν ήταν δυνατή η προσθήκη στο λεξικό.'); } }
      if ((act.a === 'change' || act.a === 'changeAll') && act.to && act.to !== w) {
        if (lockedIn([{ r1: r, c1: c, r2: r, c2: c }])) return;
        if (act.a === 'changeAll') changeAll.set(w, act.to);
        text = text.slice(0, at + shift) + act.to + text.slice(at + shift + w.length); shift += act.to.length - w.length; changed++;
        const t = text; S.doc.change('Ορθογραφία', () => S.doc.input(si, r, c, /^[=+\-@]/.test(t) ? "'" + t : t)); emit('changed'); render();
      }
    }
    if (changeAll.size && text !== String(sh.cell(r, c)?.v ?? '')) { const t = text; S.doc.change('Ορθογραφία', () => S.doc.input(si, r, c, t)); changed++; }
  }
  if (unsupported && !tested) return toast('Δεν βρέθηκε λεξικό των Windows για τη γλώσσα. Πρόσθεσέ το από Ρυθμίσεις → Ώρα και γλώσσα → Γλώσσα.', 5000);
  toast(changed ? `Ο ορθογραφικός έλεγχος ολοκληρώθηκε. Έγιναν ${changed} αλλαγές.` : 'Ο ορθογραφικός έλεγχος ολοκληρώθηκε. Είστε έτοιμοι!', 3000);
}
function ask(word, sugg, text, lang, other) {
  return new Promise((resolve) => {
    const d = document.createElement('dialog'); d.className = 'spell-dlg';
    const ctx = esc(text).replace(new RegExp(word.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')), (m) => `<mark>${m}</mark>`);
    d.innerHTML = `<form method="dialog"><div class="dlg-h">Ορθογραφία: ${lang === 'el-GR' ? 'Ελληνικά' : LANGS.find((l) => l[0] === lang)?.[1] || lang}</div><div class="dlg-b">
      <div class="fc-lbl">Δεν υπάρχει στο λεξικό:</div><div class="spell-ctx">${ctx}</div>
      <label class="fld">Αλλαγή σε:<input name="to" value="${esc(sugg[0] || word)}"></label>
      <div class="fc-lbl">Προτάσεις:</div><select name="sg" size="6" class="spell-sugg">${sugg.length ? sugg.map((s, i) => `<option${i === 0 ? ' selected' : ''}>${esc(s)}</option>`).join('') : '<option disabled>(Δεν υπάρχουν προτάσεις)</option>'}</select>
      <label class="fld">Γλώσσα για λέξεις με λατινικούς χαρακτήρες:<select name="lang">${LANGS.filter((l) => l[0] !== 'el-GR').map(([k, l]) => `<option value="${k}"${k === other ? ' selected' : ''}>${l}</option>`).join('')}</select></label>
      </div><div class="dlg-f spell-btns"><button type="button" class="pbtn" data-a="ignore">Παράβλεψη μία φορά</button><button type="button" class="pbtn" data-a="ignoreAll">Παράβλεψη όλων</button><button type="button" class="pbtn" data-a="add">Προσθήκη στο λεξικό</button><button type="button" class="pbtn" data-a="changeAll">Αλλαγή όλων</button><button type="button" class="pbtn primary" data-a="change">Αλλαγή</button><button type="button" class="pbtn" data-a="cancel">Άκυρο</button></div></form>`;
    document.body.appendChild(d); let res = null;
    const to = d.querySelector('[name=to]'); const sg = d.querySelector('[name=sg]');
    sg.addEventListener('change', () => { to.value = sg.value; }); sg.addEventListener('dblclick', () => d.querySelector('[data-a=change]').click());
    d.querySelectorAll('[data-a]').forEach((b) => b.addEventListener('click', () => { const a = b.dataset.a; res = a === 'cancel' ? null : { a, to: to.value.trim(), lang: d.querySelector('[name=lang]').value }; d.close(); }));
    d.addEventListener('close', () => { d.remove(); $('#cellInput').focus(); resolve(res); });
    d.showModal(); to.focus(); to.select();
  });
}
document.addEventListener('keydown', (e) => { if (e.key === 'F7' && !e.ctrlKey && !e.altKey && !e.shiftKey && !document.querySelector('dialog[open]')) { e.preventDefault(); e.stopImmediatePropagation(); spellCheck(); } }, true);
Object.assign(commands, { spellCheck });
