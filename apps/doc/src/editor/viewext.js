// Επεκτάσεις προβολής: σύμπτυξη διάρθρωσης και εμφάνιση συλλαβών (για τη λειτουργία ανάγνωσης).
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

export const okey = new PluginKey('outline');
export const outlineCtx = { collapsed: new Set(), level: 9, firstLine: false, triangles: true };
/** Κρύβει (με διακοσμήσεις) τα μπλοκ κάτω από συμπτυγμένες επικεφαλίδες και όσα είναι πάνω από το «Εμφάνιση επιπέδου». */
export const OutlineFold = Extension.create({
  name: 'outlineFold',
  addProseMirrorPlugins() {
    return [new Plugin({
      key: okey,
      state: {
        init: () => 0,
        apply(tr, v) { if (tr.docChanged && outlineCtx.collapsed.size) outlineCtx.collapsed = new Set([...outlineCtx.collapsed].map((p) => (typeof p === 'number' ? tr.mapping.map(p) : p))); return v + 1; },
      },
      props: {
        decorations(st) {
          const ol = document.body.classList.contains('outline-view');
          if (!ol && !outlineCtx.collapsed.size && !outlineCtx.triangles) return null;
          const decos = []; let hideUnder = null; let hi = 0;
          st.doc.forEach((n, pos) => {
            const lvl = n.type.name === 'heading' ? n.attrs.level : 10;
            if (hideUnder != null && lvl <= hideUnder) hideUnder = null;
            const hidden = hideUnder != null || (ol && lvl > outlineCtx.level);
            if (hidden) decos.push(Decoration.node(pos, pos + n.nodeSize, { class: 'ol-hidden' }));
            if (n.type.name === 'heading') {
              const key = n.textContent + '|' + pos;
              const col = outlineCtx.collapsed.has(n.attrs.id || key) || outlineCtx.collapsed.has(pos);
              decos.push(Decoration.node(pos, pos + n.nodeSize, { class: col ? 'ol-collapsed' : 'ol-open' }));
              if (!ol && outlineCtx.triangles !== false) decos.push(Decoration.widget(pos + 1, () => { const b = document.createElement('span'); b.className = 'hd-tri' + (col ? ' col' : ''); b.contentEditable = 'false'; b.title = col ? 'Ανάπτυξη' : 'Σύμπτυξη'; b.textContent = col ? '▸' : '▾'; return b; }, { side: -1, key: 'tri' + (n.attrs.id || hi) + (col ? 'c' : 'o') }));
              hi++; // σταθερό κλειδί (όχι η θέση): το τρίγωνο δεν ξαναφτιάχνεται όταν γράφεις πιο πάνω
              if (col && hideUnder == null) hideUnder = n.attrs.level;
            }
          });
          return DecorationSet.create(st.doc, decos);
        },
      },
    })];
  },
});
/* =================== Συλλαβές (ανάγνωση) =================== */
const V = 'αάεέηήιίϊΐοόυύϋΰωώaeiouyAEIOUYΑΆΕΈΗΉΙΊΪΟΌΥΎΫΩΏ';
const DIPH = /^(αι|ει|οι|υι|ου|αυ|ευ|ηυ|ού|αί|εί|οί|υί|αύ|εύ|ηύ)/i;
const ONSETS = new Set(['βγ', 'βδ', 'βλ', 'βρ', 'γδ', 'γκ', 'γλ', 'γν', 'γρ', 'δρ', 'θλ', 'θν', 'θρ', 'κλ', 'κν', 'κρ', 'κτ', 'μν', 'μπ', 'ντ', 'πλ', 'πν', 'πρ', 'πτ', 'σβ', 'σγ', 'σθ', 'σκ', 'σλ', 'σμ', 'σν', 'σπ', 'στ', 'σφ', 'σχ', 'τζ', 'τμ', 'τρ', 'τσ', 'φθ', 'φλ', 'φρ', 'φτ', 'χθ', 'χλ', 'χν', 'χρ', 'στρ', 'σπρ', 'σκλ', 'σκρ', 'σφρ', 'σχν', 'μπρ', 'ντρ', 'γκρ', 'bl', 'br', 'cl', 'cr', 'dr', 'fl', 'fr', 'gl', 'gr', 'pl', 'pr', 'sc', 'sk', 'sl', 'sm', 'sn', 'sp', 'st', 'sw', 'tr', 'th', 'ch', 'sh', 'ph', 'wh', 'str', 'spr', 'scr']);
/** Επιστρέφει τα σημεία χωρισμού συλλαβών μιας λέξης (ελληνικά με βάση τους κανόνες συλλαβισμού, αγγλικά κατά προσέγγιση). */
export function syllableBreaks(w) {
  const isV = (c) => V.includes(c); const out = []; const lw = w.toLowerCase();
  // ομάδες: φωνήεντα (με δίψηφα) και σύμφωνα
  const groups = []; let i = 0;
  while (i < lw.length) {
    if (isV(lw[i])) { let j = i + 1; const d = lw.slice(i).match(DIPH); if (d) j = i + d[0].length; else while (j < lw.length && isV(lw[j]) && /[ιυ]/.test(lw[j]) && false) j++; groups.push({ v: true, s: i, e: j }); i = j; }
    else { let j = i; while (j < lw.length && !isV(lw[j])) j++; groups.push({ v: false, s: i, e: j }); i = j; }
  }
  for (let g = 1; g < groups.length - 1; g++) {
    const G = groups[g];
    if (!G.v) { const cons = lw.slice(G.s, G.e); if (!groups[g - 1].v || !groups[g + 1]?.v) continue; let k = 0; while (k < cons.length - 1 && !ONSETS.has(cons.slice(k)) ) k++; out.push(G.s + (cons.length === 1 ? 0 : k)); }
    else if (groups[g - 1].v) out.push(G.s); // διαδοχικά φωνήεντα (χασμωδία)
  }
  if (groups.length > 1 && groups[0].v && groups[1].v) out.push(groups[1].s);
  return [...new Set(out)].filter((x) => x > 0 && x < w.length).sort((a, b) => a - b);
}
export const skey = new PluginKey('syllables');
export const Syllables = Extension.create({
  name: 'syllables',
  addProseMirrorPlugins() {
    return [new Plugin({
      key: skey,
      props: {
        decorations(st) {
          if (!document.body.classList.contains('show-syllables')) return null;
          const decos = [];
          st.doc.descendants((n, pos) => {
            if (!n.isText) return true;
            for (const m of n.text.matchAll(/[\p{L}]{4,}/gu)) for (const b of syllableBreaks(m[0])) decos.push(Decoration.widget(pos + m.index + b, () => { const s = document.createElement('span'); s.className = 'syl-dot'; s.textContent = '·'; return s; }, { side: -1 }));
            return false;
          });
          return DecorationSet.create(st.doc, decos);
        },
      },
    })];
  },
});

