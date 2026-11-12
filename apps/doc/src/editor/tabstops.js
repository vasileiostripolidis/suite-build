// Στηλοθέτες όπως στο Word: κάθε χαρακτήρας \t αποκτά πλάτος ώστε το κείμενο που ακολουθεί να ευθυγραμμίζεται στον
// επόμενο στηλοθέτη της παραγράφου (αριστερά/κέντρο/δεξιά/δεκαδικός/ράβδος), με οδηγό (τελείες, παύλες, γραμμή).
// Δύο περάσματα: μέτρηση θέσεων με coordsAtPos και εφαρμογή διακοσμήσεων· επαναλαμβάνεται μόνο όταν αλλάζουν τα πλάτη.
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

const key = new PluginKey('tabStops');
const PT = 96 / 72; // px ανά pt
export const tabDefaults = { every: 36 }; // pt (1,27 cm)

function measure(view) {
  const out = []; const { doc } = view.state;
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    if (!node.textContent.includes('\t')) return false;
    const dom = view.nodeDOM(pos); if (!dom || !dom.getBoundingClientRect) return false;
    const r = dom.getBoundingClientRect(); const scale = dom.offsetWidth ? r.width / dom.offsetWidth : 1;
    const cs = getComputedStyle(dom); const left = r.left + (parseFloat(cs.paddingLeft) || 0) * scale;
    const stops = (node.attrs.tabs || []).map((t) => ({ ...t, px: t.pos * PT })).sort((a, b) => a.px - b.px);
    const text = []; node.forEach((ch, off) => { if (ch.isText) text.push([pos + 1 + off, ch.text]); });
    for (const [start, t] of text) {
      for (let i = t.indexOf('\t'); i >= 0; i = t.indexOf('\t', i + 1)) {
        const p = start + i;
        let x; try { x = (view.coordsAtPos(p, 1).left - left) / scale; } catch { continue; }
        let stop = stops.find((s) => s.px > x + 1 && s.type !== 'bar');
        if (!stop) { const e = tabDefaults.every * PT; stop = { px: Math.floor(x / e + 1) * e, type: 'left', leader: 'none' }; if (stop.px - x < 2) stop.px += e; }
        let w = stop.px - x;
        if (stop.type !== 'left') {
          // πλάτος του κειμένου που ακολουθεί μέχρι το επόμενο tab ή το τέλος της γραμμής
          const rest = node.textBetween(p - pos, node.content.size); const nt = rest.indexOf('\t', 1);
          let seg = nt > 0 ? rest.slice(1, nt) : rest.slice(1);
          if (stop.type === 'decimal') { const d = seg.search(/[.,]/); if (d >= 0) seg = seg.slice(0, d); }
          let segW = 0; try { const a = view.coordsAtPos(p + 1, 1).left; const b = view.coordsAtPos(p + 1 + seg.length, -1).left; segW = Math.max(0, (b - a) / scale); } catch { /* */ }
          w = stop.type === 'center' ? stop.px - segW / 2 - x : stop.px - segW - x;
        }
        out.push({ p, w: Math.max(2, Math.round(w)), leader: stop.leader || 'none' });
      }
    }
    return false;
  });
  return out;
}
function barDecos(doc) {
  const d = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    const bars = (node.attrs.tabs || []).filter((t) => t.type === 'bar');
    if (bars.length) d.push(Decoration.node(pos, pos + node.nodeSize, { style: `background-image:${bars.map(() => 'linear-gradient(#000,#000)').join(',')};background-size:${bars.map(() => '1px 100%').join(',')};background-position:${bars.map((b) => `${b.pos * PT}px 0`).join(',')};background-repeat:no-repeat` }));
    return false;
  });
  return d;
}

export const TabStops = Extension.create({
  name: 'tabStops',
  addProseMirrorPlugins() {
    return [new Plugin({
      key,
      state: {
        init: () => ({ list: [], set: DecorationSet.empty }),
        apply(tr, v, _old, st) {
          const m = tr.getMeta(key);
          if (m) {
            const decos = m.map(({ p, w, leader }) => Decoration.inline(p, p + 1, { class: 'tab-char' + (leader !== 'none' ? ' tl-' + leader : ''), style: `width:${w}px` }));
            return { list: m, set: DecorationSet.create(st.doc, [...decos, ...barDecos(st.doc)]) };
          }
          return tr.docChanged ? { list: v.list, set: v.set.map(tr.mapping, tr.doc) } : v;
        },
      },
      props: { decorations: (st) => key.getState(st).set },
      view(view) {
        let raf = 0; let passes = 0;
        const run = () => {
          raf = 0;
          const m = measure(view);
          if (JSON.stringify(m) === JSON.stringify(key.getState(view.state).list)) return;
          view.dispatch(view.state.tr.setMeta(key, m).setMeta('addToHistory', false));
          if (++passes < 4) schedule();
        };
        const schedule = () => { if (!raf) raf = requestAnimationFrame(run); };
        schedule();
        return {
          update: (v, prevState) => { if (v.state.doc !== prevState.doc) { passes = 0; schedule(); } },
          destroy: () => cancelAnimationFrame(raf),
        };
      },
    })];
  },
});
