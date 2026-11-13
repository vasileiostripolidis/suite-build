// Κινήσεις (εφέ εισόδου, έμφασης, εξόδου) σε σχήματα: κατάλογος εφέ, βήματα προβολής, εγγραφή και ανάγνωση p:timing (.pptx).
// anim = { id, sp: id σχήματος, cls: 'entr'|'emph'|'exit', fx, dir?, start: 'click'|'with'|'after', dur (δευτ.), delay (δευτ.) }
import { uid } from './model.js';

export const EFFECTS = [
  { fx: 'appear', cls: 'entr', label: 'Εμφάνιση', preset: 1, icon: 'sparkle' },
  { fx: 'fade', cls: 'entr', label: 'Σβήσιμο', preset: 10, icon: 'sun-dim' },
  { fx: 'fly', cls: 'entr', label: 'Πέταγμα μέσα', preset: 2, icon: 'plane-landing', dirs: ['b', 't', 'l', 'r'] },
  { fx: 'float', cls: 'entr', label: 'Αιώρηση μέσα', preset: 42, icon: 'move-up' },
  { fx: 'split', cls: 'entr', label: 'Διαίρεση', preset: 16, icon: 'columns-2', dirs: ['vert', 'horz'] },
  { fx: 'wipe', cls: 'entr', label: 'Σκούπισμα', preset: 22, icon: 'panel-left-open', dirs: ['b', 't', 'l', 'r'] },
  { fx: 'wheel', cls: 'entr', label: 'Τροχός', preset: 21, icon: 'loader' },
  { fx: 'zoom', cls: 'entr', label: 'Μεγέθυνση', preset: 53, icon: 'zoom-in' },
  { fx: 'pulse', cls: 'emph', label: 'Παλμός', preset: 26, icon: 'activity' },
  { fx: 'spin', cls: 'emph', label: 'Περιστροφή', preset: 8, icon: 'rotate-cw' },
  { fx: 'grow', cls: 'emph', label: 'Μεγέθυνση/σμίκρυνση', preset: 6, icon: 'maximize-2' },
  { fx: 'teeter', cls: 'emph', label: 'Ταλάντευση', preset: 32, icon: 'audio-waveform' },
  { fx: 'disappear', cls: 'exit', label: 'Εξαφάνιση', preset: 1, icon: 'eye-off' },
  { fx: 'fadeOut', cls: 'exit', label: 'Σβήσιμο', preset: 10, icon: 'sun-dim' },
  { fx: 'flyOut', cls: 'exit', label: 'Πέταγμα έξω', preset: 2, icon: 'plane-takeoff', dirs: ['b', 't', 'l', 'r'] },
  { fx: 'wipeOut', cls: 'exit', label: 'Σκούπισμα', preset: 22, icon: 'panel-left-close', dirs: ['b', 't', 'l', 'r'] },
  { fx: 'zoomOut', cls: 'exit', label: 'Σμίκρυνση', preset: 53, icon: 'zoom-out' },
];
export const FX = Object.fromEntries(EFFECTS.map((e) => [e.fx, e]));
export const CLASS_LABEL = { entr: 'Είσοδος', emph: 'Έμφαση', exit: 'Έξοδος' };
export const DIR_LABEL = { b: 'Από κάτω', t: 'Από πάνω', l: 'Από αριστερά', r: 'Από δεξιά', vert: 'Κατακόρυφα', horz: 'Οριζόντια' };
export const START_LABEL = { click: 'Με κλικ', with: 'Μαζί με το προηγούμενο', after: 'Μετά το προηγούμενο' };
const DEF_DUR = { appear: 0, disappear: 0, pulse: 0.5, spin: 2, grow: 2, teeter: 1 };

export function newAnim(sp, fx, start = 'click') {
  const e = FX[fx]; return { id: uid('an'), sp, cls: e.cls, fx, dir: e.dirs?.[0], start, dur: DEF_DUR[fx] ?? 0.5, delay: 0 };
}
/** Οι κινήσεις μιας διαφάνειας χωρίς αναφορές σε σχήματα που δεν υπάρχουν πια. */
export function animsOf(slide) { const ids = new Set(slide.shapes.map((s) => s.id)); return (slide.anims || []).filter((a) => ids.has(a.sp) && FX[a.fx]); }

/**
 * Βήματα προβολής: κάθε «Με κλικ» ξεκινά νέο βήμα. Μέσα στο βήμα, οι κινήσεις έχουν χρόνο έναρξης (δευτ.):
 * «Μαζί» ξεκινά μαζί με την προηγούμενη, «Μετά» όταν τελειώσει η προηγούμενη ομάδα. auto: το πρώτο βήμα ξεκινά μόνο του.
 */
export function stepsOf(slide) {
  const steps = []; let cur = null; let groupStart = 0; let groupEnd = 0;
  for (const a of animsOf(slide)) {
    if (!cur || a.start === 'click') { cur = { auto: !steps.length && a.start !== 'click', items: [] }; steps.push(cur); groupStart = 0; groupEnd = 0; }
    if (a.start === 'after') groupStart = groupEnd;
    const t = groupStart + (a.delay || 0); cur.items.push({ a, t, end: t + (a.dur || 0) });
    groupEnd = Math.max(groupEnd, t + (a.dur || 0));
  }
  return steps;
}
/** Σειρά (αριθμός κλικ) κάθε κίνησης, για τα σήματα στην επεξεργασία. */
export function orderNumbers(slide) {
  const out = new Map(); stepsOf(slide).forEach((st, i) => { const n = st.auto ? 0 : stepsOf(slide)[0]?.auto ? i : i + 1; for (const it of st.items) out.set(it.a.id, n); }); return out;
}
/** Σχήματα που είναι κρυφά στην αρχή της διαφάνειας (έχουν πρώτη κίνηση εισόδου). */
export function initiallyHidden(slide) {
  const first = new Map(); for (const a of animsOf(slide)) if (!first.has(a.sp)) first.set(a.sp, a.cls);
  return new Set([...first].filter(([, c]) => c === 'entr').map(([sp]) => sp));
}

/* ---------- εγγραφή p:timing ---------- */
const SUB = { t: 1, r: 2, b: 4, l: 8, vert: 21, horz: 26 };
const WIPE = { b: 'up', t: 'down', l: 'right', r: 'left' };
export function timingXml(slide, spidOf, hasText) {
  const steps = stepsOf(slide); if (!steps.length) return '';
  let n = 3; const id = () => n++;
  const tgt = (sp) => `<p:tgtEl><p:spTgt spid="${spidOf(sp)}"/></p:tgtEl>`;
  const ms = (s) => Math.max(1, Math.round(s * 1000));
  const setVis = (a, val, at = 0) => `<p:set><p:cBhvr><p:cTn id="${id()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${at}"/></p:stCondLst></p:cTn>${tgt(a.sp)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${val}"/></p:to></p:set>`;
  const anim = (a, attr, from, to) => `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="${id()}" dur="${ms(a.dur)}" fill="hold"/>${tgt(a.sp)}<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="${from}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${to}"/></p:val></p:tav></p:tavLst></p:anim>`;
  const effect = (a, tr, filter) => `<p:animEffect transition="${tr}" filter="${filter}"><p:cBhvr><p:cTn id="${id()}" dur="${ms(a.dur)}"/>${tgt(a.sp)}</p:cBhvr></p:animEffect>`;
  const off = { b: ['#ppt_x', '1+#ppt_h/2'], t: ['#ppt_x', '0-#ppt_h/2'], l: ['0-#ppt_w/2', '#ppt_y'], r: ['1+#ppt_w/2', '#ppt_y'] };
  function bhv(a) {
    const d = a.dir || 'b'; const out = a.cls === 'exit'; const end = ms(a.dur) - 1;
    switch (a.fx) {
      case 'appear': return setVis(a, 'visible');
      case 'disappear': return setVis(a, 'hidden');
      case 'fade': return setVis(a, 'visible') + effect(a, 'in', 'fade');
      case 'fadeOut': return effect(a, 'out', 'fade') + setVis(a, 'hidden', end);
      case 'fly': return setVis(a, 'visible') + anim(a, 'ppt_x', off[d][0], '#ppt_x') + anim(a, 'ppt_y', off[d][1], '#ppt_y');
      case 'flyOut': return anim(a, 'ppt_x', '#ppt_x', off[d][0]) + anim(a, 'ppt_y', '#ppt_y', off[d][1]) + setVis(a, 'hidden', end);
      case 'float': return setVis(a, 'visible') + effect(a, 'in', 'fade') + anim(a, 'ppt_y', '#ppt_y+.1', '#ppt_y');
      case 'split': return setVis(a, 'visible') + effect(a, 'in', d === 'horz' ? 'barn(inHorizontal)' : 'barn(inVertical)');
      case 'wipe': return setVis(a, 'visible') + effect(a, 'in', `wipe(${WIPE[d]})`);
      case 'wipeOut': return effect(a, 'out', `wipe(${WIPE[d]})`) + setVis(a, 'hidden', end);
      case 'wheel': return setVis(a, 'visible') + effect(a, 'in', 'wheel(1)');
      case 'zoom': return setVis(a, 'visible') + anim(a, 'ppt_w', '0', '#ppt_w') + anim(a, 'ppt_h', '0', '#ppt_h') + effect(a, 'in', 'fade');
      case 'zoomOut': return anim(a, 'ppt_w', '#ppt_w', '0') + anim(a, 'ppt_h', '#ppt_h', '0') + effect(a, 'out', 'fade') + setVis(a, 'hidden', end);
      case 'spin': return `<p:animRot by="21600000"><p:cBhvr><p:cTn id="${id()}" dur="${ms(a.dur)}" fill="hold"/>${tgt(a.sp)}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>`;
      case 'grow': return `<p:animScale><p:cBhvr><p:cTn id="${id()}" dur="${ms(a.dur)}" fill="hold"/>${tgt(a.sp)}</p:cBhvr><p:by x="150000" y="150000"/></p:animScale>`;
      case 'pulse': return `<p:animScale><p:cBhvr><p:cTn id="${id()}" dur="${ms(a.dur / 2)}" autoRev="1" fill="hold"/>${tgt(a.sp)}</p:cBhvr><p:by x="110000" y="110000"/></p:animScale>`;
      case 'teeter': return `<p:animRot by="240000"><p:cBhvr><p:cTn id="${id()}" dur="${ms(a.dur / 4)}" autoRev="1" repeatCount="2000" fill="hold"/>${tgt(a.sp)}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>`;
      default: return '';
    }
    void out;
  }
  const NODE = { click: 'clickEffect', with: 'withEffect', after: 'afterEffect' };
  const built = new Set();
  const stepXml = steps.map((st, si) => {
    // ομάδες «μετά»: κάθε ομάδα έχει δικό της par με καθυστέρηση = χρόνος έναρξης
    const groups = []; for (const it of st.items) { const g = groups.at(-1); if (!g || it.a.start === 'after') groups.push({ t: it.t - (it.a.delay || 0), items: [it] }); else g.items.push(it); }
    const auto = st.auto ? `<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>` : '';
    const gx = groups.map((g) => `<p:par><p:cTn id="${id()}" fill="hold"><p:stCondLst><p:cond delay="${Math.round(g.t * 1000)}"/></p:stCondLst><p:childTnLst>${g.items.map(({ a }) => {
      const e = FX[a.fx]; const grp = hasText(a.sp) ? ' grpId="0"' : ''; if (hasText(a.sp)) built.add(a.sp);
      return `<p:par><p:cTn id="${id()}" presetID="${e.preset}" presetClass="${a.cls}" presetSubtype="${SUB[a.dir] || 0}" fill="hold"${grp} nodeType="${NODE[a.start] || 'clickEffect'}"><p:stCondLst><p:cond delay="${Math.round((a.delay || 0) * 1000)}"/></p:stCondLst><p:childTnLst>${bhv(a)}</p:childTnLst></p:cTn></p:par>`;
    }).join('')}</p:childTnLst></p:cTn></p:par>`).join('');
    void si;
    return `<p:par><p:cTn id="${id()}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>${auto}</p:stCondLst><p:childTnLst>${gx}</p:childTnLst></p:cTn></p:par>`;
  });
  const bld = built.size ? `<p:bldLst>${[...built].map((sp) => `<p:bldP spid="${spidOf(sp)}" grpId="0" animBg="1"/>`).join('')}</p:bldLst>` : '';
  return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${stepXml.join('')}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>${bld}</p:timing>`;
}

/* ---------- ανάγνωση p:timing ---------- */
const BY_PRESET = { entr: { 1: 'appear', 10: 'fade', 2: 'fly', 42: 'float', 16: 'split', 22: 'wipe', 21: 'wheel', 53: 'zoom', 23: 'zoom', 3: 'wipe', 47: 'float', 55: 'zoom' }, emph: { 26: 'pulse', 8: 'spin', 6: 'grow', 32: 'teeter' }, exit: { 1: 'disappear', 10: 'fadeOut', 2: 'flyOut', 22: 'wipeOut', 53: 'zoomOut', 23: 'zoomOut' } };
const FALLBACK = { entr: 'fade', emph: 'pulse', exit: 'fadeOut' };
const DIR_OF = { 1: 't', 2: 'r', 4: 'b', 8: 'l', 21: 'vert', 26: 'horz' };
/** Διαβάζει τις κινήσεις από το στοιχείο p:timing (κόμβοι του xml.js). spidMap: id του αρχείου → id σχήματος. */
export function readTiming(timing, spidMap, { kid, kids }) {
  if (!timing) return [];
  const out = []; let unknown = false;
  const walk = (el) => {
    if (!el || typeof el !== 'object') return;
    if (el.n === 'cTn' && el.a.presetClass) {
      const cls = el.a.presetClass; if (!['entr', 'emph', 'exit'].includes(cls)) { unknown = true; return; }
      let spid = null; let dur = 0;
      const scan = (x) => { if (!x || typeof x !== 'object') return; if (x.n === 'spTgt' && spid == null) spid = x.a.spid; if (x.n === 'cTn' && x !== el && x.a.dur && x.a.dur !== 'indefinite' && +x.a.dur > 1) dur = Math.max(dur, +x.a.dur * (x.a.autoRev === '1' ? 2 : 1)); for (const c of x.c || []) scan(c); };
      scan(el);
      const sp = spidMap.get(String(spid)); if (!sp) return;
      let fx = BY_PRESET[cls][+el.a.presetID]; if (!fx) { fx = FALLBACK[cls]; unknown = true; }
      const e = FX[fx]; const dir = e.dirs ? (DIR_OF[+el.a.presetSubtype] && e.dirs.includes(DIR_OF[+el.a.presetSubtype]) ? DIR_OF[+el.a.presetSubtype] : e.dirs[0]) : undefined;
      const node = el.a.nodeType; const start = node === 'withEffect' ? 'with' : node === 'afterEffect' ? 'after' : 'click';
      const delay = +(kid(kid(el, 'stCondLst'), 'cond')?.a.delay) || 0;
      out.push({ id: uid('an'), sp, cls, fx, dir, start, dur: Math.round(dur) / 1000, delay: delay / 1000 });
      return;
    }
    for (const c of el.c || []) walk(c);
  };
  walk(timing); void kids;
  return Object.assign(out, { unknown });
}
/** Νέα id στα σχήματα ενός αντιγράφου διαφάνειας· οι κινήσεις ακολουθούν τα σχήματά τους. */
export function reidShapes(sl) {
  const m = new Map(); for (const x of sl.shapes) { const n = uid('sh'); m.set(x.id, n); x.id = n; }
  if (sl.anims) sl.anims = sl.anims.filter((a) => m.has(a.sp)).map((a) => ({ ...a, id: uid('an'), sp: m.get(a.sp) }));
  return sl;
}
