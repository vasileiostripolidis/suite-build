// Γραμματικός έλεγχος κατά την πληκτρολόγηση (τοπικά, χωρίς υπηρεσία): κανόνες για ελληνικά και αγγλικά,
// μπλε διπλή υπογράμμιση όπως στο Word, προτάσεις διόρθωσης και «Παράβλεψη».
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

export const grammarKey = new PluginKey('grammar');
const V = 'αεηιουωάέήίόύώϊϋΐΰΑΕΗΙΟΥΩΆΈΉΊΌΎΏ';
const KEEP_N = new RegExp(`^(?:[${V}]|κ|π|τ|ξ|ψ|μπ|ντ|γκ|τσ|τζ)`, 'i');
const GREEK = /[Ͱ-Ͽἀ-῿]/;
// μονοσύλλαβα που δεν τονίζονται (εκτός από ή, πού, πώς)
const MONO_ACC = { 'τό': 'το', 'τά': 'τα', 'τή': 'τη', 'τήν': 'την', 'τόν': 'τον', 'τής': 'της', 'τού': 'του', 'τών': 'των', 'μέ': 'με', 'σέ': 'σε', 'νά': 'να', 'θά': 'θα', 'δέν': 'δεν', 'μήν': 'μην', 'γιά': 'για', 'καί': 'και', 'μού': 'μου', 'σού': 'σου', 'μάς': 'μας', 'σάς': 'σας', 'τούς': 'τους', 'τίς': 'τις', 'φώς': 'φως', 'πιά': 'πια', 'ναί': 'ναι', 'όχι': null, 'έτσι': null };
const EN_AN_EXC = /^(?:hour|honest|honor|honour|heir|herb)/i; const EN_A_EXC = /^(?:uni|use|usu|uti|eu|one|once|ur[aeiou])/i;

/** Επιστρέφει τα θέματα ενός κειμένου: [{ i, len, msg, rep: [..] }] */
export function check(text, lang) {
  const out = []; const add = (i, len, msg, rep = []) => out.push({ i, len, msg, rep: rep.filter((x) => x != null) });
  const greek = lang ? lang.startsWith('el') : GREEK.test(text);
  // κοινοί κανόνες: στίξη
  const T = (el, en) => (greek ? el : en);
  for (const m of text.matchAll(/(\S) +([,.;:!?·])(?!\d)/g)) add(m.index + 1, m[0].length - 1, T('Κενό πριν από σημείο στίξης.', 'Remove the space before the punctuation mark.'), [m[2]]);
  for (const m of text.matchAll(/([,;])(?=[\p{L}])/gu)) if (!/ό$/i.test(text.slice(0, m.index))) add(m.index, 1, T('Λείπει κενό μετά από σημείο στίξης.', 'Add a space after the punctuation mark.'), [m[1] + ' ']);
  for (const m of text.matchAll(/([\p{L}]{2,})\.(?=[\p{Lu}][\p{Ll}])/gu)) add(m.index + m[1].length, 1, T('Λείπει κενό μετά την τελεία.', 'Add a space after the period.'), ['. ']);
  for (const m of text.matchAll(/([\u0370-\u03ff\u1f00-\u1fff]{2,})\.(?=[\u0370-\u03ff\u1f00-\u1fff]{2,})/gu)) add(m.index + m[1].length, 1, 'Λείπει κενό μετά την τελεία.', ['. ']);
  for (const m of text.matchAll(/(,,|;;|::)/g)) add(m.index, 2, T('Διπλό σημείο στίξης.', 'Repeated punctuation.'), [m[0][0]]);
  for (const m of text.matchAll(/(?<=\S) {2,}(?=\S)/g)) add(m.index, m[0].length, T('Διπλό κενό ανάμεσα σε λέξεις.', 'Extra space between words.'), [' ']);
  for (const m of text.matchAll(greek ? /(?:^|[.!;]\s+)([\p{Ll}])/gu : /(?:^|[.!?]\s+)([\p{Ll}])/gu)) { const i = m.index + m[0].length - 1; const before = text.slice(0, m.index + 1); if (/^\s*[a-zα-ω]\)/.test(text.slice(i)) || /(?:^|[\s(])(?:\p{L}{1,4}\.)+$/u.test(before) || /\d\.$/.test(before) || /…$/.test(before)) continue; add(i, 1, greek ? 'Η πρόταση πρέπει να αρχίζει με κεφαλαίο γράμμα.' : 'Start the sentence with a capital letter.', [m[1].toLocaleUpperCase(greek ? 'el' : 'en')]); }
  if (greek) {
    // τελικό -ν
    for (const m of text.matchAll(/(?<![\p{L}])(τη|στη|δε|μη|την|στην|δεν|μην)\s+([\p{L}]+)/giu)) {
      const w = m[1]; const next = m[2]; const lw = w.toLowerCase(); const keep = KEEP_N.test(next);
      const hasN = lw.endsWith('ν');
      if (/^(δεν|δε|μην|μη)$/.test(lw) && !GREEK.test(next)) continue;
      if (hasN && !keep && ['την', 'στην'].includes(lw)) add(m.index, w.length, `Το τελικό -ν παραλείπεται πριν από «${next[0]}».`, [w.slice(0, -1)]);
      if (!hasN && keep && ['τη', 'στη', 'δε', 'μη'].includes(lw)) add(m.index, w.length, `Το τελικό -ν διατηρείται πριν από φωνήεν ή κ, π, τ, ξ, ψ, μπ, ντ, γκ, τσ, τζ.`, [w + 'ν']);
    }
    // τονισμένα μονοσύλλαβα
    for (const m of text.matchAll(/(?<![\p{L}])([\p{L}]{1,5})(?![\p{L}])/gu)) { const w = m[1]; const k = w.toLowerCase(); if (MONO_ACC[k]) add(m.index, w.length, 'Τα μονοσύλλαβα δεν τονίζονται.', [w[0] === w[0].toUpperCase() ? MONO_ACC[k][0].toUpperCase() + MONO_ACC[k].slice(1) : MONO_ACC[k]]); }
    // ερωτηματικό
    for (const m of text.matchAll(/([Ͱ-Ͽἀ-῿]+)\s*\?/gu)) add(m.index + m[0].length - 1, 1, 'Στα ελληνικά το ερωτηματικό γράφεται «;».', [';']);
    // θα να / να θα
    for (const m of text.matchAll(/(?<![\p{L}])(θα να|να θα)(?![\p{L}])/giu)) add(m.index, m[0].length, 'Λανθασμένη σύνταξη: «θα» και «να» δεν συνδυάζονται έτσι.', ['θα', 'να']);
    // συχνά λάθη
    const COMMON = [['εξ αιτίας', 'εξαιτίας'], ['εξ\'αιτίας', 'εξαιτίας'], ['καταρχήν', 'κατ\' αρχήν'], ['οτιδήποτε άλλο', null], ['επί πλέον', 'επιπλέον'], ['εν τάξει', 'εντάξει'], ['επ\' ευκαιρία', 'επ\' ευκαιρία'], ['κάθε ένας', 'καθένας'], ['κάθε μία', 'καθεμία'], ['ως προς το', null], ['διότι γιατί', 'διότι'], ['πιο καλύτερος', 'καλύτερος'], ['πιο καλύτερη', 'καλύτερη'], ['πιο καλύτερο', 'καλύτερο'], ['πιο χειρότερος', 'χειρότερος'], ['πιο χειρότερη', 'χειρότερη'], ['πιο χειρότερο', 'χειρότερο'], ['ξανά-', null]];
    for (const [a, b] of COMMON) { if (!b || a === b) continue; for (const m of text.matchAll(new RegExp(`(?<![\\p{L}])${a.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![\\p{L}])`, 'giu'))) add(m.index, m[0].length, `Προτιμάται «${b}».`, [b]); }
  } else {
    // a / an
    for (const m of text.matchAll(/(?<![\p{L}])(a|an|A|An)\s+([A-Za-z][\w'-]*)/gu)) {
      const art = m[1]; const w = m[2]; const vowel = /^[aeiou]/i.test(w); const anSound = (vowel && !EN_A_EXC.test(w)) || EN_AN_EXC.test(w) || /^[AEFHILMNORSX]$/.test(w) || /^[AEFHILMNORSX][A-Z]+$/.test(w);
      if (/^a$/i.test(art) && anSound) add(m.index, art.length, `Use “${art === 'A' ? 'An' : 'an'}” before a vowel sound.`, [art === 'A' ? 'An' : 'an']);
      if (/^an$/i.test(art) && !anSound) add(m.index, art.length, `Use “${art === 'An' ? 'A' : 'a'}” before a consonant sound.`, [art === 'An' ? 'A' : 'a']);
    }
    const RULES = [
      [/(?<![\p{L}])(could|would|should|must|might) of(?![\p{L}])/giu, (m) => [m[1] + ' have'], 'Use “have” after modal verbs.'],
      [/(?<![\p{L}.])i(?![\p{L}'.])/gu, () => ['I'], 'The pronoun “I” is always capitalized.'],
      [/(?<![\p{L}])alot(?![\p{L}])/giu, () => ['a lot'], '“a lot” is two words.'],
      [/(?<![\p{L}])(more|less|better|worse|rather|other|greater|smaller|higher|lower|bigger|larger) then(?![\p{L}])/giu, (m) => [m[1] + ' than'], 'Use “than” for comparisons.'],
      [/(?<![\p{L}])it's own(?![\p{L}])/giu, () => ['its own'], 'Possessive “its” has no apostrophe.'],
      [/(?<![\p{L}])its (a|an|the|not|very|been|going|time|true|important|possible|clear|hard|easy)(?![\p{L}])/giu, (m) => ["it's " + m[1]], 'Did you mean “it’s” (it is)?'],
      [/(?<![\p{L}])your (welcome|right|wrong|going|not|being)(?![\p{L}])/giu, (m) => ["you're " + m[1]], 'Did you mean “you’re” (you are)?'],
      [/(?<![\p{L}])(I) (is|are|has)(?![\p{L}])/gu, (m) => [m[1] + (m[2] === 'has' ? ' have' : ' am')], 'Subject–verb agreement.'],
      [/(?<![\p{L}])(he|she|it) (are|have|do|were)(?![\p{L}])/giu, (m) => [m[1] + ' ' + { are: 'is', have: 'has', do: 'does', were: 'was' }[m[2].toLowerCase()]], 'Subject–verb agreement.'],
      [/(?<![\p{L}])(he|she|it) don't(?![\p{L}])/giu, (m) => [m[1] + " doesn't"], 'Subject–verb agreement.'],
      [/(?<![\p{L}])(they|we|you) (is|was|has|does)(?![\p{L}])/giu, (m) => [m[1] + ' ' + { is: 'are', was: 'were', has: 'have', does: 'do' }[m[2].toLowerCase()]], 'Subject–verb agreement.'],
      [/(?<![\p{L}])(there|their|they're) (is|are) (is|are)(?![\p{L}])/giu, null, 'Repeated verb.'],
      [/(?<![\p{L}])(less) (people|items|things|books|cars|students|errors|mistakes)(?![\p{L}])/giu, (m) => ['fewer ' + m[2]], 'Use “fewer” with countable nouns.'],
      [/(?<![\p{L}])(irregardless)(?![\p{L}])/giu, () => ['regardless'], 'Nonstandard word.'],
      [/(?<![\p{L}])(should|could|would|will|can|must) (went|gone|ate|did|was|saw)(?![\p{L}])/giu, (m) => [m[1] + ' ' + { went: 'go', gone: 'go', ate: 'eat', did: 'do', was: 'be', saw: 'see' }[m[2].toLowerCase()]], 'Use the base form after a modal verb.'],
    ];
    for (const [re, fix, msg] of RULES) { if (!fix) continue; for (const m of text.matchAll(re)) add(m.index, m[0].length, msg, fix(m)); }
  }
  // επικαλύψεις: κρατάμε το πρώτο
  out.sort((a, b) => a.i - b.i || b.len - a.len); const res = []; let end = -1; for (const x of out) { if (x.i >= end) { res.push(x); end = x.i + x.len; } }
  return res;
}

function build(doc, opts) {
  if (!opts.enabled()) return DecorationSet.empty;
  const decos = []; const ignored = opts.ignored();
  doc.descendants((n, pos) => {
    if (n.type.name === 'codeBlock') return false;
    if (!n.isTextblock) return true;
    // κείμενο της παραγράφου με αντιστοίχιση θέσεων
    let text = ''; const map = [];
    n.forEach((c, o) => { if (c.isText) { if (c.marks.some((m) => m.type.name === 'code' || m.type.name === 'link')) { for (let k = 0; k < c.text.length; k++) { map.push(pos + 1 + o + k); text += '\u0000'; } return; } for (let k = 0; k < c.text.length; k++) { map.push(pos + 1 + o + k); text += c.text[k]; } } else { map.push(pos + 1 + o); text += ' '; } });
    if (text.trim().length < 2) return false;
    const lang = n.attrs?.lang || null;
    for (const x of check(text, lang)) {
      const frag = text.slice(x.i, x.i + x.len); if (frag.includes('\u0000') || ignored.has(frag + '|' + x.msg)) continue;
      const from = map[x.i]; const to = (map[x.i + x.len - 1] ?? from) + 1;
      decos.push(Decoration.inline(from, to, { class: 'gram-err', 'data-gmsg': x.msg, 'data-grep': JSON.stringify(x.rep), 'data-gfrag': frag }));
    }
    return false;
  });
  return DecorationSet.create(doc, decos);
}
export function grammarPlugin(opts) {
  let timer = null;
  return new Plugin({
    key: grammarKey,
    state: {
      init: (_, st) => build(st.doc, opts),
      apply: (tr, old, _o, st) => { if (tr.getMeta(grammarKey) === 'rebuild') return build(st.doc, opts); return old.map(tr.mapping, tr.doc); },
    },
    props: { decorations: (st) => grammarKey.getState(st) },
    view: () => ({ update: (view, prev) => { if (prev.doc !== view.state.doc) { clearTimeout(timer); timer = setTimeout(() => view.dispatch(view.state.tr.setMeta(grammarKey, 'rebuild').setMeta('addToHistory', false).setMeta('preventTrack', true)), 600); } } }),
  });
}
