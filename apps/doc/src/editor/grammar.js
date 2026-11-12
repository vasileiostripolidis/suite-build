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
    // τονισμός σε λέξεις που δεν τονίζονται (συχνό λάθος)
    const NO_ACC = { 'ποιό': 'ποιο', 'ποιά': 'ποια', 'ποιός': 'ποιος', 'ποιοί': 'ποιοι', 'ποιές': 'ποιες', 'ποιού': 'ποιου', 'ποιάς': 'ποιας', 'μιά': 'μια', 'μιάς': 'μιας', 'γειά': 'γεια', 'πιό': 'πιο', 'πιά': 'πια', 'δυό': 'δυο', 'ναί': 'ναι', 'μιαν': null, 'τέτοιά': 'τέτοια' };
    for (const m of text.matchAll(/(?<![\p{L}])([\p{L}]{2,6})(?![\p{L}])/gu)) { const w = m[1]; const k = w.toLowerCase(); const r = NO_ACC[k]; if (r) add(m.index, w.length, 'Η λέξη γράφεται χωρίς τόνο (μονοσύλλαβη).', [w[0] === w[0].toUpperCase() ? r[0].toUpperCase() + r.slice(1) : r]); }
    // θηλυκά σε -ος: συμφωνία άρθρου
    const FEM = 'μέθοδ|είσοδ|έξοδ|περίοδ|οδ|διάλεκτ|παράγραφ|ψήφ|διάμετρ|πρόοδ|άμμ|λεωφόρ|χερσόνησ|νόσ|σύνοδ|κάθοδ|άνοδ|διέξοδ|έφοδ|μεθόδ|εισόδ|εξόδ|περιόδ|παραγράφ|προόδ|συνόδ|καθόδ|ανόδ|διεξόδ|λεωφόρ';
    const ART = { 'ο': 'η', 'ένας': 'μία', 'του': 'της', 'τον': 'τη', 'στον': 'στη', 'στου': 'στης', 'ενός': 'μιας', 'αυτός': 'αυτή', 'αυτού': 'αυτής', 'αυτόν': 'αυτή', 'αυτό': null };
    for (const m of text.matchAll(new RegExp(`(?<![\\p{L}])(ο|ένας|του|τον|στον|στου|ενός|αυτός|αυτού|αυτόν)\\s+(?:νέ(?:ος|ου|ο)\\s+|καινούργι(?:ος|ου|ο)\\s+)?((?:${FEM})(?:ος|ου|ο))(?![\\p{L}])`, 'giu'))) {
      const a = m[1]; const r = ART[a.toLowerCase()]; if (!r) continue; const fix = (a[0] === a[0].toUpperCase() ? r[0].toUpperCase() + r.slice(1) : r);
      add(m.index, a.length, `Η λέξη «${m[2]}» είναι θηλυκού γένους (η ${m[2].replace(/(ου|ο)$/, 'ος').replace(/^(μεθόδ|εισόδ|εξόδ|περιόδ|παραγράφ|προόδ|συνόδ|καθόδ|ανόδ|διεξόδ)/i, (x) => ({ μεθόδ: 'μέθοδ', εισόδ: 'είσοδ', εξόδ: 'έξοδ', περιόδ: 'περίοδ', παραγράφ: 'παράγραφ', προόδ: 'πρόοδ', συνόδ: 'σύνοδ', καθόδ: 'κάθοδ', ανόδ: 'άνοδ', διεξόδ: 'διέξοδ' })[x.toLowerCase()] || x)}).`, [fix]);
    }
    // συμφωνία προσωπικής αντωνυμίας και ρήματος (είμαι, έχω, μπορώ, θέλω, κάνω)
    const VERB = { 'είμαι': ['είμαι', 'είσαι', 'είναι', 'είμαστε', 'είστε', 'είναι'], 'έχω': ['έχω', 'έχεις', 'έχει', 'έχουμε', 'έχετε', 'έχουν'], 'μπορώ': ['μπορώ', 'μπορείς', 'μπορεί', 'μπορούμε', 'μπορείτε', 'μπορούν'], 'θέλω': ['θέλω', 'θέλεις', 'θέλει', 'θέλουμε', 'θέλετε', 'θέλουν'], 'κάνω': ['κάνω', 'κάνεις', 'κάνει', 'κάνουμε', 'κάνετε', 'κάνουν'], 'ξέρω': ['ξέρω', 'ξέρεις', 'ξέρει', 'ξέρουμε', 'ξέρετε', 'ξέρουν'] };
    const PRON = { 'εγώ': 0, 'εσύ': 1, 'εμείς': 3, 'εσείς': 4 };
    const forms = new Map(); for (const v of Object.values(VERB)) v.forEach((f, i) => { if (!forms.has(f)) forms.set(f, { v, i }); });
    for (const m of text.matchAll(/(?<![\p{L}])(εγώ|εσύ|εμείς|εσείς)\s+(?:(?:δεν|θα|δε|πάντα|ήδη|πια|μόνο)\s+)?([\p{L}]+)(?![\p{L}])/giu)) {
      const pi = PRON[m[1].toLowerCase()]; const f = forms.get(m[2].toLowerCase()); if (!f) continue;
      if (f.i === pi || (pi === 4 && f.i === 4)) continue; if (f.v[0] === 'είμαι' && pi === 4 && m[2].toLowerCase() === 'είσαστε') continue;
      const want = f.v[pi]; const at = m.index + m[0].length - m[2].length; add(at, m[2].length, `Το ρήμα πρέπει να συμφωνεί με το «${m[1]}».`, [want]);
    }
    // να + δεν, θα + μην
    for (const m of text.matchAll(/(?<![\p{L}])(να)\s+(δεν|δε)(?![\p{L}])/giu)) add(m.index, m[0].length, 'Με το «να» η άρνηση είναι «μην».', [m[1] + ' μην']);
    for (const m of text.matchAll(/(?<![\p{L}])(θα)\s+(μην|μη)(?![\p{L}])/giu)) add(m.index, m[0].length, 'Με το «θα» η άρνηση είναι «δεν θα».', [(m[1][0] === 'Θ' ? 'Δεν' : 'δεν') + ' θα']);
    // πλεονασμοί
    const PLEO = [['πιο καλύτερ', 'καλύτερ'], ['πιο χειρότερ', 'χειρότερ'], ['πιο ανώτερ', 'ανώτερ'], ['πιο κατώτερ', 'κατώτερ'], ['πιο μεγαλύτερ', 'μεγαλύτερ'], ['πιο μικρότερ', 'μικρότερ'], ['ανεβαίνω πάνω', 'ανεβαίνω'], ['ανέβηκε πάνω', 'ανέβηκε'], ['κατεβαίνω κάτω', 'κατεβαίνω'], ['κατέβηκε κάτω', 'κατέβηκε'], ['βγαίνω έξω', 'βγαίνω'], ['βγήκε έξω', 'βγήκε'], ['μπαίνω μέσα', 'μπαίνω'], ['μπήκε μέσα', 'μπήκε'], ['επαναλαμβάνω ξανά', 'επαναλαμβάνω'], ['επανέλαβε ξανά', 'επανέλαβε'], ['ξαναγυρίζω πίσω', 'γυρίζω πίσω'], ['προοπτικές για το μέλλον', 'προοπτικές'], ['δύο δίδυμα', 'δίδυμα'], ['πρωτοεμφανίστηκε για πρώτη φορά', 'εμφανίστηκε για πρώτη φορά'], ['αρκετά επαρκ', 'επαρκ'], ['άμεσα και αμέσως', 'αμέσως']];
    for (const [a, b] of PLEO) for (const m of text.matchAll(new RegExp(`(?<![\\p{L}])${a}([\\p{L}]*)`, 'giu'))) { let r = b + m[1]; if (m[0][0] !== m[0][0].toLowerCase()) r = r[0].toUpperCase() + r.slice(1); add(m.index, m[0].length, 'Πλεονασμός: η λέξη ήδη περιέχει τη σημασία.', [r]); }
    // κοινά ορθογραφικά-συντακτικά
    const MORE = [['παρόλα αυτά', 'παρ\' όλα αυτά'], ['παρ\' όλο που', 'παρόλο που'], ['καθ\' όλη τη διάρκεια', 'καθ\' όλη τη διάρκεια'], ['σε σχέση με το', null], ['ούτως ή άλλως', null], ['εν τέλει', 'εντέλει'], ['εν συνεχεία', 'εν συνεχεία'], ['εκ των προτέρων', null], ['μέχρι και', null], ['κάθε μέρα', null], ['εκ νέου', null], ['απ\' ότι', 'απ\' ό,τι'], ['από ότι', 'από ό,τι'], ['ότι και να', 'ό,τι και να'], ['ότι θέλεις', 'ό,τι θέλεις'], ['ότι χρειαστείς', 'ό,τι χρειαστείς'], ['ότι θέλω', 'ό,τι θέλω'], ['ο,τι', 'ό,τι'], ['ο, τι', 'ό,τι']];
    for (const [a, b] of MORE) { if (!b || a === b) continue; for (const m of text.matchAll(new RegExp(`(?<![\\p{L}])${a.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![\\p{L}])`, 'giu'))) add(m.index, m[0].length, `Σωστή γραφή: «${b}».`, [m[0][0] === m[0][0].toUpperCase() && b[0] !== b[0].toUpperCase() ? b[0].toUpperCase() + b.slice(1) : b]); }
    // υποτακτική/μέλλοντας σε -ει (όχι -η): «να έρθη» → «να έρθει»
    for (const m of text.matchAll(/(?<![\p{L}])(να|θα|ας)\s+(?:(?:μην?|δεν|το|τα|τον|την|τη|τους|τις|του|της|μου|σου|μας|σας)\s+)*([\p{L}]{2,}(?:σ|ξ|ψ|θ|χτ|φτ|στ|ρθ|γ|λ|ν|β|π|τ|κ|ρ))(η|ής)(?![\p{L}])/giu)) {
      const w = m[2] + m[3]; if (w.length < 4) continue; const at = m.index + m[0].length - w.length;
      add(at, w.length, 'Το ρήμα (3ο πρόσωπο) γράφεται με -ει.', [m[2] + (m[3] === 'ής' ? 'είς' : 'ει')]);
    }
    // διπλό άρθρο/πρόθεση: «στο το», «από από»
    for (const m of text.matchAll(/(?<![\p{L}])(στο|στη|στην|στον|στα|στις|στους)\s+(το|τη|την|τον|τα|τις|τους)(?![\p{L}])/giu)) add(m.index, m[0].length, 'Διπλό άρθρο: το «σ-» περιέχει ήδη το άρθρο.', [m[1]]);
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
      [/(?<![\p{L}])to (much|many)(?![\p{L}])/giu, (m) => ['too ' + m[1]], 'Use “too” (excessively).'],
      [/(?<![\p{L}])(their|there) (is|are|was|were)(?![\p{L}])/giu, (m) => (m[1].toLowerCase() === 'their' ? [(m[1][0] === 'T' ? 'There ' : 'there ') + m[2]] : []), 'Did you mean “there”?'],
      [/(?<![\p{L}])between you and I(?![\p{L}])/giu, () => ['between you and me'], 'Use “me” after a preposition.'],
      [/(?<![\p{L}])(don't|doesn't|didn't|can't|won't) (have|got|need|want|see|know) (no|nothing|nobody|none)(?![\p{L}])/giu, (m) => [m[1] + ' ' + m[2] + ' ' + { no: 'any', nothing: 'anything', nobody: 'anybody', none: 'any' }[m[3].toLowerCase()]], 'Double negative.'],
      [/(?<![\p{L}])could care less(?![\p{L}])/giu, () => ["couldn't care less"], 'The idiom is “couldn’t care less”.'],
      [/(?<![\p{L}])(who's) (car|house|book|idea|turn|job|fault|name|phone)(?![\p{L}])/giu, (m) => ['whose ' + m[2]], 'Possessive is “whose”.'],
      [/(?<![\p{L}])(each|every) (\w+) (are|have|were)(?![\p{L}])/giu, (m) => [`${m[1]} ${m[2]} ${{ are: 'is', have: 'has', were: 'was' }[m[3].toLowerCase()]}`], '“Each/every” takes a singular verb.'],
      [/(?<![\p{L}])(a|an) (\w+s) (is|was)(?![\p{L}])/giu, null, ''],
      [/(?<![\p{L}])(very unique|most unique)(?![\p{L}])/giu, () => ['unique'], '“Unique” is absolute.'],
      [/(?<![\p{L}])(supposably)(?![\p{L}])/giu, () => ['supposedly'], 'Nonstandard word.'],
      [/(?<![\p{L}])(loose) (weight|the game|my|your|his|her|our|their)(?![\p{L}])/giu, (m) => ['lose ' + m[2]], 'Did you mean “lose”?'],
      [/(?<![\p{L}])(affect)s? on(?![\p{L}])/giu, () => ['effect on'], 'The noun is “effect”.'],
      [/(?<![\p{L}])(an|the) affect(?![\p{L}])/giu, (m) => [m[1] + ' effect'], 'The noun is “effect”.'],
      [/(?<![\p{L}])(i\.e|e\.g)(?=\s)/giu, (m) => [m[1] + '.,'], 'Usually followed by a period and comma.'],
      [/(?<![\p{L}])(suppose|use) to (be|have|do|go|get|make|know|say|see|think|work|live|play)(?![\p{L}])/giu, (m) => (/^(did|didn't|does|doesn't)$/i.test(text.slice(0, m.index).trim().split(/\s+/).pop() || '') ? [] : [m[1] + 'd to ' + m[2]]), 'Use “supposed to / used to”.'],
      [/(?<![\p{L}])everyday(?=\s*[.,;!?]|$)/giu, () => ['every day'], '“Every day” (adverb) is two words.'],
      [/(?<![\p{L}])(should|could|would|must) of(?![\p{L}])/giu, (m) => [m[1] + ' have'], 'Use “have” after modal verbs.'],
      [/(?<![\p{L}])(more|less) (?:then)(?![\p{L}])/giu, (m) => [m[1] + ' than'], 'Use “than” for comparisons.'],
      [/(?<![\p{L}])(we|they|you) was(?![\p{L}])/giu, (m) => [m[1] + ' were'], 'Subject–verb agreement.'],
      [/(?<![\p{L}])(this|that) (\w+s) (is|are)(?![\p{L}])/giu, null, ''],
      [/(?<![\p{L}])(these|those) (\w+[^s\W]) (are|were)(?![\p{L}])/giu, null, ''],
      [/(?<![\p{L}])(a) (\w+) (of) (the) (\w+) (are)(?![\p{L}])/giu, null, ''],
      [/(?<![\p{L}])(were) (\w+ing)(?![\p{L}])/gu, null, ''],
      [/(?<![\p{L}])(its)'(?![\p{L}])/giu, () => ['its'], '“Its” has no apostrophe.'],
      [/(?<![\p{L}])(alright)(?![\p{L}])/giu, () => ['all right'], '“All right” is standard in formal writing.'],
      [/(?<![\p{L}])(irregardless)(?![\p{L}])/giu, () => ['regardless'], 'Nonstandard word.'],
      [/(?<![\p{L}])(should|could|would|will|can|must) (went|gone|ate|did|was|saw)(?![\p{L}])/giu, (m) => [m[1] + ' ' + { went: 'go', gone: 'go', ate: 'eat', did: 'do', was: 'be', saw: 'see' }[m[2].toLowerCase()]], 'Use the base form after a modal verb.'],
    ];
    for (const [re, fix, msg] of RULES) { if (!fix) continue; for (const m of text.matchAll(re)) { const r = fix(m); if (r.length) add(m.index, m[0].length, msg, r); } }
  }
  // επικαλύψεις: κρατάμε το πρώτο
  out.sort((a, b) => a.i - b.i || b.len - a.len); const res = []; let end = -1; for (const x of out) { if (x.i >= end) { res.push(x); end = x.i + x.len; } }
  return res;
}

function build(doc, opts) {
  if (!opts.enabled()) return DecorationSet.empty;
  const decos = []; const ignored = opts.ignored(); const off = opts.off?.() || new Set();
  doc.descendants((n, pos) => {
    if (n.type.name === 'codeBlock') return false;
    if (!n.isTextblock) return true;
    // κείμενο της παραγράφου με αντιστοίχιση θέσεων
    let text = ''; const map = [];
    n.forEach((c, o) => { if (c.isText) { if (c.marks.some((m) => m.type.name === 'code' || m.type.name === 'link')) { for (let k = 0; k < c.text.length; k++) { map.push(pos + 1 + o + k); text += '\u0000'; } return; } for (let k = 0; k < c.text.length; k++) { map.push(pos + 1 + o + k); text += c.text[k]; } } else { map.push(pos + 1 + o); text += ' '; } });
    if (text.trim().length < 2) return false;
    const lang = n.attrs?.lang || null;
    for (const x of check(text, lang)) {
      const frag = text.slice(x.i, x.i + x.len); if (frag.includes('\u0000') || ignored.has(frag + '|' + x.msg) || (off.size && off.has(opts.ruleKey(x.msg)))) continue;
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
