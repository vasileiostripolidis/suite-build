// Παράγει το docs/FUNCTIONS.md από τις πραγματικές καταχωρίσεις του πυρήνα και τα αρχεία δοκιμών.
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { Workbook } from '../src/engine/workbook.js';

const wb = new Workbook();
const defs = new Map(); for (const [n, d] of wb.functions) { if (!defs.has(d)) defs.set(d, []); defs.get(d).push(n); }
const tests = readdirSync('tests/engine').filter((f) => f.endsWith('.test.mjs')).map((f) => readFileSync('tests/engine/' + f, 'utf8')).join('\n');
const tested = (n) => new RegExp(`(^|[^A-Z0-9._])${n.replace(/\./g, '\\.')}\\(`).test(tests);
const CAT = { math: 'Μαθηματικά και τριγωνομετρία', stats: 'Στατιστικά', logical: 'Λογικές', text: 'Κείμενο', date: 'Ημερομηνία και ώρα', lookup: 'Αναζήτηση και αναφορά', info: 'Πληροφορίες', database: 'Βάση δεδομένων', financial: 'Οικονομικές', engineering: 'Μηχανικές' };
const by = {}; for (const [d, names] of defs) (by[d.cat || 'other'] ||= []).push({ main: d.name, aliases: names.filter((x) => x !== d.name), volatile: d.volatile });
const NOT = ['FORECAST.ETS', 'FORECAST.ETS.CONFINT', 'FORECAST.ETS.SEASONALITY', 'FORECAST.ETS.STAT', 'GETPIVOTDATA', 'GROUPBY', 'PIVOTBY', 'PERCENTOF', 'CUBEKPIMEMBER', 'CUBEMEMBER', 'CUBEMEMBERPROPERTY', 'CUBERANKEDMEMBER', 'CUBESET', 'CUBESETCOUNT', 'CUBEVALUE', 'WEBSERVICE', 'FILTERXML', 'STOCKHISTORY', 'IMAGE', 'TRANSLATE', 'DETECTLANGUAGE', 'RTD', 'CALL', 'REGISTER.ID', 'EUROCONVERT', 'BAHTTEXT', 'PHONETIC', 'SQL.REQUEST', 'FIELDVALUE', 'PY', 'COPILOT'];
let total = 0; let nt = 0; let out = '';
for (const [c, title] of Object.entries(CAT)) {
  const list = (by[c] || []).sort((a, b) => a.main.localeCompare(b.main)); if (!list.length) continue;
  out += `\n## ${title} (${list.length})\n\n| Συνάρτηση | Κατάσταση | Σημειώσεις |\n|---|---|---|\n`;
  for (const f of list) { total++; const t = tested(f.main) || f.aliases.some(tested); if (t) nt++; out += `| \`${f.main}\` | ${t ? '✅ Υλοποιημένη και δοκιμασμένη' : '🟡 Υλοποιημένη (μόνο δοκιμή ευρωστίας)'} | ${[f.aliases.length ? 'Επίσης: ' + f.aliases.map((a) => '`' + a + '`').join(', ') : '', f.volatile ? 'volatile' : ''].filter(Boolean).join(' · ')} |\n`; }
}
const head = `# Συναρτήσεις του XLS\n\n> Το αρχείο παράγεται αυτόματα από τον κώδικα (\`node scripts/gen-function-list.mjs\`). Δεν γράφεται με το χέρι.\n\n- **${total}** συναρτήσεις (${wb.functions.size} ονόματα μαζί με τα ονόματα συμβατότητας του Excel).\n- **${nt}** έχουν δικές τους δοκιμές με τιμές αναφοράς (τεκμηρίωση Microsoft ή ανεξάρτητος υπολογισμός με SciPy/NumPy).\n- **Όλες** περνούν από τη δοκιμή ευρωστίας: κλήση με αριθμούς, κείμενο, περιοχές, πίνακες και σφάλματα, χωρίς εσωτερικό σφάλμα.\n\n✅ = υλοποιημένη και δοκιμασμένη · 🟡 = υλοποιημένη, χωρίς δοκιμή τιμών · ❌ = δεν υλοποιείται\n`;
const tail = `\n## Δεν υλοποιούνται (${NOT.length})\n\n| Συνάρτηση | Λόγος |\n|---|---|\n` + NOT.map((n) => `| \`${n}\` | ${/^CUBE|WEBSERVICE|STOCKHISTORY|IMAGE|TRANSLATE|DETECTLANGUAGE|RTD|CALL|REGISTER|SQL|FIELDVALUE|PY|COPILOT/.test(n) ? 'Απαιτεί διαδίκτυο, εξωτερικό διακομιστή ή εκτέλεση κώδικα· αντίθετο με το «offline και ασφαλές».' : n === 'GETPIVOTDATA' || n === 'GROUPBY' || n === 'PIVOTBY' || n === 'PERCENTOF' ? 'Προγραμματίζεται με τους συγκεντρωτικούς πίνακες (Φάση 7).' : /^FORECAST\.ETS/.test(n) ? 'Αλγόριθμος AAA ETS· προγραμματίζεται αργότερα.' : 'Χαμηλή προτεραιότητα.'} |`).join('\n') + '\n\nΣε αρχείο που περιέχει τέτοια συνάρτηση, ο τύπος διατηρείται αυτούσιος και το κελί δείχνει `#NAME?`.\n';
writeFileSync('docs/FUNCTIONS.md', head + out + tail);
console.log(`${total} συναρτήσεις, ${nt} με δοκιμές τιμών`);
