// Κοινό για όλες τις εφαρμογές: συλλέγει τα εικονίδια Lucide που χρησιμοποιούνται και δημιουργεί το αρχείο εικονιδίων (μόνο όσα χρειάζονται).
// Χρήση (από τον φάκελο της εφαρμογής): node ../../shared/scripts/gen-icons.mjs <αρχείο εξόδου> [επιπλέον,ονόματα]
import fs from 'node:fs';
import path from 'node:path';
const walk = (d) => fs.readdirSync(d, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? walk(path.join(d, e.name)) : e.name.endsWith('.js') && e.name !== 'icons.js' ? [path.join(d, e.name)] : []));
const OUT = process.argv[2] || 'src/ui/icons.js';
const names = new Set(['sun', 'moon', ...(process.argv[3] || '').split(',').filter(Boolean)]);
for (const f of ['index.html', ...walk('src')]) {
  const s = fs.readFileSync(f, 'utf8');
  for (const m of s.matchAll(/data-lucide="([a-z0-9-]+)"/g)) names.add(m[1]);
  for (const m of s.matchAll(/ico\('([a-z0-9-]+)'\)/g)) names.add(m[1]);
  for (const m of s.matchAll(/icon: '([a-z0-9-]+)'/g)) names.add(m[1]);
  for (const m of s.matchAll(/sub\('[^']*', '([a-z0-9-]+)'/g)) names.add(m[1]);
}
const pas = (n) => n.split('-').map((p) => p[0].toUpperCase() + p.slice(1)).join('');
// χάρτης «Όνομα → αρχείο» από το lucide, ώστε να εισάγεται μόνο το αρχείο κάθε εικονιδίου
const idx = fs.readFileSync('node_modules/lucide/dist/esm/lucide.mjs', 'utf8'); const fileOf = new Map();
for (const m of idx.matchAll(/export \{ ([^}]+) \} from '\.\/icons\/([a-z0-9-]+)\.mjs';/g)) for (const a of m[1].matchAll(/default as (\w+)/g)) fileOf.set(a[1], m[2]);
const list = [...names].map(pas).filter((n) => fileOf.has(n)).sort();
const missing = [...names].map(pas).filter((n) => !fileOf.has(n));
if (missing.length) console.warn('άγνωστα εικονίδια:', missing.join(', '));
fs.writeFileSync(OUT, `// Δημιουργείται αυτόματα από το shared/scripts/gen-icons.mjs
// Μόνο τα εικονίδια που χρησιμοποιούνται (ένα αρχείο το καθένα). Κάθε στοιχείο [data-lucide] μετατρέπεται σε SVG μία φορά·
// όσα ονόματα δεν υπάρχουν εδώ (π.χ. από το «Εισαγωγή → Εικονίδια») φορτώνονται από την πλήρη βιβλιοθήκη όταν χρειαστούν.
import replaceElement from 'lucide/dist/esm/replaceElement.mjs';
${list.map((n) => `import ${n} from 'lucide/dist/esm/icons/${fileOf.get(n)}.mjs';`).join('\n')}

export const ICONS = { ${list.join(', ')} };
const pascal = (n) => n.split('-').map((p) => (p ? p[0].toUpperCase() + p.slice(1) : '')).join('');
let all = null;
export function icons(root = document) {
  const els = root.querySelectorAll('[data-lucide]:not(svg)'); const missing = [];
  for (const el of els) { if (ICONS[pascal(el.getAttribute('data-lucide') || '')]) replaceElement(el, { nameAttr: 'data-lucide', icons: ICONS, attrs: {} }); else missing.push(el); }
  if (missing.length) (all ||= import('lucide').then((m) => m.icons)).then((full) => { for (const el of missing) if (el.isConnected && el.tagName.toLowerCase() !== 'svg') replaceElement(el, { nameAttr: 'data-lucide', icons: full, attrs: {} }); });
}
`);
console.log('icons:', list.length);
