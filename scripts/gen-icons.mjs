// Συλλέγει τα εικονίδια Lucide που χρησιμοποιούνται και δημιουργεί το src/icons.js (μόνο όσα χρειάζονται).
import fs from 'node:fs';
const files = ['index.html', ...fs.readdirSync('src').filter((f) => f.endsWith('.js') && f !== 'icons.js').map((f) => 'src/' + f)];
const names = new Set(['sun', 'moon']);
for (const f of files) {
  const s = fs.readFileSync(f, 'utf8');
  for (const m of s.matchAll(/data-lucide="([a-z0-9-]+)"/g)) names.add(m[1]);
  for (const m of s.matchAll(/ico\('([a-z0-9-]+)'\)/g)) names.add(m[1]);
}
const pas = (n) => n.split('-').map((p) => p[0].toUpperCase() + p.slice(1)).join('');
const list = [...names].sort().map(pas);
fs.writeFileSync('src/icons.js', `// Δημιουργείται αυτόματα από το scripts/gen-icons.mjs\nimport { createIcons, ${list.join(', ')} } from 'lucide';\nexport const ICONS = { ${list.join(', ')} };\nexport const icons = (root) => createIcons({ icons: ICONS, ...(root ? { root } : {}) });\n`);
console.log('icons:', list.length);
