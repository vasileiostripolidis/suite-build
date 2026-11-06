// Συλλέγει τα εικονίδια Lucide που χρησιμοποιούνται και δημιουργεί το src/core/icons.js (μόνο όσα χρειάζονται).
import fs from 'node:fs';
import path from 'node:path';
const walk = (d) => fs.readdirSync(d, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? walk(path.join(d, e.name)) : e.name.endsWith('.js') && e.name !== 'icons.js' ? [path.join(d, e.name)] : []));
const names = new Set(['sun', 'moon']);
for (const f of ['index.html', ...walk('src')]) {
  const s = fs.readFileSync(f, 'utf8');
  for (const m of s.matchAll(/data-lucide="([a-z0-9-]+)"/g)) names.add(m[1]);
  for (const m of s.matchAll(/ico\('([a-z0-9-]+)'\)/g)) names.add(m[1]);
  for (const m of s.matchAll(/icon: '([a-z0-9-]+)'/g)) names.add(m[1]);
  for (const m of s.matchAll(/sub\('[^']*', '([a-z0-9-]+)'/g)) names.add(m[1]);
}
const pas = (n) => n.split('-').map((p) => p[0].toUpperCase() + p.slice(1)).join('');
const list = [...names].sort().map(pas);
fs.writeFileSync('src/core/icons.js', `// Δημιουργείται αυτόματα από το scripts/gen-icons.mjs\nimport { createIcons, ${list.join(', ')} } from 'lucide';\n\nexport const ICONS = { ${list.join(', ')} };\nexport const icons = () => createIcons({ icons: ICONS });\n`);
console.log('icons:', list.length);
