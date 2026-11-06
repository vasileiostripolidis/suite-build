// Χρήση: npm run release -- 1.0.1
// Αλλάζει την έκδοση, κάνει commit + tag και στέλνει στο GitHub. Το GitHub χτίζει και δημοσιεύει μόνο του.
import fs from 'node:fs';
import { execSync } from 'node:child_process';

const v = process.argv[2];
if (!/^\d+\.\d+\.\d+$/.test(v || '')) {
  console.error('Χρήση: npm run release -- 1.0.1');
  process.exit(1);
}
const pkg = JSON.parse(fs.readFileSync('package.json', 'utf8'));
pkg.version = v;
fs.writeFileSync('package.json', JSON.stringify(pkg, null, 2) + '\n');
const cargo = fs.readFileSync('src-tauri/Cargo.toml', 'utf8').replace(/^version = ".*"$/m, `version = "${v}"`);
fs.writeFileSync('src-tauri/Cargo.toml', cargo);
const run = (c) => execSync(c, { stdio: 'inherit' });
run('git add package.json src-tauri/Cargo.toml');
run(`git commit -m "Έκδοση ${v}"`);
run(`git tag v${v}`);
run('git push');
run(`git push origin v${v}`);
console.log(`\n✓ Η έκδοση ${v} στάλθηκε. Σε ~10 λεπτά θα εμφανιστεί στο grafida-releases και οι χρήστες θα την πάρουν αυτόματα.`);
