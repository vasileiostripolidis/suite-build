// Κοινή έκδοση της σουίτας: όλες οι εφαρμογές έχουν πάντα τον ίδιο αριθμό έκδοσης.
// Χρήση: node scripts/set-version.mjs 1.23.0   (χωρίς όρισμα: δείχνει την τρέχουσα)
import { readFileSync, writeFileSync, readdirSync, existsSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const apps = readdirSync(join(root, 'apps')).filter((a) => existsSync(join(root, 'apps', a, 'src-tauri', 'Cargo.toml')));
const v = process.argv[2];
const cur = apps.map((a) => [a, JSON.parse(readFileSync(join(root, 'apps', a, 'package.json'), 'utf8')).version]);
if (!v) { console.log(cur.map(([a, x]) => `${a} ${x}`).join('\n')); process.exit(0); }
if (!/^\d+\.\d+\.\d+$/.test(v)) { console.error('Μορφή: X.Y.Z'); process.exit(1); }
const json = (p, f) => { const o = JSON.parse(readFileSync(p, 'utf8')); f(o); writeFileSync(p, JSON.stringify(o, null, 2) + '\n'); };
for (const a of apps) {
  const d = join(root, 'apps', a);
  json(join(d, 'package.json'), (o) => { o.version = v; });
  if (existsSync(join(d, 'package-lock.json'))) json(join(d, 'package-lock.json'), (o) => { o.version = v; if (o.packages?.['']) o.packages[''].version = v; });
  const c = join(d, 'src-tauri', 'Cargo.toml');
  writeFileSync(c, readFileSync(c, 'utf8').replace(/^version = "[^"]*"/m, `version = "${v}"`));
  const l = join(d, 'src-tauri', 'Cargo.lock');
  if (existsSync(l)) {
    const name = readFileSync(c, 'utf8').match(/^name = "([^"]*)"/m)[1];
    writeFileSync(l, readFileSync(l, 'utf8').replace(new RegExp(`(name = "${name}"\\nversion = ")[^"]*"`), `$1${v}"`));
  }
}
console.log(`Όλες οι εφαρμογές (${apps.join(', ')}) → ${v}`);
