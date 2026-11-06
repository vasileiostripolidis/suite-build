// Χρήση: npm run setup -- <όνομα-χρήστη-GitHub>
// Βάζει το όνομα χρήστη σου στη διεύθυνση ενημερώσεων και στη σελίδα λήψης.
import fs from 'node:fs';

const user = process.argv[2];
if (!user || !/^[A-Za-z0-9-]+$/.test(user)) {
  console.error('Χρήση: npm run setup -- <όνομα-χρήστη-GitHub>');
  process.exit(1);
}
for (const f of ['src-tauri/tauri.conf.json', 'release-repo/index.html', 'release-repo/README.md']) {
  const s = fs.readFileSync(f, 'utf8');
  const out = s.replace(/YOUR_GITHUB_USER|github\.com\/[A-Za-z0-9-]+\/grafida-releases|api\.github\.com\/repos\/[A-Za-z0-9-]+\/grafida-releases/g, (m) =>
    m === 'YOUR_GITHUB_USER' ? user : m.replace(/(github\.com\/(?:repos\/)?)[A-Za-z0-9-]+/, `$1${user}`));
  fs.writeFileSync(f, out);
  console.log('✓', f);
}
console.log(`\nΈτοιμο. Οι ενημερώσεις θα διαβάζονται από: https://github.com/${user}/grafida-releases`);
