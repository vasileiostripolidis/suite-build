// Φτιάχνει το λογότυπο της σουίτας (ένα έγγραφο για κάθε εφαρμογή: DOC, XLS, PPT, ONE) από τα logo.svg των εφαρμογών,
// και από αυτό το installer/suite.ico και το installer/welcome.bmp.
// Χρήση: node installer/src/make-suite-icon.mjs   (χρειάζεται puppeteer-core, Chrome και python3-pil)
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { execFileSync } from 'node:child_process';
import puppeteer from 'puppeteer-core';

const root = join(dirname(fileURLToPath(import.meta.url)), '..', '..');
const out = join(root, 'installer', 'src', 'out'); mkdirSync(out, { recursive: true });
const app = (a) => {
  let s = readFileSync(join(root, 'apps', a, 'public', 'logo.svg'), 'utf8');
  s = s.replace(/id="([^"]+)"/g, `id="${a}-$1"`).replace(/url\(#([^)]+)\)/g, `url(#${a}-$1)`);
  return s.replace(/^[\s\S]*?<svg[^>]*>/, '').replace(/<\/svg>\s*$/, '');
};
const S = 0.53, D = 40; // κλίμακα κάθε εγγράφου και διαγώνια μετατόπιση
const layer = (a, i) => `<g filter="url(#sh)" transform="translate(${i * D} ${i * D}) scale(${S})">${app(a)}</g>`;
const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256" width="256" height="256">
<defs><filter id="sh" x="-20%" y="-20%" width="140%" height="140%"><feDropShadow dx="-3" dy="-2" stdDeviation="4" flood-color="#000" flood-opacity=".28"/></filter></defs>
${['doc', 'xls', 'ppt', 'one'].map(layer).join('\n')}
</svg>`;
writeFileSync(join(out, 'suite.svg'), svg);
const welcomeHtml = `<html><body style="margin:0;width:164px;height:314px;background:linear-gradient(180deg,#1f3f78 0%,#1e5e45 38%,#8e3a1e 70%,#4e2180 100%)">
<img src="suite.svg" style="position:absolute;left:22px;top:60px;width:120px;height:120px"></body></html>`;
writeFileSync(join(out, 'welcome.html'), welcomeHtml);

const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox', '--allow-file-access-from-files'] });
const p = await b.newPage();
for (const n of [256, 128, 64, 48, 32, 24, 16]) {
  await p.setViewport({ width: n, height: n });
  await p.setContent(`<html><body style="margin:0;background:transparent">${svg.replace('width="256" height="256"', `width="${n}" height="${n}"`)}</body></html>`);
  await p.screenshot({ path: join(out, `s${n}.png`), omitBackground: true });
}
await p.setViewport({ width: 164, height: 314 }); await p.goto('file://' + join(out, 'welcome.html'));
await p.screenshot({ path: join(out, 'welcome.png') });
await b.close();
execFileSync('python3', ['-c', `
from PIL import Image
o='${out}/'; sizes=[256,128,64,48,32,24,16]
imgs=[Image.open(o+f's{n}.png').convert('RGBA') for n in sizes]
imgs[0].save('${root}/installer/suite.ico', sizes=[(n,n) for n in sizes], append_images=imgs[1:])
imgs[0].save(o+'suite.png')
Image.open(o+'welcome.png').convert('RGB').save('${root}/installer/welcome.bmp')
`]);
console.log('suite.ico, welcome.bmp, out/suite.png');
