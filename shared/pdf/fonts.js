// Γραμματοσειρές για το PDF: πρώτα του συστήματος (Windows: C:\Windows\Fonts), αλλιώς η ενσωματωμένη Carlito
// (άδεια SIL OFL 1.1, ίδιες μετρήσεις με την Calibri). Φορτώνονται ασύγχρονα πριν από τη σχεδίαση.
import { TTF } from './ttf.js';

// αρχεία των συνηθισμένων γραμματοσειρών των Windows: [κανονικά, έντονα, πλάγια, έντονα πλάγια]
const WIN = {
  calibri: ['calibri.ttf', 'calibrib.ttf', 'calibrii.ttf', 'calibriz.ttf'], 'calibri light': ['calibril.ttf', 'calibrib.ttf', 'calibrili.ttf', 'calibriz.ttf'],
  arial: ['arial.ttf', 'arialbd.ttf', 'ariali.ttf', 'arialbi.ttf'], 'arial narrow': ['arialn.ttf', 'arialnb.ttf', 'arialni.ttf', 'arialnbi.ttf'],
  'times new roman': ['times.ttf', 'timesbd.ttf', 'timesi.ttf', 'timesbi.ttf'], cambria: ['cambria.ttc', 'cambriab.ttf', 'cambriai.ttf', 'cambriaz.ttf'],
  'segoe ui': ['segoeui.ttf', 'segoeuib.ttf', 'segoeuii.ttf', 'segoeuiz.ttf'], 'segoe ui semibold': ['seguisb.ttf', 'segoeuib.ttf', 'seguisbi.ttf', 'segoeuiz.ttf'],
  tahoma: ['tahoma.ttf', 'tahomabd.ttf', 'tahoma.ttf', 'tahomabd.ttf'], verdana: ['verdana.ttf', 'verdanab.ttf', 'verdanai.ttf', 'verdanaz.ttf'],
  'courier new': ['cour.ttf', 'courbd.ttf', 'couri.ttf', 'courbi.ttf'], consolas: ['consola.ttf', 'consolab.ttf', 'consolai.ttf', 'consolaz.ttf'],
  georgia: ['georgia.ttf', 'georgiab.ttf', 'georgiai.ttf', 'georgiaz.ttf'], 'trebuchet ms': ['trebuc.ttf', 'trebucbd.ttf', 'trebucit.ttf', 'trebucbi.ttf'],
  candara: ['candara.ttf', 'candarab.ttf', 'candarai.ttf', 'candaraz.ttf'], constantia: ['constan.ttf', 'constanb.ttf', 'constani.ttf', 'constanz.ttf'],
  corbel: ['corbel.ttf', 'corbelb.ttf', 'corbeli.ttf', 'corbelz.ttf'], 'book antiqua': ['BKANT.TTF', 'ANTQUAB.TTF', 'ANTQUAI.TTF', 'ANTQUABI.TTF'],
  garamond: ['GARA.TTF', 'GARABD.TTF', 'GARAIT.TTF', 'GARABD.TTF'], 'century gothic': ['GOTHIC.TTF', 'GOTHICB.TTF', 'GOTHICI.TTF', 'GOTHICBI.TTF'],
  'comic sans ms': ['comic.ttf', 'comicbd.ttf', 'comici.ttf', 'comicz.ttf'], impact: ['impact.ttf', 'impact.ttf', 'impact.ttf', 'impact.ttf'],
  'palatino linotype': ['pala.ttf', 'palab.ttf', 'palai.ttf', 'palabi.ttf'], aptos: ['aptos.ttf', 'aptos-bold.ttf', 'aptos-italic.ttf', 'aptos-bold-italic.ttf'],
};
const BUNDLED = ['fonts/Carlito-Regular.ttf', 'fonts/Carlito-Bold.ttf'];
const files = new Map(); // όνομα αρχείου → Promise<TTF|null>
let sysReader = null; // async (αρχείο) → Uint8Array | null (Tauri)
let urlBase = '';
/** Ρύθμιση: πώς διαβάζονται οι γραμματοσειρές του συστήματος (Tauri) και από πού οι ενσωματωμένες. */
export function configureFonts({ system, base } = {}) { if (system) sysReader = system; if (base != null) urlBase = base; }

async function loadFile(name, bundled) {
  const k = (bundled ? 'b:' : 's:') + name.toLowerCase();
  if (!files.has(k)) files.set(k, (async () => {
    try {
      let bytes = null;
      if (bundled) { const r = await fetch(urlBase + name); if (r.ok) bytes = new Uint8Array(await r.arrayBuffer()); }
      else if (sysReader) bytes = await sysReader(name);
      if (!bytes || !bytes.length) return null; const t = new TTF(bytes); return t.embeddable ? t : null;
    } catch (e) { console.warn('γραμματοσειρά', name, e.message); return null; }
  })());
  return files.get(k);
}
/**
 * Προφορτώνει τις γραμματοσειρές για τις οικογένειες που θα χρειαστούν και επιστρέφει αντικείμενο
 * { resolve(families, bold, italic) } (σύγχρονο) για το PdfDoc.
 */
export async function prepareFonts(familySet) {
  const faces = new Map(); // "οικογένεια|b|i" → face
  const bundled = await Promise.all(BUNDLED.map((f) => loadFile(f, true)));
  const fallback = (b, i) => { const t = b ? bundled[1] || bundled[0] : bundled[0] || bundled[1]; return t ? { ttf: t, key: `carlito|${b && bundled[1] ? 1 : 0}`, name: b && bundled[1] ? 'Carlito-Bold' : 'Carlito', synthBold: b && !bundled[1], synthItalic: i, italic: i } : null; };
  for (const fam of familySet) {
    const list = WIN[String(fam).toLowerCase()]; if (!list || !sysReader) continue;
    for (let v = 0; v < 4; v++) {
      const t = await loadFile(list[v], false); const b = v & 1; const i = v >> 1;
      if (t) faces.set(`${fam.toLowerCase()}|${b}|${i}`, { ttf: t, key: `${list[v]}`, name: `${fam.replace(/\s+/g, '')}${b ? '-Bold' : ''}${i ? 'Italic' : ''}`, synthBold: false, synthItalic: false, italic: !!i });
      else if (v) { const base = faces.get(`${fam.toLowerCase()}|0|0`); if (base) faces.set(`${fam.toLowerCase()}|${b}|${i}`, { ...base, synthBold: !!b, synthItalic: !!i, italic: !!i, key: base.key + `|${b}${i}` }); }
    }
  }
  return {
    resolve(families, bold, italic) {
      for (const f of families) { const x = faces.get(`${String(f).toLowerCase()}|${bold ? 1 : 0}|${italic ? 1 : 0}`); if (x) return x; }
      // Calibri/Segoe κ.λπ. που δεν βρέθηκαν: η Carlito έχει ίδιες μετρήσεις με την Calibri
      for (const f of ['calibri', 'arial', 'segoe ui']) { const x = faces.get(`${f}|${bold ? 1 : 0}|${italic ? 1 : 0}`); if (x) return x; }
      return fallback(bold, italic);
    },
  };
}
