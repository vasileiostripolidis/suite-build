// Αποθήκευση XPS (XML Paper Specification, ECMA-388): κάθε σελίδα όπως στην οθόνη/εκτύπωση,
// ζωγραφισμένη σε εικόνα υψηλής ανάλυσης (SVG foreignObject → καμβάς), μέσα σε πακέτο OPC με FixedDocumentSequence.
import JSZip from 'jszip';
import { printWysiwyg } from '../editor/pagelayout.js';

const NS = 'http://schemas.microsoft.com/xps/2005/06';
const xmlEsc = (t) => String(t ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');

function allCss() {
  let css = '';
  for (const sh of document.styleSheets) { try { for (const r of sh.cssRules) { if (r.constructor?.name === 'CSSPageRule' || (r.media && /print/.test(r.media.mediaText) && !/screen/.test(r.media.mediaText))) continue; css += r.cssText + '\n'; } } catch { /* */ } }
  // χωρίς @media print/@page: αποδίδουμε ήδη τη σελίδα
  return css + '\n.proof-dup,.gram-err,.proof-excl,.fmt-inconsistent,.spell-err{text-decoration:none!important}.search-hit,.comment-mark{background:none!important;border:0!important}.repeat-tools,.pl-spacer::after{display:none!important}';
}
async function pagePng(box, css, scale) {
  const w = box.offsetWidth; const h = box.offsetHeight;
  const clone = box.cloneNode(true); clone.style.margin = '0';
  const html = new XMLSerializer().serializeToString(clone);
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}"><foreignObject x="0" y="0" width="${w}" height="${h}"><div xmlns="http://www.w3.org/1999/xhtml" style="width:${w}px;height:${h}px;background:#fff"><style>${css.replace(/<\/style/gi, '<\\/style')}</style>${html}</div></foreignObject></svg>`;
  const img = new Image(); img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg); await img.decode();
  const c = document.createElement('canvas'); c.width = Math.round(w * scale); c.height = Math.round(h * scale);
  const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.scale(scale, scale); g.drawImage(img, 0, 0);
  const blob = await new Promise((r) => c.toBlob(r, 'image/png'));
  return { png: new Uint8Array(await blob.arrayBuffer()), w, h, pw: c.width, ph: c.height };
}

/** Επιστρέφει τα bytes του .xps. */
export async function buildXps(editor, props = {}, { dpi = 192 } = {}) {
  const undo = printWysiwyg(editor);
  const host = document.getElementById('printPages'); if (!host) { undo?.(); throw new Error('Δεν υπάρχουν σελίδες'); }
  host.style.cssText = 'display:block;position:absolute;left:-100000px;top:0';
  document.body.classList.remove('print-wys'); // μόνο για την εκτύπωση· εδώ χρειάζεται ορατό
  const css = allCss(); const boxes = [...host.querySelectorAll('.pp')]; const pages = [];
  try { for (const b of boxes) pages.push(await pagePng(b, css, dpi / 96)); } finally { undo?.(); }
  const zip = new JSZip(); const file0 = zip.file.bind(zip); zip.file = (n, d) => file0(n, d, { createFolders: false });
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="fdseq" ContentType="application/vnd.ms-package.xps-fixeddocumentsequence+xml"/><Default Extension="fdoc" ContentType="application/vnd.ms-package.xps-fixeddocument+xml"/><Default Extension="fpage" ContentType="application/vnd.ms-package.xps-fixedpage+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="R0" Type="http://schemas.microsoft.com/xps/2005/06/fixedrepresentation" Target="/FixedDocSeq.fdseq"/><Relationship Id="R1" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="/docProps/core.xml"/></Relationships>`);
  zip.file('docProps/core.xml', `<?xml version="1.0" encoding="UTF-8"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xmlEsc(props.title || '')}</dc:title><dc:creator>${xmlEsc(props.author || '')}</dc:creator><dc:subject>${xmlEsc(props.subject || '')}</dc:subject><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString().replace(/\.\d+Z$/, 'Z')}</dcterms:created></cp:coreProperties>`);
  zip.file('FixedDocSeq.fdseq', `<FixedDocumentSequence xmlns="${NS}"><DocumentReference Source="/Documents/1/FixedDoc.fdoc"/></FixedDocumentSequence>`);
  zip.file('Documents/1/FixedDoc.fdoc', `<FixedDocument xmlns="${NS}">${pages.map((p, i) => `<PageContent Source="Pages/${i + 1}.fpage" Width="${p.w}" Height="${p.h}"/>`).join('')}</FixedDocument>`);
  pages.forEach((p, i) => {
    const n = i + 1; const img = `/Documents/1/Resources/Images/${n}.png`;
    zip.file(`Documents/1/Resources/Images/${n}.png`, p.png);
    zip.file(`Documents/1/Pages/${n}.fpage`, `<FixedPage xmlns="${NS}" Width="${p.w}" Height="${p.h}" xml:lang="el-GR"><Path Data="M 0,0 L ${p.w},0 ${p.w},${p.h} 0,${p.h} Z"><Path.Fill><ImageBrush ImageSource="${img}" Viewbox="0,0,${p.pw},${p.ph}" ViewboxUnits="Absolute" Viewport="0,0,${p.w},${p.h}" ViewportUnits="Absolute"/></Path.Fill></Path></FixedPage>`);
    zip.file(`Documents/1/Pages/_rels/${n}.fpage.rels`, `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="R1" Type="http://schemas.microsoft.com/xps/2005/06/required-resource" Target="${img}"/></Relationships>`);
  });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.ms-xpsdocument' });
}
