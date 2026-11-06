// Ιδιότητες εγγράφου στο .docx (όπως τις αποθηκεύει το Word):
// docProps/core.xml (κατηγορία, κατάσταση, ημερομηνίες, αναθεώρηση, τελευταία αποθήκευση από),
// docProps/app.xml (εταιρεία, διαχειριστής, χρόνος επεξεργασίας, βάση υπερσυνδέσεων),
// docProps/custom.xml (προσαρμοσμένες ιδιότητες) και πηγή χαρτιού (w:paperSrc).
import JSZip from 'jszip';

const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const iso = (ms) => new Date(ms).toISOString().replace(/\.\d+Z$/, 'Z');
const CP = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const DCT = 'http://purl.org/dc/terms/';
const EP = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const VT = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';

function setEl(doc, ns, prefix, name, value, attrs = {}) {
  const root = doc.documentElement;
  let el = doc.getElementsByTagNameNS(ns, name)[0];
  if (value == null || value === '') { el?.remove(); return; }
  if (!el) { el = doc.createElementNS(ns, prefix + ':' + name); root.appendChild(el); }
  for (const [k, v] of Object.entries(attrs)) el.setAttributeNS(k.startsWith('xsi:') ? 'http://www.w3.org/2001/XMLSchema-instance' : null, k, v);
  el.textContent = String(value);
}

/** Γράφει τις ιδιότητες στο .docx που έφτιαξε η βιβλιοθήκη docx. */
export async function patchDocx(bytes, { props = {}, stats = {}, customProps = [], paperSrc = null, setup = {} } = {}) {
  const zip = await JSZip.loadAsync(bytes);
  const ser = new XMLSerializer(); const parse = (x) => new DOMParser().parseFromString(x, 'application/xml');
  // core.xml
  const coreX = await zip.file('docProps/core.xml')?.async('string');
  if (coreX) {
    const d = parse(coreX);
    setEl(d, CP, 'cp', 'category', props.category);
    setEl(d, CP, 'cp', 'contentStatus', props.status);
    setEl(d, CP, 'cp', 'lastModifiedBy', stats.lastSavedBy);
    setEl(d, CP, 'cp', 'revision', stats.revision ? String(stats.revision) : null);
    if (stats.created) setEl(d, DCT, 'dcterms', 'created', iso(stats.created), { 'xsi:type': 'dcterms:W3CDTF' });
    if (stats.modified) setEl(d, DCT, 'dcterms', 'modified', iso(stats.modified), { 'xsi:type': 'dcterms:W3CDTF' });
    setEl(d, CP, 'cp', 'lastPrinted', stats.printed ? iso(stats.printed) : null);
    zip.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ser.serializeToString(d.documentElement));
  }
  // app.xml
  let appX = await zip.file('docProps/app.xml')?.async('string');
  if (!appX) appX = `<Properties xmlns="${EP}" xmlns:vt="${VT}"><Application>DOC</Application></Properties>`;
  const a = parse(appX);
  const setApp = (name, v) => { let el = a.getElementsByTagNameNS(EP, name)[0]; if (v == null || v === '') { el?.remove(); return; } if (!el) { el = a.createElementNS(EP, name); a.documentElement.appendChild(el); } el.textContent = String(v); };
  setApp('Company', props.company); setApp('Manager', props.manager); setApp('HyperlinkBase', props.hyperlinkBase);
  setApp('TotalTime', stats.editMinutes != null ? String(Math.round(stats.editMinutes)) : null);
  setApp('Template', props.template || 'Normal.dotm');
  zip.file('docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ser.serializeToString(a.documentElement));
  // custom.xml
  if (customProps.length) {
    const val = (p) => (p.type === 'date' ? `<vt:filetime>${esc(new Date(p.value).toISOString().replace(/\.\d+Z$/, 'Z'))}</vt:filetime>`
      : p.type === 'number' ? `<vt:r8>${esc(+p.value || 0)}</vt:r8>` : p.type === 'bool' ? `<vt:bool>${p.value ? 'true' : 'false'}</vt:bool>` : `<vt:lpwstr>${esc(p.value)}</vt:lpwstr>`);
    const body = customProps.map((p, i) => `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${i + 2}" name="${esc(p.name)}"${p.link ? ` linkTarget="${esc(p.link)}"` : ''}>${val(p)}</property>`).join('');
    zip.file('docProps/custom.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="${VT}">${body}</Properties>`);
    let ct = await zip.file('[Content_Types].xml').async('string');
    if (!ct.includes('/docProps/custom.xml')) ct = ct.replace('</Types>', '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>');
    zip.file('[Content_Types].xml', ct);
    let rels = await zip.file('_rels/.rels').async('string');
    if (!rels.includes('docProps/custom.xml')) rels = rels.replace('</Relationships>', '<Relationship Id="rIdCustomProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>');
    zip.file('_rels/.rels', rels);
  }
  // πηγή χαρτιού (δίσκος εκτυπωτή) για την πρώτη και τις υπόλοιπες σελίδες
  if (paperSrc && (paperSrc.first || paperSrc.other)) {
    let docX = await zip.file('word/document.xml').async('string');
    const tag = `<w:paperSrc${paperSrc.first ? ` w:first="${+paperSrc.first}"` : ''}${paperSrc.other ? ` w:other="${+paperSrc.other}"` : ''}/>`;
    docX = docX.replace(/(<w:pgMar\b[^>]*\/>)/g, `$1${tag}`);
    zip.file('word/document.xml', docX);
  }
  // ρυθμίσεις (με τη σειρά του σχήματος του Word): κατοπτρικά περιθώρια, βιβλιοδεσία επάνω, δίπλωση βιβλίου, 2 σελίδες ανά φύλλο
  const early = [setup.multi === 'mirror' && '<w:mirrorMargins/>', setup.gutterPos === 'top' && setup.gutter && '<w:gutterAtTop/>'].filter(Boolean).join('');
  const late = [setup.multi === 'bookFold' && '<w:bookFoldPrinting/>', setup.multi === 'twoOnOne' && '<w:printTwoOnOne/>'].filter(Boolean).join('');
  if ((early || late) && zip.file('word/settings.xml')) {
    let st = await zip.file('word/settings.xml').async('string');
    if (early) st = st.includes('<w:displayBackgroundShape/>') ? st.replace('<w:displayBackgroundShape/>', '<w:displayBackgroundShape/>' + early) : st.replace(/(<w:settings\b[^>]*>)/, `$1${early}`);
    if (late) st = st.includes('<w:compat>') ? st.replace('<w:compat>', late + '<w:compat>') : st.replace('</w:settings>', late + '</w:settings>');
    zip.file('word/settings.xml', st);
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** Διαβάζει τις ιδιότητες από ένα .docx. */
export async function readDocProps(zip) {
  const read = async (p) => (zip.file(p) ? zip.file(p).async('string') : null);
  const parse = (x) => new DOMParser().parseFromString(x, 'application/xml');
  const out = { props: {}, stats: {}, customProps: [], paperSrc: null };
  const coreX = await read('docProps/core.xml');
  if (coreX) {
    const d = parse(coreX); const g = (n) => d.getElementsByTagNameNS('*', n)[0]?.textContent || '';
    Object.assign(out.props, { title: g('title'), subject: g('subject'), author: g('creator'), keywords: g('keywords'), description: g('description'), category: g('category'), status: g('contentStatus') });
    const t = (n) => { const v = g(n); const ms = v ? Date.parse(v) : NaN; return Number.isFinite(ms) ? ms : null; };
    Object.assign(out.stats, { created: t('created'), modified: t('modified'), printed: t('lastPrinted'), lastSavedBy: g('lastModifiedBy'), revision: +g('revision') || 0 });
  }
  const appX = await read('docProps/app.xml');
  if (appX) {
    const d = parse(appX); const g = (n) => d.getElementsByTagNameNS('*', n)[0]?.textContent || '';
    Object.assign(out.props, { company: g('Company'), manager: g('Manager'), hyperlinkBase: g('HyperlinkBase'), template: g('Template') });
    out.stats.editMinutes = +g('TotalTime') || 0;
  }
  const custX = await read('docProps/custom.xml');
  if (custX) {
    const d = parse(custX);
    for (const p of d.getElementsByTagNameNS('*', 'property')) {
      const v = p.firstElementChild; if (!v) continue;
      const type = v.localName === 'filetime' ? 'date' : /^(r8|r4|i4|i8|int|decimal)$/.test(v.localName) ? 'number' : v.localName === 'bool' ? 'bool' : 'text';
      out.customProps.push({ name: p.getAttribute('name'), type, value: type === 'bool' ? v.textContent === 'true' : type === 'date' ? v.textContent.slice(0, 10) : v.textContent, link: p.getAttribute('linkTarget') || '' });
    }
  }
  const docX = await read('word/document.xml');
  const m = docX && /<w:paperSrc\b([^>]*)\/>/.exec(docX);
  if (m) { const at = (n) => (new RegExp(`w:${n}="(\\d+)"`).exec(m[1]) || [])[1]; out.paperSrc = { first: at('first') || '', other: at('other') || '' }; }
  return out;
}
