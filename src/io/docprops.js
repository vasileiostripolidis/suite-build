// Ιδιότητες εγγράφου στο .docx (όπως τις αποθηκεύει το Word):
// docProps/core.xml (κατηγορία, κατάσταση, ημερομηνίες, αναθεώρηση, τελευταία αποθήκευση από),
// docProps/app.xml (εταιρεία, διαχειριστής, χρόνος επεξεργασίας, βάση υπερσυνδέσεων),
// docProps/custom.xml (προσαρμοσμένες ιδιότητες) και πηγή χαρτιού (w:paperSrc).
// η βιβλιοθήκη zip φορτώνεται μόνο όταν χρειαστεί (όχι στην εκκίνηση)
const zipLib = () => import('jszip').then((m) => m.default);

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

function sdtXml(cc, rPr, i, shown) {
  const lock = cc.lockDel && cc.lockEdit ? 'sdtContentLocked' : cc.lockDel ? 'sdtLocked' : cc.lockEdit ? 'contentLocked' : '';
  const ph = !shown && cc.type !== 'checkbox';
  const items = (cc.items || []).map((it) => `<w:listItem w:displayText="${esc(it.t)}" w:value="${esc(it.v || it.t)}"/>`).join('');
  const typeEl = cc.type === 'text' ? '<w:text/>' : cc.type === 'dropdown' ? `<w:dropDownList>${items}</w:dropDownList>` : cc.type === 'combo' ? `<w:comboBox>${items}</w:comboBox>`
    : cc.type === 'date' ? `<w:date${cc.value ? ` w:fullDate="${esc(String(cc.value).slice(0, 19))}Z"` : ''}><w:dateFormat w:val="${esc(cc.fmt || 'd/M/yyyy')}"/><w:lid w:val="el-GR"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>`
    : cc.type === 'checkbox' ? `<w14:checkbox><w14:checked w14:val="${cc.checked ? 1 : 0}"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>`
    : cc.type === 'picture' ? '<w:picture/>' : cc.type === 'gallery' ? '<w:docPartList><w:docPartGallery w:val="Quick Parts"/></w:docPartList>' : '';
  const pr = `<w:sdtPr>${rPr}${cc.title ? `<w:alias w:val="${esc(cc.title)}"/>` : ''}${cc.tag ? `<w:tag w:val="${esc(cc.tag)}"/>` : ''}<w:id w:val="${1000 + i}"/>${lock ? `<w:lock w:val="${lock}"/>` : ''}${ph ? '<w:showingPlcHdr/>' : ''}${typeEl}</w:sdtPr>`;
  const txt = shown || (cc.type === 'checkbox' ? '' : (cc.placeholder || 'Κάντε κλικ ή πατήστε εδώ για να εισαγάγετε κείμενο.'));
  return `<w:sdt>${pr}<w:sdtContent><w:r>${rPr}<w:t xml:space="preserve">${esc(txt)}</w:t></w:r></w:sdtContent></w:sdt>`;
}

/** Γράφει τις ιδιότητες στο .docx που έφτιαξε η βιβλιοθήκη docx. */
export async function patchDocx(bytes, { props = {}, stats = {}, customProps = [], paperSrc = null, setup = {}, docState = null, sources = null, ccs = null, ccText = null, revs = null, repeats = null, oles = null, axs = null } = {}) {
  const zip = await (await zipLib()).loadAsync(bytes);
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
  // στοιχεία ελέγχου περιεχομένου → w:sdt
  if (ccs?.length) {
    let docX = await zip.file('word/document.xml').async('string');
    docX = docX.replace(/<w:r>(<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?<w:t(?: [^>]*)?>\u2060CC(\d+)\u2060<\/w:t><\/w:r>/g, (m, rPr = '', i) => sdtXml(ccs[+i] || {}, rPr || '', +i, ccText ? ccText(ccs[+i] || {}) : ''));
    if (!/xmlns:w14=/.test(docX.slice(0, 3000))) docX = docX.replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ');
    zip.file('word/document.xml', docX);
  }
  // δομικές αναθεωρήσεις: σημάδι παραγράφου (w:pPr/w:rPr/w:ins|w:del) και γραμμές πίνακα (w:trPr/w:ins|w:del)
  if (revs?.length) {
    let docX = await zip.file('word/document.xml').async('string'); let rid = 90000;
    const escA = (t) => String(t || '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
    const revTag = (r) => `<w:${r.kind === 'ins' ? 'ins' : 'del'} w:id="${rid++}" w:author="${escA(r.author)}" w:date="${escA(r.date)}"/>`;
    const RUN = (k) => new RegExp('<w:r>(?:<w:rPr>(?:(?!</w:rPr>)[\\s\\S])*</w:rPr>)?<w:t(?: [^>]*)?>⁠' + k + '(\\d+)⁠</w:t></w:r>');
    // παράγραφοι
    for (let guard = 0; guard < 5000; guard++) {
      const m = docX.match(RUN('TP')); if (!m) break; const r = revs[+m[1]] || {};
      const at = m.index; const pStart = docX.lastIndexOf('<w:p>', at) > docX.lastIndexOf('<w:p ', at) ? docX.lastIndexOf('<w:p>', at) : docX.lastIndexOf('<w:p ', at);
      let seg = docX.slice(pStart, at) + docX.slice(at + m[0].length); const pEnd = docX.indexOf('</w:p>', at) + 6; seg = docX.slice(pStart, at) + docX.slice(at + m[0].length, pEnd);
      if (/<w:pPr>/.test(seg)) seg = seg.replace(/<w:pPr>([\s\S]*?)<\/w:pPr>/, (mm, inner) => (/<w:rPr>/.test(inner) ? `<w:pPr>${inner.replace(/<w:rPr>/, '<w:rPr>' + revTag(r))}</w:pPr>` : `<w:pPr>${inner}<w:rPr>${revTag(r)}</w:rPr></w:pPr>`));
      else seg = seg.replace(/^(<w:p(?: [^>]*)?>)/, `$1<w:pPr><w:rPr>${revTag(r)}</w:rPr></w:pPr>`);
      docX = docX.slice(0, pStart) + seg + docX.slice(pEnd);
    }
    // γραμμές πίνακα: η παράγραφος-σημάδι στο πρώτο κελί αφαιρείται
    for (let guard = 0; guard < 5000; guard++) {
      const m = docX.match(RUN('TR')); if (!m) break; const r = revs[+m[1]] || {};
      const at = m.index; const pStart = Math.max(docX.lastIndexOf('<w:p>', at), docX.lastIndexOf('<w:p ', at)); const pEnd = docX.indexOf('</w:p>', at) + 6;
      docX = docX.slice(0, pStart) + docX.slice(pEnd);
      const trStart = Math.max(docX.lastIndexOf('<w:tr>', pStart), docX.lastIndexOf('<w:tr ', pStart)); const head = docX.slice(trStart, docX.indexOf('>', trStart) + 1);
      let after = docX.slice(trStart + head.length);
      if (after.startsWith('<w:trPr>')) after = after.replace('</w:trPr>', revTag(r) + '</w:trPr>'); else after = `<w:trPr>${revTag(r)}</w:trPr>` + after;
      docX = docX.slice(0, trStart) + head + after;
    }
    zip.file('word/document.xml', docX);
  }
  // επαναλαμβανόμενες ενότητες → w:sdt με w15:repeatingSection / w15:repeatingSectionItem
  if (repeats?.length) {
    let docX = await zip.file('word/document.xml').async('string');
    const escA = (t) => String(t || '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
    const para = (tok) => new RegExp('<w:p(?: [^>]*)?>(?:(?!</w:p>).)*?<w:t(?: [^>]*)?>\u2060' + tok + '\u2060</w:t>(?:(?!</w:p>).)*?</w:p>', 's');
    const item = '<w:sdt><w:sdtPr><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>'; const end = '</w:sdtContent></w:sdt>';
    let id = 70000;
    for (let guard = 0; guard < 2000; guard++) {
      const m = docX.match(new RegExp('<w:p(?: [^>]*)?>(?:(?!</w:p>).)*?<w:t(?: [^>]*)?>\u2060RS(\\d+)\u2060</w:t>(?:(?!</w:p>).)*?</w:p>', 's')); if (!m) break;
      const r = repeats[+m[1]] || {};
      docX = docX.replace(m[0], `<w:sdt><w:sdtPr>${r.title ? `<w:alias w:val="${escA(r.title)}"/>` : ''}${r.tag ? `<w:tag w:val="${escA(r.tag)}"/>` : ''}<w:id w:val="${id++}"/>${r.plain ? '<w:richText/>' : '<w15:repeatingSection/>'}</w:sdtPr><w:sdtContent>${r.plain ? '' : item}`);
    }
    docX = docX.replace(new RegExp(para('RI').source, 'gs'), end + item).replace(new RegExp(para('RE').source, 'gs'), end + end).replace(new RegExp(para('RP').source, 'gs'), end);
    if (!/xmlns:w15=/.test(docX.slice(0, 4000))) docX = docX.replace('<w:document ', '<w:document xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ');
    zip.file('word/document.xml', docX);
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
  // πηγές βιβλιογραφίας όπως τις αποθηκεύει το Word (customXml, b:Sources) ώστε να εμφανίζονται στη Διαχείριση πηγών του Word
  if (sources && sources.length) {
    const B = 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography';
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><b:Sources SelectedStyle="" xmlns:b="${B}" xmlns="${B}">${sourcesToBXml(sources)}</b:Sources>`;
    const n = Object.keys(zip.files).filter((p) => /^customXml\/item\d+\.xml$/.test(p)).length + 1;
    zip.file(`customXml/item${n}.xml`, xml);
    zip.file(`customXml/itemProps${n}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="no"?><ds:datastoreItem ds:itemID="{${crypto.randomUUID?.().toUpperCase() || '11111111-1111-1111-1111-111111111111'}}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${B}"/></ds:schemaRefs></ds:datastoreItem>`);
    zip.file(`customXml/_rels/item${n}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps${n}.xml"/></Relationships>`);
    let ct = await zip.file('[Content_Types].xml').async('string');
    ct = ct.replace('</Types>', `<Override PartName="/customXml/itemProps${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>`);
    zip.file('[Content_Types].xml', ct);
    const dr = 'word/_rels/document.xml.rels';
    if (zip.file(dr)) { let r = await zip.file(dr).async('string'); r = r.replace('</Relationships>', `<Relationship Id="rIdBibSrc${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item${n}.xml"/></Relationships>`); zip.file(dr, r); }
  }
  // ρυθμίσεις του DOC που δεν έχουν αντίστοιχο στο Word (θέμα, πηγές, σημειώσεις, λεζάντες…): το Word τις αγνοεί
  if (docState) {
    zip.file('docProps/doc-state.json', JSON.stringify(docState));
    let ct = await zip.file('[Content_Types].xml').async('string');
    if (!/Extension="json"/.test(ct)) ct = ct.replace('<Default ', '<Default Extension="json" ContentType="application/json"/><Default ');
    zip.file('[Content_Types].xml', ct);
  }
  if (oles?.length) {
    const escA = (t) => String(t || '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
    let docX = await zip.file('word/document.xml').async('string'); const relP = 'word/_rels/document.xml.rels'; let rels = await zip.file(relP).async('string'); let ct = await zip.file('[Content_Types].xml').async('string');
    const CT = { xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', bin: 'application/vnd.openxmlformats-officedocument.oleObject', xls: 'application/vnd.ms-excel', doc: 'application/msword', ppt: 'application/vnd.ms-powerpoint', png: 'image/png', jpg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', emf: 'image/x-emf', wmf: 'image/x-wmf' };
    const addDefault = (ext) => { if (!new RegExp(`Extension="${ext}"`, 'i').test(ct) && CT[ext]) ct = ct.replace('</Types>', `<Default Extension="${ext}" ContentType="${CT[ext]}"/></Types>`); };
    if (!/xmlns:v=/.test(docX)) docX = docX.replace('<w:document ', '<w:document xmlns:v="urn:schemas-microsoft-com:vml" ');
    if (!/xmlns:o=/.test(docX)) docX = docX.replace('<w:document ', '<w:document xmlns:o="urn:schemas-microsoft-com:office:office" ');
    const b64ToBytes = (b) => Uint8Array.from(atob(b), (c) => c.charCodeAt(0));
    oles.forEach((o, i) => {
      const name0 = o.ole.name || 'oleObject' + (i + 1) + '.bin'; const ext = (name0.split('.').pop() || 'bin').toLowerCase(); const name = `doc_ole${i + 1}_${name0.replace(/[^\w.-]/g, '_')}`;
      zip.file('word/embeddings/' + name, b64ToBytes(o.ole.b64)); zip.file(`word/media/doc_oleprev${i + 1}.${o.prevType}`, o.prev);
      addDefault(ext); addDefault(o.prevType);
      const pkg = ['xlsx', 'xlsm', 'docx', 'docm', 'pptx', 'pptm'].includes(ext);
      rels = rels.replace('</Relationships>', `<Relationship Id="rIdDocOle${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${pkg ? 'package' : 'oleObject'}" Target="embeddings/${name}"/><Relationship Id="rIdDocOleP${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/doc_oleprev${i + 1}.${o.prevType}"/></Relationships>`);
      const run = `<w:r><w:object w:dxaOrig="${Math.round(o.w * 15)}" w:dyaOrig="${Math.round(o.h * 15)}"><v:shape id="_x0000_iDOC${i}" type="#_x0000_t75" style="width:${(o.w * 0.75).toFixed(2)}pt;height:${(o.h * 0.75).toFixed(2)}pt" o:ole=""><v:imagedata r:id="rIdDocOleP${i}" o:title=""/></v:shape><o:OLEObject Type="Embed" ProgID="${escA(o.ole.progId || 'Package')}" ShapeID="_x0000_iDOC${i}" DrawAspect="Content" ObjectID="_${1700000000 + i}" r:id="rIdDocOle${i}"/></w:object></w:r>`;
      docX = docX.replace(new RegExp(`<w:r>(?:(?!<w:r>).)*?\u2060OL${i}\u2060(?:(?!<w:r>).)*?</w:r>`, 's'), run);
    });
    zip.file('word/document.xml', docX); zip.file(relP, rels); zip.file('[Content_Types].xml', ct);
  }
  if (axs?.length) await writeActiveX(zip, axs);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** Προεπισκόπηση (PNG) στοιχείου ActiveX: το Word τη δείχνει μέχρι να σχεδιάσει το ίδιο το στοιχείο. */
async function axPreview(ctl, w, h) {
  try {
    const c = document.createElement('canvas'); const k = 2; c.width = w * k; c.height = h * k; const g = c.getContext('2d'); g.scale(k, k);
    const p = ctl.props || {}; g.fillStyle = '#ffffff'; g.fillRect(0, 0, w, h); g.fillStyle = '#000'; g.strokeStyle = '#7a7a7a'; g.font = '11px "Segoe UI", Tahoma, sans-serif'; g.textBaseline = 'middle';
    const cap = p.caption || ''; const val = p.value || '';
    if (ctl.kind === 'checkbox' || ctl.kind === 'option') { const s = 13; const y = (h - s) / 2; if (ctl.kind === 'checkbox') { g.strokeRect(2.5, y + 0.5, s, s); if (val === '1') { g.beginPath(); g.moveTo(5, y + 7); g.lineTo(8, y + 10); g.lineTo(13, y + 4); g.lineWidth = 1.8; g.stroke(); g.lineWidth = 1; } } else { g.beginPath(); g.arc(9, h / 2, 6.5, 0, 7); g.stroke(); if (val === '1') { g.beginPath(); g.arc(9, h / 2, 3, 0, 7); g.fill(); } } g.fillText(cap, 20, h / 2); }
    else if (ctl.kind === 'button' || ctl.kind === 'toggle') { g.fillStyle = val === '1' ? '#d0d0d0' : '#ececec'; g.fillRect(0, 0, w, h); g.strokeRect(0.5, 0.5, w - 1, h - 1); g.fillStyle = '#000'; g.textAlign = 'center'; g.fillText(cap, w / 2, h / 2); }
    else if (ctl.kind === 'label') g.fillText(cap, 2, h / 2);
    else { g.strokeRect(0.5, 0.5, w - 1, h - 1); g.fillText(String(val).split('\n')[0], 4, Math.min(h / 2, 10)); if (ctl.kind === 'combobox') { g.fillStyle = '#e6e6e6'; g.fillRect(w - 16, 1, 15, h - 2); g.fillStyle = '#000'; g.beginPath(); g.moveTo(w - 12, h / 2 - 2); g.lineTo(w - 4, h / 2 - 2); g.lineTo(w - 8, h / 2 + 2); g.fill(); } }
    const b = await new Promise((r) => c.toBlob(r, 'image/png')); return new Uint8Array(await b.arrayBuffer());
  } catch { return null; }
}
async function writeActiveX(zip, axs) {
  const AX = await import('./activex.js');
  let docX = await zip.file('word/document.xml').async('string'); const relP = 'word/_rels/document.xml.rels'; let rels = await zip.file(relP).async('string'); let ct = await zip.file('[Content_Types].xml').async('string');
  if (!/xmlns:v=/.test(docX)) docX = docX.replace('<w:document ', '<w:document xmlns:v="urn:schemas-microsoft-com:vml" ');
  if (!/xmlns:o=/.test(docX)) docX = docX.replace('<w:document ', '<w:document xmlns:o="urn:schemas-microsoft-com:office:office" ');
  if (!/Extension="png"/i.test(ct)) ct = ct.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>');
  const b64ToBytes = (b) => Uint8Array.from(atob(b), (c) => c.charCodeAt(0)); const escA = (t) => String(t || '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
  for (let i = 0; i < axs.length; i++) {
    const ctl = axs[i]; const n = i + 1; const p = ctl.props || {};
    const w = p.width ? AX.himToPx(p.width) : 96; const h = p.height ? AX.himToPx(p.height) : 24;
    let xml; let bin;
    if (ctl.kind === 'unknown' && ctl.raw?.xml) { xml = ctl.raw.xml.replace(/r:id="[^"]+"/, 'r:id="rId1"'); bin = ctl.raw.bin ? b64ToBytes(ctl.raw.bin) : null; }
    else { xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<ax:ocx ax:classid="{${AX.KIND_CLSID[ctl.kind] || ctl.clsid}}" ax:persistence="persistStorage" r:id="rId1" xmlns:ax="http://schemas.microsoft.com/office/2006/activeX" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>`; bin = AX.buildBin(ctl, (ctl.keep || []).map((k) => ({ name: k.name, data: Uint8Array.from(k.data) }))); }
    zip.file(`word/activeX/docAx${n}.xml`, xml);
    if (bin) { zip.file(`word/activeX/docAx${n}.bin`, bin); zip.file(`word/activeX/_rels/docAx${n}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary" Target="docAx${n}.bin"/></Relationships>`); }
    ct = ct.replace('</Types>', `<Override PartName="/word/activeX/docAx${n}.xml" ContentType="application/vnd.ms-office.activeX+xml"/>${bin ? `<Override PartName="/word/activeX/docAx${n}.bin" ContentType="application/vnd.ms-office.activeX"/>` : ''}</Types>`);
    let prev = ctl.preview?.startsWith('data:image/png;base64,') ? b64ToBytes(ctl.preview.split(',')[1]) : await axPreview(ctl, w, h);
    if (prev) zip.file(`word/media/docAxPrev${n}.png`, prev);
    rels = rels.replace('</Relationships>', `<Relationship Id="rIdDocAx${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/control" Target="activeX/docAx${n}.xml"/>${prev ? `<Relationship Id="rIdDocAxP${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/docAxPrev${n}.png"/>` : ''}</Relationships>`);
    const run = `<w:r><w:object w:dxaOrig="${Math.round(w * 15)}" w:dyaOrig="${Math.round(h * 15)}"><v:shape id="_x0000_iDOCAX${n}" type="#_x0000_t75" style="width:${(w * 0.75).toFixed(2)}pt;height:${(h * 0.75).toFixed(2)}pt" o:ole="">${prev ? `<v:imagedata r:id="rIdDocAxP${n}" o:title=""/>` : ''}</v:shape><w:control r:id="rIdDocAx${n}" w:name="${escA(ctl.name)}" w:shapeid="_x0000_iDOCAX${n}"/></w:object></w:r>`;
    docX = docX.replace(new RegExp(`<w:r>(?:(?!<w:r>).)*?\u2060AX${i}\u2060(?:(?!<w:r>).)*?</w:r>`, 's'), run);
  }
  zip.file('word/document.xml', docX); zip.file(relP, rels); zip.file('[Content_Types].xml', ct);
}

/** Διαβάζει τις ιδιότητες από ένα .docx. */
export async function readDocProps(zip) {
  const read = async (p) => (zip.file(p) ? zip.file(p).async('string') : null);
  const parse = (x) => new DOMParser().parseFromString(x, 'application/xml');
  const out = { props: {}, stats: {}, customProps: [], paperSrc: null, docState: null };
  try { const js = await read('docProps/doc-state.json'); if (js) out.docState = JSON.parse(js); } catch { /* */ }
  // πηγές βιβλιογραφίας του Word (customXml/b:Sources)
  try {
    for (const p of Object.keys(zip.files).filter((f) => /^customXml\/item\d+\.xml$/.test(f))) {
      const xml = await read(p); if (!xml || !xml.includes('officeDocument/2006/bibliography')) continue;
      const d = parse(xml); const B = 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography';
      const T = { Book: 'book', BookSection: 'chapter', JournalArticle: 'article', ArticleInAPeriodical: 'journal', ConferenceProceedings: 'conference', Report: 'report', InternetSite: 'web', DocumentFromInternetSite: 'webdoc', Film: 'film', Patent: 'patent', Interview: 'interview', Case: 'legal', Misc: 'misc' };
      const F = { Title: 'title', Year: 'year', City: 'city', Publisher: 'publisher', JournalName: 'journal', Volume: 'volume', Issue: 'issue', Pages: 'pagesRange', Edition: 'edition', URL: 'url', DOI: 'doi', StandardNumber: 'isbn', Month: 'month', Day: 'day', Institution: 'institution', ConferenceName: 'conference', PatentNumber: 'number', CountryRegion: 'country', PeriodicalTitle: 'journal', BookTitle: 'journal' };
      out.sources = [...d.getElementsByTagNameNS(B, 'Source')].map((src) => {
        const g = (n) => src.getElementsByTagNameNS(B, n)[0]?.textContent || '';
        const o = { id: g('Tag'), type: T[g('SourceType')] || 'book' };
        for (const [tag, k] of Object.entries(F)) { const v = [...src.children].find((c) => c.localName === tag)?.textContent; if (v) o[k] = v; }
        const auth = [...src.getElementsByTagNameNS(B, 'Author')].find((a) => a.parentElement?.localName === 'Author');
        const persons = auth ? [...auth.getElementsByTagNameNS(B, 'Person')].map((pp) => { const last = pp.getElementsByTagNameNS(B, 'Last')[0]?.textContent || ''; const first = pp.getElementsByTagNameNS(B, 'First')[0]?.textContent || ''; return first ? `${last}, ${first}` : last; }) : [];
        const corp = auth?.getElementsByTagNameNS(B, 'Corporate')[0]?.textContent;
        if (persons.length || corp) o.author = persons.length ? persons.join('; ') : corp;
        return o;
      }).filter((x) => x.id);
    }
  } catch { /* */ }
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

/** Πηγές του DOC → στοιχεία <b:Source> του Word (χωρίς δήλωση namespace· ο καλών ορίζει το b:). */
export function sourcesToBXml(sources, { guid = true } = {}) {
  const T = { book: 'Book', chapter: 'BookSection', article: 'JournalArticle', journal: 'ArticleInAPeriodical', conference: 'ConferenceProceedings', report: 'Report', web: 'InternetSite', webdoc: 'DocumentFromInternetSite', thesis: 'Report', film: 'Film', patent: 'Patent', interview: 'Interview', legal: 'Case', misc: 'Misc' };
  const x = (v) => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const people = (au) => String(au || '').split(';').map((p) => p.trim()).filter(Boolean).map((p) => { const [last, first] = p.includes(',') ? p.split(',').map((y) => y.trim()) : [p.split(' ').pop(), p.split(' ').slice(0, -1).join(' ')]; return `<b:Person><b:Last>${x(last)}</b:Last>${first ? `<b:First>${x(first)}</b:First>` : ''}</b:Person>`; }).join('');
  const F = { title: 'Title', year: 'Year', city: 'City', publisher: 'Publisher', journal: 'JournalName', volume: 'Volume', issue: 'Issue', pagesRange: 'Pages', edition: 'Edition', url: 'URL', doi: 'DOI', isbn: 'StandardNumber', month: 'Month', day: 'Day', institution: 'Institution', conference: 'ConferenceName', number: 'PatentNumber', country: 'CountryRegion' };
  return sources.map((s) => `<b:Source><b:Tag>${x(s.id || '')}</b:Tag><b:SourceType>${T[s.type] || 'Book'}</b:SourceType>${guid ? `<b:Guid>{${(globalThis.crypto?.randomUUID?.() || '00000000-0000-0000-0000-000000000000').toUpperCase()}}</b:Guid>` : ''}${s.author ? `<b:Author><b:Author><b:NameList>${people(s.author)}</b:NameList></b:Author></b:Author>` : ''}${Object.entries(F).filter(([k]) => s[k]).map(([k, tag]) => `<b:${tag}>${x(s[k])}</b:${tag}>`).join('')}<b:LCID>${s.lang === 'en' ? 1033 : 1032}</b:LCID></b:Source>`).join('');
}
