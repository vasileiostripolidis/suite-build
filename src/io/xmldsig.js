// Ψηφιακές υπογραφές εγγράφων Office (XML-DSig + XAdES, όπως τις φτιάχνει και τις ελέγχει το Word):
// δημιουργία της υπογραφής _xmlsignatures/sig1.xml με τα αντικείμενα idPackageObject, idOfficeObject
// (SignatureInfoV1) και SignedProperties, και πλήρης έλεγχος (ψηφία κάθε μέρους + κρυπτογραφική υπογραφή).
// Η ίδια η υπογραφή (ιδιωτικό κλειδί) γίνεται από τα Windows με το πιστοποιητικό του χρήστη.
import JSZip from 'jszip';

const DS = 'http://www.w3.org/2000/09/xmldsig#';
const C14N = 'http://www.w3.org/TR/2001/REC-xml-c14n-20010315';
const SHA256 = 'http://www.w3.org/2001/04/xmlenc#sha256';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MDSSI = 'http://schemas.openxmlformats.org/package/2006/digital-signature';
const XADES = 'http://uri.etsi.org/01903/v1.3.2#';
const RT = 'http://schemas.openxmlformats.org/package/2006/RelationshipTransform';
const ORIGIN_T = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin';
const SIG_T = 'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature';
// σχέσεις που δεν υπογράφονται (όπως στο Word): ιδιότητες εγγράφου, μικρογραφία, υπογραφές
const SKIP_REL = /\/(core-properties|metadata\/core-properties|extended-properties|custom-properties|metadata\/thumbnail|digital-signature\/origin|customXml)$/;
const SKIP_PART = /^(\[Content_Types\]\.xml|_xmlsignatures\/|docProps\/|customXml\/)/;

const b64 = (u8) => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (s) => Uint8Array.from(atob(s.replace(/\s+/g, '')), (c) => c.charCodeAt(0));
const utf8 = (s) => new TextEncoder().encode(s);
const sha256 = async (u8) => new Uint8Array(await crypto.subtle.digest('SHA-256', u8));
const escT = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r/g, '&#xD;');
const escA = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;').replace(/\t/g, '&#x9;').replace(/\n/g, '&#xA;').replace(/\r/g, '&#xD;');

/* ---------- ελάχιστο ASN.1/DER για το πιστοποιητικό ---------- */
function der(u8, o = 0) {
  const tag = u8[o]; let len = u8[o + 1]; let h = 2;
  if (len & 0x80) { const n = len & 0x7f; len = 0; for (let i = 0; i < n; i++) len = len * 256 + u8[o + 2 + i]; h = 2 + n; }
  return { tag, start: o, hdr: h, len, end: o + h + len, body: u8.subarray(o + h, o + h + len) };
}
const kids = (u8, n) => { const out = []; let o = n.start + n.hdr; while (o < n.end) { const k = der(u8, o); out.push(k); o = k.end; } return out; };
const OIDS = { '2.5.4.3': 'CN', '2.5.4.6': 'C', '2.5.4.7': 'L', '2.5.4.8': 'S', '2.5.4.10': 'O', '2.5.4.11': 'OU', '1.2.840.113549.1.9.1': 'E', '2.5.4.5': 'SERIALNUMBER', '2.5.4.42': 'G', '2.5.4.4': 'SN' };
function oid(b) { const p = [Math.floor(b[0] / 40), b[0] % 40]; let v = 0; for (let i = 1; i < b.length; i++) { v = v * 128 + (b[i] & 0x7f); if (!(b[i] & 0x80)) { p.push(v); v = 0; } } return p.join('.'); }
function nameStr(u8, n) {
  const parts = [];
  for (const set of kids(u8, n)) for (const atv of kids(u8, set)) { const [o, v] = kids(u8, atv); const k = OIDS[oid(o.body)] || 'OID.' + oid(o.body); const val = v.tag === 0x1e ? new TextDecoder('utf-16be').decode(v.body) : new TextDecoder().decode(v.body); parts.push(`${k}=${/[,+"\\<>;]/.test(val) ? `"${val.replace(/"/g, '""')}"` : val}`); }
  return parts.reverse().join(', ');
}
export function certInfo(certDer) {
  const c = der(certDer); const [tbs, algo] = kids(certDer, c); let t = kids(certDer, tbs); if (t[0].tag === 0xa0) t = t.slice(1);
  const serial = t[0].body; let big = 0n; for (const x of serial) big = big * 256n + BigInt(x);
  const spki = certDer.subarray(t[5].start, t[5].end);
  const keyAlgo = oid(kids(certDer, kids(certDer, t[5])[0])[0].body);
  const curveOid = kids(certDer, kids(certDer, t[5])[0])[1]?.tag === 0x06 ? oid(kids(certDer, kids(certDer, t[5])[0])[1].body) : null;
  void algo;
  return { serial: big.toString(), issuer: nameStr(certDer, t[2]), subject: nameStr(certDer, t[4]), spki, keyAlgo, curve: { '1.2.840.10045.3.1.7': 'P-256', '1.3.132.0.34': 'P-384', '1.3.132.0.35': 'P-521' }[curveOid] || null };
}
const isEc = (info) => info.keyAlgo === '1.2.840.10045.2.1';

/* ---------- κανονικοποίηση (C14N 1.0, χωρίς σχόλια) για επαλήθευση ---------- */
export function c14n(el) {
  const inScope = (e) => { const m = new Map(); const chain = []; for (let x = e; x && x.nodeType === 1; x = x.parentNode) chain.unshift(x); for (const x of chain) for (const a of x.attributes) { if (a.name === 'xmlns') m.set('', a.value); else if (a.name.startsWith('xmlns:')) m.set(a.name.slice(6), a.value); } return m; };
  const out = [];
  const walk = (e, rendered) => {
    const ns = new Map(rendered); const decl = [];
    const scope = e === el ? inScope(e) : null;
    const local = new Map(); for (const a of e.attributes) { if (a.name === 'xmlns') local.set('', a.value); else if (a.name.startsWith('xmlns:')) local.set(a.name.slice(6), a.value); }
    const cand = scope || local;
    for (const [p, uri] of cand) { if (p === 'xml') continue; if (p === '' && uri === '' && !rendered.has('')) continue; if (rendered.get(p) !== uri) { decl.push([p, uri]); ns.set(p, uri); } }
    decl.sort((a, b) => (a[0] === '' ? -1 : b[0] === '' ? 1 : a[0] < b[0] ? -1 : 1));
    const attrs = [...e.attributes].filter((a) => a.name !== 'xmlns' && !a.name.startsWith('xmlns:')).map((a) => ({ uri: a.namespaceURI || '', local: a.localName, name: a.name, value: a.value }));
    attrs.sort((a, b) => (a.uri === b.uri ? (a.local < b.local ? -1 : a.local > b.local ? 1 : 0) : a.uri < b.uri ? -1 : 1));
    out.push('<' + e.tagName); for (const [p, u] of decl) out.push(` ${p ? 'xmlns:' + p : 'xmlns'}="${escA(u)}"`); for (const a of attrs) out.push(` ${a.name}="${escA(a.value)}"`); out.push('>');
    for (const c of e.childNodes) { if (c.nodeType === 1) walk(c, ns); else if (c.nodeType === 3 || c.nodeType === 4) out.push(escT(c.nodeValue)); }
    out.push(`</${e.tagName}>`);
  };
  walk(el, new Map());
  return out.join('');
}
/** Μετασχηματισμός σχέσεων OPC: μόνο οι επιλεγμένες, ταξινομημένες, σε κανονική μορφή. */
function relTransform(relsXml, ids) {
  const d = new DOMParser().parseFromString(relsXml, 'application/xml');
  const rels = [...d.getElementsByTagNameNS(RELS_NS, 'Relationship')].filter((r) => ids.includes(r.getAttribute('Id'))).sort((a, b) => (a.getAttribute('Id') < b.getAttribute('Id') ? -1 : 1));
  return `<Relationships xmlns="${RELS_NS}">${rels.map((r) => `<Relationship Id="${escA(r.getAttribute('Id'))}" Target="${escA(r.getAttribute('Target'))}" TargetMode="${escA(r.getAttribute('TargetMode') || 'Internal')}" Type="${escA(r.getAttribute('Type'))}"></Relationship>`).join('')}</Relationships>`;
}
async function contentTypes(zip) {
  const x = await zip.file('[Content_Types].xml').async('string'); const d = new DOMParser().parseFromString(x, 'application/xml');
  const def = {}; const ov = {};
  for (const e of d.getElementsByTagName('Default')) def[e.getAttribute('Extension').toLowerCase()] = e.getAttribute('ContentType');
  for (const e of d.getElementsByTagName('Override')) ov[e.getAttribute('PartName')] = e.getAttribute('ContentType');
  return (part) => ov['/' + part] || def[part.split('.').pop().toLowerCase()] || 'application/octet-stream';
}

/**
 * Υπογραφή .docx με τρόπο συμβατό με το Word.
 * @param bytes  το αρχείο
 * @param certDer  το πιστοποιητικό (DER)
 * @param signFn  async (Uint8Array δεδομένα) => Uint8Array υπογραφή (RSA PKCS#1 v1.5 ή ECDSA P1363, SHA-256)
 */
export async function signOffice(bytes, certDer, signFn, { purpose = '', sigLine = null } = {}) {
  const zip = await JSZip.loadAsync(bytes);
  // αφαίρεση προηγούμενων υπογραφών (μία υπογραφή ανά πακέτο, όπως συνήθως)
  for (const f of Object.keys(zip.files)) if (f.startsWith('_xmlsignatures/')) zip.remove(f);
  let rootRels = await zip.file('_rels/.rels').async('string');
  rootRels = rootRels.replace(/<Relationship [^>]*digital-signature\/origin"[^>]*\/>/g, '');
  rootRels = rootRels.replace('</Relationships>', `<Relationship Id="rIdDocSigOrigin" Type="${ORIGIN_T}" Target="_xmlsignatures/origin.sigs"/></Relationships>`);
  zip.file('_rels/.rels', rootRels);
  let ct = await zip.file('[Content_Types].xml').async('string');
  if (!/Extension="sigs"/.test(ct)) ct = ct.replace('</Types>', '<Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/></Types>');
  ct = ct.replace(/<Override PartName="\/_xmlsignatures\/[^"]*"[^>]*\/>/g, '').replace('</Types>', '<Override PartName="/_xmlsignatures/sig1.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/></Types>');
  zip.file('[Content_Types].xml', ct);
  zip.file('_xmlsignatures/origin.sigs', '');
  zip.file('_xmlsignatures/_rels/origin.sigs.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="${SIG_T}" Target="sig1.xml"/></Relationships>`);
  const typeOf = await contentTypes(zip);

  // αναφορές του manifest: σχέσεις (με μετασχηματισμό) και μέρη
  const refs = [];
  const files = Object.keys(zip.files).filter((f) => !zip.files[f].dir).sort();
  for (const f of files) {
    if (SKIP_PART.test(f) && !f.startsWith('_rels/')) continue;
    if (f.endsWith('.rels')) {
      if (f.startsWith('_xmlsignatures/')) continue;
      const xml = await zip.file(f).async('string'); const d = new DOMParser().parseFromString(xml, 'application/xml');
      const ids = [...d.getElementsByTagNameNS(RELS_NS, 'Relationship')].filter((r) => !SKIP_REL.test(r.getAttribute('Type'))).map((r) => r.getAttribute('Id'));
      if (!ids.length) continue;
      const canon = relTransform(xml, ids);
      refs.push(`<Reference URI="/${f}?ContentType=application/vnd.openxmlformats-package.relationships+xml"><Transforms><Transform Algorithm="${RT}">${ids.sort().map((id) => `<mdssi:RelationshipReference xmlns:mdssi="${MDSSI}" SourceId="${escA(id)}"></mdssi:RelationshipReference>`).join('')}</Transform><Transform Algorithm="${C14N}"></Transform></Transforms><DigestMethod Algorithm="${SHA256}"></DigestMethod><DigestValue>${b64(await sha256(utf8(canon)))}</DigestValue></Reference>`);
      continue;
    }
    const data = await zip.file(f).async('uint8array');
    refs.push(`<Reference URI="/${escA(f)}?ContentType=${escA(typeOf(f))}"><DigestMethod Algorithm="${SHA256}"></DigestMethod><DigestValue>${b64(await sha256(data))}</DigestValue></Reference>`);
  }
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const pkgObj = `<Manifest>${refs.join('')}</Manifest><SignatureProperties><SignatureProperty Id="idSignatureTime" Target="#idPackageSignature"><mdssi:SignatureTime xmlns:mdssi="${MDSSI}"><mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format><mdssi:Value>${now}</mdssi:Value></mdssi:SignatureTime></SignatureProperty></SignatureProperties>`;
  const office = `<SignatureProperties><SignatureProperty Id="idOfficeV1Details" Target="#idPackageSignature"><SignatureInfoV1 xmlns="http://schemas.microsoft.com/office/2006/digsig"><SetupID>${escT(sigLine?.id || '')}</SetupID><SignatureText>${escT(sigLine?.text || '')}</SignatureText><SignatureImage></SignatureImage><SignatureComments>${escT(purpose)}</SignatureComments><WindowsVersion>10.0</WindowsVersion><OfficeVersion>16.0</OfficeVersion><ApplicationVersion>16.0</ApplicationVersion><Monitors>1</Monitors><HorizontalResolution>1920</HorizontalResolution><VerticalResolution>1080</VerticalResolution><ColorDepth>32</ColorDepth><SignatureProviderId>{00000000-0000-0000-0000-000000000000}</SignatureProviderId><SignatureProviderUrl></SignatureProviderUrl><SignatureProviderDetails>9</SignatureProviderDetails><SignatureType>${sigLine ? 2 : 1}</SignatureType></SignatureInfoV1></SignatureProperty></SignatureProperties>`;
  const ci = certInfo(certDer);
  const signedProps = `<xd:SignedSignatureProperties><xd:SigningTime>${now}</xd:SigningTime><xd:SigningCertificate><xd:Cert><xd:CertDigest><DigestMethod Algorithm="${SHA256}"></DigestMethod><DigestValue>${b64(await sha256(certDer))}</DigestValue></xd:CertDigest><xd:IssuerSerial><X509IssuerName>${escT(ci.issuer)}</X509IssuerName><X509SerialNumber>${ci.serial}</X509SerialNumber></xd:IssuerSerial></xd:Cert></xd:SigningCertificate><xd:SignaturePolicyIdentifier><xd:SignaturePolicyImplied></xd:SignaturePolicyImplied></xd:SignaturePolicyIdentifier></xd:SignedSignatureProperties>${purpose ? `<xd:SignedDataObjectProperties><xd:CommitmentTypeIndication><xd:CommitmentTypeId><xd:Identifier>http://uri.etsi.org/01903/v1.2.2#ProofOfApproval</xd:Identifier><xd:Description>${escT(purpose)}</xd:Description></xd:CommitmentTypeId><xd:AllSignedDataObjects></xd:AllSignedDataObjects><xd:CommitmentTypeQualifiers><xd:CommitmentTypeQualifier>${escT(purpose)}</xd:CommitmentTypeQualifier></xd:CommitmentTypeQualifiers></xd:CommitmentTypeIndication></xd:SignedDataObjectProperties>` : ''}`;
  // κανονικές μορφές (τα εξωτερικά namespaces εμφανίζονται στο πρώτο στοιχείο)
  const pkgCanon = `<Object xmlns="${DS}" Id="idPackageObject">${pkgObj}</Object>`;
  const offCanon = `<Object xmlns="${DS}" Id="idOfficeObject">${office}</Object>`;
  const spCanon = `<xd:SignedProperties xmlns="${DS}" xmlns:xd="${XADES}" Id="idSignedProperties">${signedProps}</xd:SignedProperties>`;
  const ec = isEc(ci);
  const sigAlg = ec ? 'http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256' : 'http://www.w3.org/2001/04/xmldsig-more#rsa-sha256';
  const siInner = `<CanonicalizationMethod Algorithm="${C14N}"></CanonicalizationMethod><SignatureMethod Algorithm="${sigAlg}"></SignatureMethod><Reference Type="http://www.w3.org/2000/09/xmldsig#Object" URI="#idPackageObject"><DigestMethod Algorithm="${SHA256}"></DigestMethod><DigestValue>${b64(await sha256(utf8(pkgCanon)))}</DigestValue></Reference><Reference Type="http://www.w3.org/2000/09/xmldsig#Object" URI="#idOfficeObject"><DigestMethod Algorithm="${SHA256}"></DigestMethod><DigestValue>${b64(await sha256(utf8(offCanon)))}</DigestValue></Reference><Reference Type="http://uri.etsi.org/01903#SignedProperties" URI="#idSignedProperties"><Transforms><Transform Algorithm="${C14N}"></Transform></Transforms><DigestMethod Algorithm="${SHA256}"></DigestMethod><DigestValue>${b64(await sha256(utf8(spCanon)))}</DigestValue></Reference>`;
  const siCanon = `<SignedInfo xmlns="${DS}">${siInner}</SignedInfo>`;
  const sigVal = await signFn(utf8(siCanon));
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Signature xmlns="${DS}" Id="idPackageSignature"><SignedInfo>${siInner}</SignedInfo><SignatureValue>${b64(sigVal)}</SignatureValue><KeyInfo><X509Data><X509Certificate>${b64(certDer)}</X509Certificate></X509Data></KeyInfo><Object Id="idPackageObject">${pkgObj}</Object><Object Id="idOfficeObject">${office}</Object><Object><xd:QualifyingProperties xmlns:xd="${XADES}" Target="#idPackageSignature"><xd:SignedProperties Id="idSignedProperties">${signedProps}</xd:SignedProperties></xd:QualifyingProperties></Object></Signature>`;
  zip.file('_xmlsignatures/sig1.xml', xml);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** Έλεγχος όλων των υπογραφών ενός .docx (και όσων έφτιαξε το Word). */
export async function verifyOffice(bytes) {
  const zip = await JSZip.loadAsync(bytes); const out = [];
  const sigFiles = Object.keys(zip.files).filter((f) => /^_xmlsignatures\/[^/]+\.xml$/i.test(f));
  for (const sf of sigFiles) {
    const res = { file: sf, valid: false, problems: [] };
    try {
      const xml = await zip.file(sf).async('string'); const d = new DOMParser().parseFromString(xml, 'application/xml');
      const byId = (id) => [...d.getElementsByTagName('*')].find((e) => e.getAttribute('Id') === id);
      const certB64 = d.getElementsByTagNameNS(DS, 'X509Certificate')[0]?.textContent; const certDer = unb64(certB64 || '');
      const ci = certInfo(certDer); res.signer = (ci.subject.match(/CN=([^,]+)/) || [])[1] || ci.subject; res.issuer = ci.issuer;
      res.date = d.getElementsByTagNameNS(MDSSI, 'Value')[0]?.textContent || d.getElementsByTagNameNS(XADES, 'SigningTime')[0]?.textContent || '';
      res.purpose = [...d.getElementsByTagName('*')].find((e) => e.localName === 'SignatureComments')?.textContent || '';
      const typeOf = await contentTypes(zip);
      const dig = async (u8, alg) => new Uint8Array(await crypto.subtle.digest(/sha512/.test(alg) ? 'SHA-512' : /sha384/.test(alg) ? 'SHA-384' : /sha1|#sha1/.test(alg) && !/sha256/.test(alg) ? 'SHA-1' : 'SHA-256', u8));
      const checkRef = async (ref) => {
        const uri = ref.getAttribute('URI') || ''; const alg = ref.getElementsByTagNameNS(DS, 'DigestMethod')[0]?.getAttribute('Algorithm') || '';
        const want = ref.getElementsByTagNameNS(DS, 'DigestValue')[0]?.textContent.trim(); let data;
        if (uri.startsWith('#')) { const el = byId(uri.slice(1)); if (!el) return `λείπει το ${uri}`; data = utf8(c14n(el)); }
        else {
          const part = decodeURIComponent(uri.split('?')[0].replace(/^\//, '')); const f = zip.file(part) || zip.file(Object.keys(zip.files).find((k) => k.toLowerCase() === part.toLowerCase()));
          if (!f) return `λείπει το μέρος ${part}`;
          const tr = [...ref.getElementsByTagNameNS(DS, 'Transform')];
          if (tr.some((t) => t.getAttribute('Algorithm') === RT)) {
            const relT = tr.find((t) => t.getAttribute('Algorithm') === RT);
            const ids = [...relT.getElementsByTagNameNS(MDSSI, 'RelationshipReference')].map((x) => x.getAttribute('SourceId'));
            const types = [...relT.getElementsByTagNameNS(MDSSI, 'RelationshipsGroupReference')].map((x) => x.getAttribute('SourceType'));
            const rx = await f.async('string'); const rd = new DOMParser().parseFromString(rx, 'application/xml');
            const all = [...rd.getElementsByTagNameNS(RELS_NS, 'Relationship')].filter((r) => ids.includes(r.getAttribute('Id')) || types.includes(r.getAttribute('Type'))).map((r) => r.getAttribute('Id'));
            data = utf8(relTransform(rx, all));
            const notSigned = [...rd.getElementsByTagNameNS(RELS_NS, 'Relationship')].filter((r) => !all.includes(r.getAttribute('Id')) && !SKIP_REL.test(r.getAttribute('Type')) && !/digital-signature/.test(r.getAttribute('Type')));
            if (notSigned.length) { res.partial = true; (res.uncovered ||= []).push(...notSigned.map((r) => r.getAttribute('Target'))); }
          } else data = await f.async('uint8array');
          void typeOf;
        }
        const got = b64(await dig(data, alg));
        return got === want ? null : `τροποποιήθηκε: ${uri.split('?')[0] || uri}`;
      };
      const si = d.getElementsByTagNameNS(DS, 'SignedInfo')[0];
      for (const ref of si.getElementsByTagNameNS(DS, 'Reference')) { const p = await checkRef(ref); if (p) res.problems.push(p); }
      const man = byId('idPackageObject')?.getElementsByTagNameNS(DS, 'Manifest')[0];
      if (man) for (const ref of man.getElementsByTagNameNS(DS, 'Reference')) { const p = await checkRef(ref); if (p) res.problems.push(p); }
      // μέρη του πακέτου που δεν καλύπτει η υπογραφή (π.χ. προστέθηκαν μετά): «μερική» υπογραφή
      if (man) {
        const covered = new Set([...man.getElementsByTagNameNS(DS, 'Reference')].map((r) => decodeURIComponent((r.getAttribute('URI') || '').split('?')[0].replace(/^\//, '')).toLowerCase()));
        const extra = Object.keys(zip.files).filter((f) => !zip.files[f].dir && !SKIP_PART.test(f) && !covered.has(f.toLowerCase()) && !(f.endsWith('.rels') && !covered.has(f.toLowerCase()) && f.startsWith('_xmlsignatures')));
        const real = extra.filter((f) => !f.endsWith('.rels'));
        if (real.length) { res.partial = true; res.uncovered = real; }
      }
      // κρυπτογραφικός έλεγχος
      const sigAlg = si.getElementsByTagNameNS(DS, 'SignatureMethod')[0]?.getAttribute('Algorithm') || '';
      const sv = unb64(d.getElementsByTagNameNS(DS, 'SignatureValue')[0]?.textContent || '');
      const hash = /sha512/.test(sigAlg) ? 'SHA-512' : /sha384/.test(sigAlg) ? 'SHA-384' : /sha1$/.test(sigAlg) ? 'SHA-1' : 'SHA-256';
      const ec = isEc(ci);
      const key = await crypto.subtle.importKey('spki', ci.spki, ec ? { name: 'ECDSA', namedCurve: ci.curve || 'P-256' } : { name: 'RSASSA-PKCS1-v1_5', hash }, false, ['verify']);
      const ok = await crypto.subtle.verify(ec ? { name: 'ECDSA', hash } : { name: 'RSASSA-PKCS1-v1_5' }, key, sv, utf8(c14n(si)));
      if (!ok) res.problems.push('η κρυπτογραφική υπογραφή δεν επαληθεύεται');
      res.valid = !res.problems.length;
    } catch (e) { res.problems.push(String(e.message || e)); }
    out.push(res);
  }
  return out;
}
