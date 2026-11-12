// Σημειώσεις (comments + VML για την εμφάνιση στο Excel) και σχόλια με απαντήσεις (threadedComments + persons) σε .xlsx.
import { tag, esc, kids, kid, text, parseXML } from './xml.js';
import { key, keyRow, keyCol, colName, parseA1 } from '../engine/address.js';

const NSM = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NST = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
export const REL = { comments: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments', vml: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing', threaded: 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment', person: 'http://schemas.microsoft.com/office/2017/10/relationships/person' };
const guid = () => '{' + 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (ch) => { const v = Math.floor(Math.random() * 16); return (ch === 'x' ? v : (v & 3) | 8).toString(16).toUpperCase(); }) + '}';
const TC_TEXT = (cm) => `[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    ${cm.text}${(cm.replies || []).map((r) => `\nReply:\n    ${r.text}`).join('')}`;

/** Μέρη ενός φύλλου. persons: Map(όνομα → id) κοινό για όλο το βιβλίο. */
export function commentParts(sh, n, persons, ctl = null) {
  const list = [...(sh.comments || new Map())].filter(([, cm]) => cm && (cm.text || cm.replies?.length)).sort((a, b) => a[0] - b[0]);
  if (!list.length && !ctl) return null;
  const files = {}; const rels = []; const types = [];
  if (list.length) {
  // comments.xml (για τα σχόλια με απαντήσεις: συμβατό κείμενο και συγγραφέας «tc=…»)
  const authors = []; const aid = (a) => { let i = authors.indexOf(a); if (i < 0) { i = authors.length; authors.push(a); } return i; };
  const items = list.map(([k, cm]) => {
    const ref = `${colName(keyCol(k))}${keyRow(k) + 1}`;
    if (cm.type === 'thread') { cm.id ||= guid(); return `<comment ref="${ref}" authorId="${aid('tc=' + cm.id)}" shapeId="0"><text><t xml:space="preserve">${esc(TC_TEXT(cm))}</t></text></comment>`; }
    const a = cm.author || ''; return `<comment ref="${ref}" authorId="${aid(a)}" shapeId="0"><text>${a ? `<r><rPr><b/><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t xml:space="preserve">${esc(a)}:</t></r>` : ''}<r><rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t xml:space="preserve">${esc((a ? '\n' : '') + (cm.text || ''))}</t></r></text></comment>`;
  });
  files[`xl/comments${n}.xml`] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="${NSM}"><authors>${authors.map((a) => `<author>${esc(a)}</author>`).join('')}</authors><commentList>${items.join('')}</commentList></comments>`;
  rels.push({ id: 'rIdCm', type: REL.comments, target: `../comments${n}.xml` });
  types.push([`/xl/comments${n}.xml`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml']);
  }
  // VML: πλαίσια των σημειώσεων (θέση/ορατότητα) — χωρίς αυτό το Excel δεν τα δείχνει
  const shapes = list.map(([k, cm], i) => {
    const r = keyRow(k); const c = keyCol(k); const vis = cm.type === 'note' && cm.visible;
    return `<v:shape id="_x0000_s${1025 + i + n * 1024}" type="#_x0000_t202" style="position:absolute;margin-left:${(c + 1) * 48 + 11}pt;margin-top:${Math.max(1.5, r * 15 - 6)}pt;width:${Math.round((cm.w || 144) * 0.75)}pt;height:${Math.round((cm.h || 80) * 0.75)}pt;z-index:${i + 1};visibility:${vis ? 'visible' : 'hidden'}" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${Math.max(0, r - 1)}, 10, ${c + 3}, 15, ${r + 3}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column>${vis ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`;
  });
  files[`xl/drawings/vmlDrawing${n}.vml`] = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${n}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${ctl ? ctl.types : ''}${shapes.join('')}${ctl ? ctl.shapes : ''}</xml>`;
  rels.push({ id: 'rIdVml', type: REL.vml, target: `../drawings/vmlDrawing${n}.vml` });
  // σχόλια με απαντήσεις
  const threads = list.filter(([, cm]) => cm.type === 'thread');
  if (threads.length) {
    const pid = (name) => { if (!persons.has(name)) persons.set(name, guid()); return persons.get(name); };
    const dt = (d) => (d || new Date().toISOString()).replace(/Z$/, '').replace(/(\.\d{2})\d*$/, '$1') + (/\.\d+$/.test(d || '') ? '' : '.00');
    const tc = threads.flatMap(([k, cm]) => { const ref = `${colName(keyCol(k))}${keyRow(k) + 1}`; return [`<threadedComment ref="${ref}" dT="${dt(cm.date)}" personId="${pid(cm.author || 'Χρήστης')}" id="${cm.id}"${cm.done ? ' done="1"' : ''}><text>${esc(cm.text)}</text></threadedComment>`, ...(cm.replies || []).map((rp) => `<threadedComment ref="${ref}" dT="${dt(rp.date)}" personId="${pid(rp.author || 'Χρήστης')}" id="${rp.id || (rp.id = guid())}" parentId="${cm.id}"><text>${esc(rp.text)}</text></threadedComment>`)]; });
    files[`xl/threadedComments/threadedComment${n}.xml`] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<ThreadedComments xmlns="${NST}" xmlns:x="${NSM}">${tc.join('')}</ThreadedComments>`;
    rels.push({ id: 'rIdTc', type: REL.threaded, target: `../threadedComments/threadedComment${n}.xml` });
    types.push([`/xl/threadedComments/threadedComment${n}.xml`, 'application/vnd.ms-excel.threadedcomments+xml']);
  }
  return { files, rels, types };
}
export const personsXml = (persons) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<personList xmlns="${NST}" xmlns:x="${NSM}">${[...persons].map(([name, id]) => `<person displayName="${esc(name)}" id="${id}" userId="${esc(name)}" providerId="None"/>`).join('')}</personList>`;

/** Ανάγνωση: get(διαδρομή), srels (σχέσεις φύλλου), persons: Map(id → όνομα) */
export function readComments(get, srels, persons) {
  const out = new Map();
  const cRel = Object.values(srels).find((r) => r.type === REL.comments); const vRel = Object.values(srels).find((r) => r.type === REL.vml); const tRel = Object.values(srels).find((r) => r.type === REL.threaded);
  const visible = new Set(); const sizes = new Map();
  if (vRel && get(vRel.target)) {
    const v = get(vRel.target);
    for (const m of v.matchAll(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
      const row = /<x:Row>(\d+)<\/x:Row>/.exec(m[2]); const col = /<x:Column>(\d+)<\/x:Column>/.exec(m[2]); if (!row || !col) continue; const k = key(+row[1], +col[1]);
      if (/visibility:\s*visible/i.test(m[1]) || /<x:Visible\s*\/>/.test(m[2])) visible.add(k);
      const w = /width:([\d.]+)pt/.exec(m[1]); const h = /height:([\d.]+)pt/.exec(m[1]); if (w && h) sizes.set(k, { w: Math.round(+w[1] / 0.75), h: Math.round(+h[1] / 0.75) });
    }
  }
  if (cRel && get(cRel.target)) {
    const x = parseXML(get(cRel.target)); const authors = kids(kid(x, 'authors'), 'author').map((a) => text(a));
    for (const c of kids(kid(x, 'commentList'), 'comment')) {
      const a = parseA1(String(c.a.ref || '').split(':')[0]); if (!a) continue; const author = authors[+c.a.authorId] || '';
      if (/^tc=/.test(author)) continue; // σχόλιο με απαντήσεις: διαβάζεται από τα threadedComments
      let t = text(kid(c, 'text')); if (author && t.startsWith(author + ':')) t = t.slice(author.length + 1).replace(/^\r?\n/, '');
      const k = key(a.r, a.c); out.set(k, { type: 'note', author, text: t, visible: visible.has(k) || undefined, ...(sizes.get(k) || {}) });
    }
  }
  if (tRel && get(tRel.target)) {
    const x = parseXML(get(tRel.target)); const byId = new Map();
    for (const t of kids(x, 'threadedComment')) {
      const a = parseA1(String(t.a.ref || '')); if (!a) continue; const rec = { author: persons.get(t.a.personId) || 'Χρήστης', date: t.a.dT || '', text: text(kid(t, 'text')), id: t.a.id };
      if (t.a.parentId) { const root = byId.get(t.a.parentId); if (root) root.replies.push(rec); continue; }
      const cm = { type: 'thread', ...rec, replies: [], done: t.a.done === '1' || undefined }; byId.set(t.a.id, cm); out.set(key(a.r, a.c), cm);
    }
  }
  return out;
}
export function readPersons(xml) { const m = new Map(); if (!xml) return m; for (const p of kids(parseXML(xml), 'person')) m.set(p.a.id, p.a.displayName || p.a.userId || 'Χρήστης'); return m; }
