// Φάση 10: σχήματα, πλαίσια κειμένου, εικόνες, SmartArt και στοιχεία ελέγχου φόρμας σε .xlsx (εγγραφή → ανάγνωση).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { unzipSync, strFromU8 } from 'fflate';
import { Workbook } from '../../src/engine/workbook.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { PRESETS, geometry, toSvgPath } from '../../src/core/shapes.js';
import { LAYOUTS, layout, parseItems, itemsToText } from '../../src/core/smartart.js';
import { workbookToJSON, workbookFromJSON } from '../../src/core/serialize.js';

function sample() {
  const wb = new Workbook(); const sh = wb.addSheet('Φύλλο1'); wb.setInput(0, 0, 0, 'Α'); wb.setInput(0, 1, 0, 'Β'); wb.setInput(0, 2, 2, '7');
  wb.media.i1 = { mime: 'image/png', data: readFileSync(new URL('../../public/logo-light.png', import.meta.url)).toString('base64') };
  sh.shapes.push({ id: 'a', kind: 'shape', geom: 'roundRect', anchor: { r: 1, c: 2, dx: 5, dy: 3 }, w: 150, h: 80, fill: '#4e9a6c', line: '#2f6b47', lineW: 1, text: 'Γεια\nσου', font: { size: 14, b: true, color: '#ffffff' }, align: 'ctr', valign: 'ctr', rot: 15, shadow: true });
  sh.shapes.push({ id: 'b', kind: 'textbox', geom: 'rect', anchor: { r: 6, c: 1 }, w: 120, h: 40, fill: '#ffffff', line: '#bfbfbf', lineW: 0.75, text: 'Πλαίσιο "με" <σύμβολα> & άλλα', font: { size: 11, color: '#000000' }, align: 'l', valign: 't', textLink: '=Φύλλο1!$C$3' });
  sh.shapes.push({ id: 'c', kind: 'shape', geom: 'straightConnector1', anchor: { r: 9, c: 1 }, w: 100, h: 30, line: '#ff0000', lineW: 2, arrowEnd: true, fill: null, dash: 'dash' });
  sh.shapes.push({ id: 'd', kind: 'image', media: 'i1', anchor: { r: 1, c: 6 }, w: 72, h: 96, alt: 'Λογότυπο' });
  sh.shapes.push({ id: 'e', kind: 'smartart', layout: 'process', items: parseItems('Α\nΒ\n\tβ1'), style: 'blue', anchor: { r: 12, c: 1 }, w: 300, h: 120 });
  sh.shapes.push({ id: 'f', kind: 'control', anchor: { r: 20, c: 1 }, w: 130, h: 22, text: 'Συμφωνώ', ctl: { type: 'checkbox', link: '=Φύλλο1!$C$3', checked: true } });
  sh.shapes.push({ id: 'g', kind: 'control', anchor: { r: 22, c: 1 }, w: 130, h: 22, text: '', ctl: { type: 'combo', link: '=Φύλλο1!$D$1', range: '=Φύλλο1!$A$1:$A$2', lines: 8 } });
  sh.shapes.push({ id: 'h', kind: 'control', anchor: { r: 24, c: 1 }, w: 96, h: 28, text: 'Πάτα', ctl: { type: 'button', macro: 'Test' } });
  sh.shapes.push({ id: 'k', kind: 'control', anchor: { r: 26, c: 1 }, w: 18, h: 34, text: '', ctl: { type: 'spin', link: '=Φύλλο1!$E$1', min: 0, max: 10, inc: 1, val: 3 } });
  sh.comments.set(0, { type: 'note', author: 'Β', text: 'σημ' });
  return wb;
}

test('γεωμετρίες: κάθε προκαθορισμένο σχήμα δίνει διαδρομή', () => {
  for (const [g] of PRESETS) { const { path } = geometry(g, 120, 80); assert.ok(path.length >= 2, g); assert.ok(!/NaN/.test(toSvgPath(path)), g); }
});
test('SmartArt: διατάξεις και παράθυρο κειμένου', () => {
  const items = parseItems('Α\n\tα1\n  α2\nΒ\nΓ'); assert.deepEqual(items.map((x) => x.level), [0, 1, 1, 0, 0]);
  assert.equal(itemsToText(items).split('\n')[1], '\tα1');
  for (const [l] of LAYOUTS) { const out = layout(l, items, 400, 300, 'green'); assert.ok(out.length >= 3, l); for (const c of out) assert.ok(Number.isFinite(c.x + c.y + c.w + c.h), l); }
});
test('xlsx: σχήματα, εικόνα, SmartArt και στοιχεία ελέγχου διατηρούνται', () => {
  const bytes = writeXLSX(sample()); const files = unzipSync(bytes);
  assert.ok(files['xl/media/image1.png'], 'αρχείο εικόνας'); assert.match(strFromU8(files['[Content_Types].xml']), /Extension="png"/);
  const vml = strFromU8(files['xl/drawings/vmlDrawing1.vml']); assert.match(vml, /ObjectType="Checkbox"/); assert.match(vml, /<x:FmlaLink>\$C\$3<\/x:FmlaLink>/); assert.match(vml, /ObjectType="Note"/);
  const { wb, warnings } = readXLSX(bytes); const sh = wb.sheets[0]; const by = (k) => sh.shapes.filter((x) => x.kind === k);
  assert.deepEqual([...warnings], []);
  const [rr] = by('shape').filter((x) => x.geom === 'roundRect');
  assert.equal(rr.text, 'Γεια\nσου'); assert.equal(rr.rot, 15); assert.equal(rr.fill, '#4E9A6C'); assert.equal(rr.font.b, true); assert.equal(rr.font.size, 14); assert.ok(rr.shadow); assert.deepEqual(rr.anchor, { r: 1, c: 2, dx: 5, dy: 3 });
  const tb = by('textbox')[0]; assert.equal(tb.text, 'Πλαίσιο "με" <σύμβολα> & άλλα'); assert.equal(tb.textLink, '=Φύλλο1!$C$3'); assert.equal(tb.valign, 't');
  const ar = sh.shapes.find((x) => x.geom === 'straightConnector1'); assert.ok(ar.arrowEnd); assert.equal(ar.dash, 'dash'); assert.equal(ar.lineW, 2);
  const im = by('image')[0]; assert.equal(im.alt, 'Λογότυπο'); assert.equal(wb.media[im.media].mime, 'image/png'); assert.equal(wb.media[im.media].data.length, sample().media.i1.data.length);
  const sa = by('smartart')[0]; assert.equal(sa.layout, 'process'); assert.equal(sa.style, 'blue'); assert.equal(sa.items.length, 3);
  const ctl = Object.fromEntries(by('control').map((x) => [x.ctl.type, x]));
  assert.equal(ctl.checkbox.ctl.link, '=Φύλλο1!$C$3'); assert.ok(ctl.checkbox.ctl.checked); assert.equal(ctl.checkbox.text, 'Συμφωνώ');
  assert.equal(ctl.combo.ctl.range, '=Φύλλο1!$A$1:$A$2'); assert.equal(ctl.button.ctl.macro, 'Test'); assert.equal(ctl.spin.ctl.max, 10); assert.equal(ctl.spin.ctl.val, 3);
  assert.equal(sh.comments.size, 1);
});
test('εισαγωγή γραμμών μετακινεί τα σχήματα· οι αναφορές στοιχείων ελέγχου ακολουθούν', () => {
  const wb = sample(); wb.insertRows(0, 0, 2); const sh = wb.sheets[0];
  assert.equal(sh.shapes.find((x) => x.id === 'a').anchor.r, 3);
  assert.equal(sh.shapes.find((x) => x.id === 'f').ctl.link, '=Φύλλο1!$C$5');
  assert.equal(sh.shapes.find((x) => x.id === 'g').ctl.range, '=Φύλλο1!$A$3:$A$4');
});
test('εσωτερική μορφή (ανάκτηση/αναίρεση): σχήματα και εικόνες', () => {
  const j = JSON.parse(JSON.stringify(workbookToJSON(sample()))); const wb = workbookFromJSON(j);
  assert.equal(wb.sheets[0].shapes.length, 9); assert.ok(wb.media.i1.data.length > 100);
});
