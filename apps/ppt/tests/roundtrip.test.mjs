// Δοκιμές ανάγνωσης/εγγραφής .pptx (node).
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { newPresentation, newSlide, textFrom } from '../src/core/model.js';
import { writePptx } from '../src/io/pptx-write.js';
import { readPptx } from '../src/io/pptx-read.js';

const fixture = (name) => fileURLToPath(new URL(`fixtures/${name}`, import.meta.url));

test('νέα παρουσίαση: εγγραφή και ανάγνωση', () => {
  const p = newPresentation({ theme: 'facet' });
  p.slides[0].shapes[0].text.paras = textFrom('Γεια σου κόσμε');
  const s2 = newSlide(p, 'Lobj'); s2.shapes[0].text.paras = textFrom('Τίτλος 2'); s2.shapes[1].text.paras = textFrom('ένα\n\tδύο\nτρία'); s2.notes = 'σημείωση';
  s2.transition = { type: 'push', dir: 'l', dur: 0.5 }; p.slides.push(s2);
  s2.shapes.push({ id: 'x1', kind: 'sp', geom: 'ellipse', x: 100, y: 100, w: 80, h: 60, fill: 'accent2', line: { color: '#ff0000', w: 2, dash: 'dash' }, text: { paras: textFrom('Ω'), anchor: 'ctr' } });
  const { bytes } = writePptx(p);
  assert.ok(bytes.length > 3000);
  const { pres } = readPptx(bytes);
  assert.equal(pres.slides.length, 2);
  assert.equal(Math.round(pres.size.w), 960);
  const t = (s) => s.text.paras.map((q) => q.runs.map((r) => r.t).join('')).join('|');
  assert.equal(t(pres.slides[0].shapes[0]), 'Γεια σου κόσμε');
  assert.equal(t(pres.slides[1].shapes[1]), 'ένα|δύο|τρία');
  assert.equal(pres.slides[1].shapes[1].text.paras[1].lvl, 1);
  assert.equal(pres.slides[1].notes, 'σημείωση');
  assert.equal(pres.slides[1].transition.type, 'push');
  const e = pres.slides[1].shapes[2]; assert.equal(e.geom, 'ellipse'); assert.equal(e.fill, 'accent2'); assert.equal(e.line.dash, 'dash');
  assert.equal(pres.theme.colors.accent1, '#90c226');
  assert.equal(pres.layouts.length, 9);
});

test('αρχείο από άλλη εφαρμογή (python-pptx / πρότυπο PowerPoint)', () => {
  const { pres, losses } = readPptx(fs.readFileSync(fixture('pythonpptx.pptx')));
  assert.equal(pres.slides.length, 3);
  const [a, b, c] = pres.slides;
  const t = (s) => s.text.paras.map((q) => q.runs.map((r) => r.t).join('')).join('|');
  assert.equal(t(a.shapes[0]), 'Τίτλος παρουσίασης');
  assert.ok(a.shapes[0].text.paras[0].runs[0].sz >= 40, 'μέγεθος τίτλου από το αφεντικό');
  assert.equal(b.shapes[1].text.paras[1].lvl, 1);
  assert.ok(b.shapes[1].text.paras[0].bullet.char, 'κουκκίδα από το αφεντικό');
  const red = b.shapes[1].text.paras[2].runs[0]; assert.equal(red.b, true); assert.equal(red.color, '#c00000');
  assert.equal(b.notes, 'Σημειώσεις ομιλητή');
  assert.ok(a.shapes[0].w > 400, 'θέση από τη διάταξη');
  assert.ok(c.shapes.some((s) => s.kind === 'pic' && s.media && pres.media[s.media].mime === 'image/png'));
  const tbl = c.shapes.find((s) => s.kind === 'table'); assert.equal(tbl.table.cols.length, 3); assert.equal(t(tbl.table.rows[0].cells[0]), 'Α');
  assert.ok(c.shapes.find((s) => s.geom === 'roundRect').fill, 'γέμισμα από το στυλ');
  assert.deepEqual(losses, []);
  // ξανά εγγραφή και ανάγνωση
  const again = readPptx(writePptx(pres).bytes).pres;
  assert.equal(again.slides.length, 3); assert.equal(t(again.slides[1].shapes[1]), t(b.shapes[1]));
  assert.equal(again.slides[2].shapes.find((s) => s.kind === 'table').table.rows[1].cells[2].text.paras[0].runs[0].t, '3');
});
