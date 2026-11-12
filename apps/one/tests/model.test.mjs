// Μοντέλο σημειωματαρίου: κανονικοποίηση αρχείων, κείμενο σελίδων, σειρά ανάγνωσης.
import test from 'node:test';
import assert from 'node:assert/strict';
import { newNotebook, normalizeNotebook, newBlock, pageText, pageTitle, htmlText, readingOrder } from '../src/core/model.js';

test('νέο σημειωματάριο: μία ενότητα με μία σελίδα', () => {
  const nb = newNotebook('Δοκιμή');
  assert.equal(nb.name, 'Δοκιμή'); assert.equal(nb.sections.length, 1); assert.equal(nb.sections[0].pages.length, 1); assert.deepEqual(nb.trash, []);
});
test('κανονικοποίηση: απορρίπτει μη έγκυρα και συμπληρώνει ό,τι λείπει', () => {
  assert.throws(() => normalizeNotebook({ foo: 1 }));
  const nb = normalizeNotebook({ name: 'Χ', sections: [{ name: 'Α', pages: [{ id: 5, title: 'Σ', blocks: [{ x: '10', y: 20, w: 10, html: '<p>γεια</p>' }], ink: [{ pts: [[1, 2], ['3', 4]], size: 3, tool: 'hl' }, { nopts: 1 }] }] }] });
  const p = nb.sections[0].pages[0];
  assert.equal(p.id, '5'); assert.equal(p.blocks[0].x, 10); assert.equal(p.blocks[0].w, 80); assert.equal(p.ink.length, 1); assert.deepEqual(p.ink[0].pts[1], [3, 4]); assert.equal(p.ink[0].tool, 'hl');
});
test('κείμενο σελίδας με σειρά ανάγνωσης (πάνω→κάτω, αριστερά→δεξιά)', () => {
  const p = newNotebook().sections[0].pages[0];
  p.blocks = [newBlock(300, 10, '<p>δεξιά</p>'), newBlock(10, 200, '<h2>κάτω</h2><ul><li>α &amp; β</li></ul>'), newBlock(10, 12, '<p>αριστερά</p>')];
  assert.deepEqual(readingOrder(p).map((b) => htmlText(b.html).trim()), ['αριστερά', 'δεξιά', 'κάτω\nα & β']);
  assert.equal(pageText(p), 'αριστερά\nδεξιά\nκάτω\nα & β');
  assert.equal(pageTitle(p), 'αριστερά'); p.title = 'Τίτλος'; assert.equal(pageTitle(p), 'Τίτλος');
});
