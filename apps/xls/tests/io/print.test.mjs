// Διάταξη σελίδας σε .xlsx και παραγωγή PDF (κείμενο με ενσωματωμένη γραμματοσειρά).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { unzipSync, strFromU8, unzlibSync } from 'fflate';
import { Workbook } from '../../src/engine/workbook.js';
import { writeXLSX, readXLSX } from '../../src/io/xlsx.js';
import { TTF } from '../../src/print/ttf.js';
import { PdfDoc } from '../../src/print/pdf.js';

test('xlsx: διάταξη σελίδας, περιοχή εκτύπωσης, τίτλοι, αλλαγές σελίδας', () => {
  const wb = new Workbook(); wb.addSheet('Αναφορά'); wb.setInput(0, 0, 0, 'x');
  const sh = wb.sheets[0];
  sh.props.page = { orientation: 'landscape', paper: 'A3', margins: { l: 0.25, r: 0.25, t: 0.75, b: 0.75, h: 0.3, f: 0.3 }, fitW: 1, fitH: null, centerH: true, gridlines: true, headings: true, header: { l: '', c: '&B&16Τίτλος', r: '' }, footer: { l: '&D', c: 'Σελίδα &P από &N', r: '&A' }, firstPage: 3, order: 'over' };
  sh.props.rowBreaks = [10, 40]; sh.props.colBreaks = [4];
  wb.defineName('_xlnm.Print_Area', "'Αναφορά'!$A$1:$H$60", 0); wb.defineName('_xlnm.Print_Titles', "'Αναφορά'!$1:$2,'Αναφορά'!$A:$A", 0);
  const bytes = writeXLSX(wb); const x = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.match(x, /<sheetPr><pageSetUpPr fitToPage="1"\/><\/sheetPr>/);
  assert.match(x, /<printOptions horizontalCentered="1" headings="1" gridLines="1"\/><pageMargins left="0.25" right="0.25" top="0.75" bottom="0.75" header="0.3" footer="0.3"\/><pageSetup paperSize="8" firstPageNumber="3" fitToWidth="1" fitToHeight="0" pageOrder="overThenDown" orientation="landscape" useFirstPageNumber="1"\/>/);
  assert.match(x, /<headerFooter><oddHeader>&amp;C&amp;B&amp;16Τίτλος<\/oddHeader><oddFooter>&amp;L&amp;D&amp;CΣελίδα &amp;P από &amp;N&amp;R&amp;A<\/oddFooter><\/headerFooter><rowBreaks count="2" manualBreakCount="2"><brk id="10" max="16383" man="1"\/>/);
  assert.match(strFromU8(unzipSync(bytes)['xl/workbook.xml']), /<definedName name="_xlnm.Print_Area" localSheetId="0">'Αναφορά'!\$A\$1:\$H\$60<\/definedName>/);
  const back = readXLSX(bytes).wb; const p = back.sheets[0].props;
  assert.deepEqual(p.page, { margins: { l: 0.25, r: 0.25, t: 0.75, b: 0.75, h: 0.3, f: 0.3 }, centerH: true, headings: true, gridlines: true, paper: 'A3', orientation: 'landscape', order: 'over', firstPage: 3, fitW: 1, header: { l: '', c: '&B&16Τίτλος', r: '' }, footer: { l: '&D', c: 'Σελίδα &P από &N', r: '&A' } });
  assert.deepEqual([p.rowBreaks, p.colBreaks], [[10, 40], [4]]);
  assert.equal(back.names.get('0!_xlnm.print_titles').formula, "'Αναφορά'!$1:$2,'Αναφορά'!$A:$A");
});
test('PDF: σελίδες, ενσωματωμένο υποσύνολο γραμματοσειράς, ToUnicode για ελληνικά', () => {
  const ttf = new TTF(new Uint8Array(readFileSync(new URL('../../public/fonts/Carlito-Regular.ttf', import.meta.url))));
  assert.ok(ttf.embeddable); assert.equal(ttf.upm, 2048); assert.ok(ttf.glyph('Ω'.codePointAt(0)) > 0);
  const doc = new PdfDoc({ fonts: { resolve: () => ({ ttf, key: 'r', name: 'Carlito' }) } });
  const c = doc.addPage(794, 1123); c.font = '16px Calibri'; c.fillText('Καλημέρα', 50, 50); c.fillStyle = '#ff0000'; c.fillRect(10, 10, 100, 20);
  doc.addPage(1123, 794).fillText('Δεύτερη', 10, 10);
  const pdf = doc.build(); const s = strFromU8(pdf, true);
  assert.ok(s.startsWith('%PDF-1.7')); assert.match(s, /\/Count 2/); assert.match(s, /\/MediaBox \[0 0 842.25 595.5\]/);
  assert.match(s, /\/FontFile2 \d+ 0 R/); assert.match(s, /\/Encoding \/Identity-H/);
  assert.ok(pdf.length < 60000, 'υποσύνολο γραμματοσειράς: ' + pdf.length);
  // ToUnicode: το Κ (U+039A) αντιστοιχεί σε χαρακτήρα της γραμματοσειράς
  const streams = [...s.matchAll(/stream\n([\s\S]*?)\nendstream/g)].map((m) => { try { return strFromU8(unzlibSync(strToBytes(m[1]))); } catch { return ''; } });
  assert.ok(streams.some((t) => /<[0-9A-F]{4}> <039A>/.test(t)), 'ToUnicode');
  assert.ok(streams.some((t) => /1 0 0 rg/.test(t) && /Tj/.test(t)), 'περιεχόμενο σελίδας');
});
function strToBytes(s) { const b = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) b[i] = s.charCodeAt(i); return b; }
