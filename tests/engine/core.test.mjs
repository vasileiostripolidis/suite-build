import { test } from 'node:test';
import assert from 'node:assert/strict';
import { calc, near, err, arr, book, addr } from './helpers.mjs';
import { parse, ParseError } from '../../src/engine/parser.js';

test('συντακτική ανάλυση', () => {
  const ok = ['1+2*3', '-2^2', '=SUM(A1:B2)'.slice(1), "'Φύλλο 2'!A1", 'Sheet1:Sheet3!A1', 'A:A', '1:3', '$A$1:B$2', 'SUM((A1:B2,C3))', 'A1:INDEX(B:B,3)', 'Table1[[#Headers],[Col]]', '[@Qty]*2', '{1,2;3,4}', 'LAMBDA(x,x)(2)', 'A1#', '@A1:A10', 'IF(,1,)', '"a""b"', '10%', 'A1 B1', 'LOG10(10)', '_xlfn.XLOOKUP(1,A:A,B:B)'];
  for (const f of ok) assert.doesNotThrow(() => parse(f), f);
  for (const f of ['1+', 'SUM(1', '"abc', '{1,2;3}', '1 2 +']) assert.throws(() => parse(f), ParseError, f);
  near(calc('-2^2'), 4); near(calc('2^3^2'), 64); near(calc('1+2*3-4/2'), 5); near(calc('10%*50'), 5); near(calc('"a"&"b"="AB"'), true); near(calc('1<"a"'), true); near(calc('"a"<TRUE'), true); near(calc('"10"+5'), 15); near(calc('"x"+1'), err('#VALUE!'));
  near(parse('_xlfn.XLOOKUP(1,A:A,B:B)').name, 'XLOOKUP');
});
test('εξαρτήσεις και επανυπολογισμός', () => {
  const wb = book({ A1: 1, A2: 2, A3: '=A1+A2', A4: '=A3*10', B1: '=SUM(A:A)', C1: '=A4+B1' });
  near(wb.get('A3'), 3); near(wb.get('A4'), 30); near(wb.get('B1'), 36); near(wb.get('C1'), 66);
  wb.set('A1', '5'); near(wb.get('A3'), 7); near(wb.get('A4'), 70); near(wb.get('B1'), 84); near(wb.get('C1'), 154);
  wb.set('A2', ''); near(wb.get('A3'), 5); wb.set('A3', '100'); near(wb.get('A4'), 1000);
  // μόνο τα επηρεαζόμενα: μετράμε υπολογισμούς
  let n = 0; const orig = wb.ev.evalFormula.bind(wb.ev); wb.ev.evalFormula = (...a) => { n++; return orig(...a); };
  wb.set('Z99', '1'); assert.equal(n, 0, 'κελί χωρίς εξαρτώμενους: κανένας υπολογισμός');
  n = 0; wb.set('A5', '1'); assert.equal(n, 2, 'το A5 επηρεάζει μόνο τα B1 (SUM(A:A)) και C1');
});
test('δυναμικοί πίνακες: χύσιμο και #SPILL!', () => {
  const wb = book({ A1: '=SEQUENCE(3)', C1: '=SUM(A1#)', D1: '=A2' });
  near(wb.get('A3'), 3); near(wb.get('C1'), 6); near(wb.get('D1'), 2);
  wb.set('A2', 'x'); near(wb.get('A1'), err('#SPILL!')); near(wb.get('A3'), null); near(wb.get('C1'), err('#SPILL!'));
  wb.set('A2', ''); near(wb.get('A1'), 1); near(wb.get('A3'), 3); near(wb.get('C1'), 6);
  wb.set('A1', '=SEQUENCE(2)'); near(wb.get('A3'), null); near(wb.get('C1'), 3);
  wb.set('E1', '=A1:A2*2'); near(wb.get('E2'), 4);
  wb.set('F1', '=SEQUENCE(2,2)'); wb.set('G5', '=F1#'); near(wb.get('H6'), 4);
});
test('ονόματα', () => {
  const wb = book({ A1: 10, A2: 20, B1: '=Tax*Price' });
  wb.defineName('Tax', '=0.24'); wb.defineName('Price', '=Sheet1!$A$2'); near(wb.get('B1'), 4.8);
  wb.set('A2', '50'); near(wb.get('B1'), 12);
  wb.defineName('Tax', '=0.1'); near(wb.get('B1'), 5);
  wb.set('B2', '=Unknown+1'); near(wb.get('B2'), err('#NAME?'));
  wb.defineName('Unknown', '=1'); near(wb.get('B2'), 2);
  wb.defineName('Rng', '=$A$1:$A$2'); near(calc('SUM(Rng)', wb), 60);
});
test('πίνακες και δομημένες αναφορές', () => {
  const wb = book({ A1: 'Item', B1: 'Qty', C1: 'Price', D1: 'Total', A2: 'a', B2: 2, C2: 10, A3: 'b', B3: 3, C3: 20, A4: 'c', B4: 1, C4: 5, D2: '=[@Qty]*[@Price]', D3: '=[@Qty]*[@Price]', D4: '=[@Qty]*[@Price]' });
  wb.tables.push({ name: 'Sales', sheet: 0, r1: 0, c1: 0, r2: 3, c2: 3, header: true, totals: false, columns: ['Item', 'Qty', 'Price', 'Total'] }); wb.reindexAll(); wb.recalc();
  near(wb.get('D3'), 60); near(calc('SUM(Sales[Total])', wb), 85); near(calc('SUM(Sales[[Qty]:[Price]])', wb), 41); near(calc('COUNTA(Sales[#Headers])', wb), 4); near(calc('ROWS(Sales[#All])', wb), 4); near(calc('ROWS(Sales)', wb), 3);
  near(calc('XLOOKUP("b",Sales[Item],Sales[Price])', wb), 20); near(calc('SUM(Sales[@Qty])', wb), err('#VALUE!'));
  wb.set('B2', '5'); near(wb.get('D2'), 50); near(calc('SUM(Sales[Total])', wb), 115);
});
test('κυκλικές αναφορές και επαναληπτικός υπολογισμός', () => {
  const wb = book({ A1: '=B1+1', B1: '=A1' });
  near(wb.get('A1'), 0); near(wb.get('B1'), 0); assert.ok(wb.circular.size >= 2);
  const w2 = book(); w2.props.iterate = true; w2.props.maxIter = 100; w2.props.maxChange = 1e-9;
  w2.transact(() => { w2.set('A1', '100'); w2.set('B1', '=A1+C1*0.5'); w2.set('C1', '=B1*0.5'); });
  near(w2.get('B1'), 133.3333333, 1e-6); near(w2.get('C1'), 66.6666667, 1e-6);
  w2.set('D1', '=C1*2'); near(w2.get('D1'), 133.3333333, 1e-6);
});
test('φύλλα: 3Δ αναφορές, μετονομασία, διαγραφή', () => {
  const wb = book({ 'Jan!A1': 1, 'Feb!A1': 2, 'Mar!A1': 3, 'Jan!B1': '=SUM(Jan:Mar!A1)', 'Jan!B2': '=Feb!A1*10', 'Jan!B3': "='Mar'!A1", 'Jan!B4': '=COUNT(Jan:Feb!A1:A5)' }, ['Jan', 'Feb', 'Mar']);
  near(wb.get('B1'), 6); near(wb.get('B2'), 20); near(wb.get('B3'), 3); near(wb.get('B4'), 2);
  wb.setInput(1, 0, 0, '7'); near(wb.get('B2'), 70); near(wb.get('B1'), 11);
  wb.renameSheet(1, 'Έσοδα 2024'); assert.equal(wb.getFormula(0, 1, 1), "='Έσοδα 2024'!A1*10"); near(wb.get('B2'), 70);
  wb.renameSheet(2, 'Q1'); assert.equal(wb.getFormula(0, 0, 1), "=SUM('Jan:Q1'!A1)"); assert.equal(wb.getFormula(0, 2, 1), "='Q1'!A1");
  wb.deleteSheet(2); near(wb.get('B3'), err('#REF!')); assert.equal(wb.getFormula(0, 2, 1), '=#REF!'); assert.equal(wb.getFormula(0, 0, 1), "=SUM('Jan:Έσοδα 2024'!A1)"); near(wb.get('B1'), 8);
  wb.addSheet('Νέο'); assert.equal(wb.sheets.length, 3); assert.throws(() => wb.addSheet('νέο')); assert.throws(() => wb.renameSheet(0, 'a/b'));
});
test('εισαγωγή/διαγραφή γραμμών και στηλών', () => {
  const wb = book({ A1: 1, A2: 2, A3: 3, A4: '=SUM(A1:A3)', B1: '=A3*2', C1: '=$A$2', 'Other!A1': '=Sheet1!A3' }, ['Sheet1', 'Other']);
  wb.insertRows(0, 1, 2); // πριν από τη γραμμή 2
  assert.equal(wb.getFormula(0, 5, 0), '=SUM(A1:A5)'); assert.equal(wb.getFormula(0, 0, 1), '=A5*2'); assert.equal(wb.getFormula(0, 0, 2), '=$A$4'); assert.equal(wb.getFormula(1, 0, 0), '=Sheet1!A5');
  near(wb.get('A6'), 6); near(wb.get('B1'), 6); near(wb.get('C1'), 2);
  wb.deleteRows(0, 4, 1); // διαγραφή γραμμής 5 (το 3)
  assert.equal(wb.getFormula(0, 4, 0), '=SUM(A1:A4)'); assert.equal(wb.getFormula(0, 0, 1), '=#REF!*2'); near(wb.get('A5'), 3); near(wb.get('B1'), err('#REF!'));
  wb.insertCols(0, 0, 1); assert.equal(wb.getFormula(0, 4, 1), '=SUM(B1:B4)'); assert.equal(wb.getFormula(0, 0, 3), '=$B$4'); near(wb.get('D1'), 2);
  wb.deleteCols(0, 0, 1); assert.equal(wb.getFormula(0, 4, 0), '=SUM(A1:A4)');
});
test('αντιγραφή τύπων (σχετικές/απόλυτες αναφορές)', async () => {
  const { offsetRefs, moveRefs } = await import('../../src/engine/refedit.js');
  assert.equal(offsetRefs('A1+$B$1+B$2+$C3+SUM(A1:B2)+LOG10(A2)', 1, 1), 'B2+$B$1+C$2+$C4+SUM(B2:C3)+LOG10(B3)');
  assert.equal(offsetRefs('A1', -1, 0), '#REF!'); assert.equal(offsetRefs('Sheet2!A1*2', 2, 0), 'Sheet2!A3*2'); assert.equal(offsetRefs('SUM(A:A)+SUM(1:1)', 1, 1), 'SUM(B:B)+SUM(2:2)');
  assert.equal(offsetRefs('"A1"&A1', 0, 1), '"A1"&B1'); assert.equal(offsetRefs('Table1[Col]+[@Qty]', 5, 5), 'Table1[Col]+[@Qty]');
  assert.equal(moveRefs('A1+B5', { ownSheet: 'S', sheet: 'S', r1: 0, c1: 0, r2: 1, c2: 1, dr: 10, dc: 0 }), 'A11+B5');
});
test('χειροκίνητος υπολογισμός και volatile', () => {
  const wb = book({ A1: 1, B1: '=A1*2', C1: '=RAND()' });
  wb.props.calcMode = 'manual'; wb.set('A1', '5'); near(wb.sheets[0].cell(0, 1).v, 2); wb.recalcAll(); near(wb.get('B1'), 10);
  wb.props.calcMode = 'auto'; const r1 = wb.get('C1'); wb.set('A1', '6'); const r2 = wb.get('C1'); assert.notEqual(r1, r2, 'το RAND πρέπει να αλλάζει σε κάθε επανυπολογισμό');
});
test('επιδόσεις', () => {
  const wb = book(); let t = Date.now();
  wb.transact(() => { for (let r = 0; r < 20000; r++) { wb.setInput(0, r, 0, String(r + 1)); wb.setInput(0, r, 1, r ? `=B${r}+A${r + 1}` : '=A1'); } });
  const build = Date.now() - t; near(wb.get('B20000'), 200010000);
  t = Date.now(); wb.set('A1', '2'); const upd = Date.now() - t; near(wb.get('B20000'), 200010001);
  t = Date.now(); wb.set('C1', '=SUM(A1:A20000)'); wb.set('C2', '=SUMIFS(A:A,A:A,">100")'); wb.set('C3', '=VLOOKUP(19999,A:B,2,FALSE)'); const q = Date.now() - t;
  near(wb.get('C1'), 200010001); near(wb.get('C2'), 200010001 - 5051); near(wb.get('C3'), 199990000 + 1);
  console.log(`  20.000 αλυσιδωτοί τύποι: δημιουργία ${build}ms, αλλαγή στην αρχή της αλυσίδας ${upd}ms, SUM/SUMIFS/VLOOKUP σε στήλη ${q}ms`);
  assert.ok(build < 4000 && upd < 2000 && q < 2000);
});
