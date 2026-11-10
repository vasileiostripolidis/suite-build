import { test } from 'node:test';
import { cases, calc, near, err, book } from './helpers.mjs';
test('πληροφορίες', (t) => cases(t, [
  ['ISNUMBER(1)', true], ['ISNUMBER("1")', false], ['ISTEXT("a")', true], ['ISNONTEXT(1)', true], ['ISLOGICAL(TRUE)', true], ['ISERROR(NA())', true], ['ISERR(NA())', false], ['ISERR(1/0)', true], ['ISNA(NA())', true], ['ISBLANK("")', false],
  ['ISEVEN(-1)', false], ['ISEVEN(2.5)', true], ['ISODD(5)', true], ['ISODD(-3)', true],
  ['TYPE(1)', 1], ['TYPE("a")', 2], ['TYPE(TRUE)', 4], ['TYPE(NA())', 16], ['TYPE({1,2})', 64], ['TYPE(LAMBDA(x,x))', 128],
  ['ERROR.TYPE(1/0)', 2], ['ERROR.TYPE(NA())', 7], ['ERROR.TYPE(1)', err('#N/A')], ['N("a")', 0], ['N(TRUE)', 1], ['N(7)', 7], ['NA()', err('#N/A')],
  ['SHEET()', 1], ['SHEETS()', 1], ['INFO("numfile")', 1], ['INFO("recalc")', 'Automatic'],
]));
test('CELL/ISBLANK σε κελιά', () => {
  const wb = book({ A1: 5, A2: 'x', B3: '=A1' });
  near(calc('ISBLANK(C1)', wb), true); near(calc('ISBLANK(A1)', wb), false); near(calc('CELL("address",B3)', wb), '$B$3'); near(calc('CELL("contents",A1)', wb), 5); near(calc('CELL("type",A2)', wb), 'l'); near(calc('CELL("type",C9)', wb), 'b'); near(calc('CELL("row",B3)', wb), 3); near(calc('CELL("col",B3)', wb), 2);
});
test('βάση δεδομένων (D*)', () => {
  const wb = book({
    A1: 'Tree', B1: 'Height', C1: 'Age', D1: 'Yield', E1: 'Profit', F1: 'Height', A2: '="=Apple"', B2: '>10', F2: '<16', A3: '="=Pear"',
    A5: 'Tree', B5: 'Height', C5: 'Age', D5: 'Yield', E5: 'Profit',
    A6: 'Apple', B6: 18, C6: 20, D6: 14, E6: 105, A7: 'Pear', B7: 12, C7: 12, D7: 10, E7: 96, A8: 'Cherry', B8: 13, C8: 14, D8: 9, E8: 105,
    A9: 'Apple', B9: 14, C9: 15, D9: 10, E9: 75, A10: 'Pear', B10: 9, C10: 8, D10: 8, E10: 76.8, A11: 'Apple', B11: 8, C11: 9, D11: 6, E11: 45,
  });
  near(calc('DCOUNT(A5:E11,"Age",A1:F2)', wb), 1); near(calc('DCOUNTA(A5:E11,"Profit",A1:F2)', wb), 1); near(calc('DMAX(A5:E11,"Profit",A1:F3)', wb), 96); near(calc('DMIN(A5:E11,"Profit",A1:B2)', wb), 75);
  near(calc('DSUM(A5:E11,"Profit",A1:A2)', wb), 225); near(calc('DSUM(A5:E11,"Profit",A1:F2)', wb), 75); near(calc('DPRODUCT(A5:E11,"Yield",A1:F2)', wb), 10);
  near(calc('DAVERAGE(A5:E11,"Yield",A1:B2)', wb), 12); near(calc('DAVERAGE(A5:E11,3,A5:E11)', wb), 13);
  near(calc('DSTDEV(A5:E11,"Yield",A1:A3)', wb), 2.966479395, 1e-8); near(calc('DSTDEVP(A5:E11,"Yield",A1:A3)', wb), 2.65329983, 1e-8); near(calc('DVAR(A5:E11,"Yield",A1:A3)', wb), 8.8); near(calc('DVARP(A5:E11,"Yield",A1:A3)', wb), 7.04);
  near(calc('DGET(A5:E11,"Yield",A1:A3)', wb), err('#NUM!'));
});
