import { test } from 'node:test';
import { cases, calc, near, err, arr, book } from './helpers.mjs';

test('στρογγυλοποίηση', (t) => cases(t, [
  ['ROUND(2.15,1)', 2.2], ['ROUND(-1.475,2)', -1.48], ['ROUND(21.5,-1)', 20], ['ROUND(626.3,-3)', 1000], ['ROUND(1.98,-1)', 0], ['ROUND(-50.55,-2)', -100],
  ['ROUNDUP(3.2,0)', 4], ['ROUNDUP(76.9,0)', 77], ['ROUNDUP(3.14159,3)', 3.142], ['ROUNDUP(-3.14159,1)', -3.2], ['ROUNDUP(31415.92654,-2)', 31500],
  ['ROUNDDOWN(3.2,0)', 3], ['ROUNDDOWN(-3.14159,1)', -3.1], ['ROUNDDOWN(31415.92654,-2)', 31400], ['ROUNDDOWN(0.3,0)', 0],
  ['INT(8.9)', 8], ['INT(-8.9)', -9], ['TRUNC(8.9)', 8], ['TRUNC(-8.9)', -8], ['TRUNC(0.45)', 0], ['TRUNC(3.14159,2)', 3.14],
  ['MROUND(10,3)', 9], ['MROUND(-10,-3)', -9], ['MROUND(1.3,0.2)', 1.4], ['MROUND(5,-2)', err('#NUM!')],
  ['CEILING(2.5,1)', 3], ['CEILING(-2.5,-2)', -4], ['CEILING(-2.5,2)', -2], ['CEILING(1.5,0.1)', 1.5], ['CEILING(0.234,0.01)', 0.24],
  ['FLOOR(3.7,2)', 2], ['FLOOR(-2.5,-2)', -2], ['FLOOR(2.5,-2)', err('#NUM!')], ['FLOOR(1.58,0.1)', 1.5], ['FLOOR(0.234,0.01)', 0.23],
  ['CEILING.MATH(24.3,5)', 25], ['CEILING.MATH(6.7)', 7], ['CEILING.MATH(-8.1,2)', -8], ['CEILING.MATH(-5.5,2,-1)', -6],
  ['FLOOR.MATH(24.3,5)', 20], ['FLOOR.MATH(6.7)', 6], ['FLOOR.MATH(-8.1,2)', -10], ['FLOOR.MATH(-5.5,2,-1)', -4],
  ['CEILING.PRECISE(-4.6,-2)', -4], ['FLOOR.PRECISE(-3.2,-1)', -4], ['ISO.CEILING(4.3)', 5],
  ['EVEN(1.5)', 2], ['EVEN(3)', 4], ['EVEN(2)', 2], ['EVEN(-1)', -2], ['ODD(1.5)', 3], ['ODD(3)', 3], ['ODD(2)', 3], ['ODD(-1)', -1], ['ODD(-2)', -3],
]));
test('αριθμητικές', (t) => cases(t, [
  ['MOD(3,2)', 1], ['MOD(-3,2)', 1], ['MOD(3,-2)', -1], ['MOD(-3,-2)', -1], ['MOD(1,0)', err('#DIV/0!')],
  ['QUOTIENT(5,2)', 2], ['QUOTIENT(4.5,3.1)', 1], ['QUOTIENT(-10,3)', -3],
  ['ABS(-2)', 2], ['SIGN(-0.00001)', -1], ['SIGN(0)', 0], ['SQRT(16)', 4], ['SQRT(-16)', err('#NUM!')], ['SQRTPI(2)', 2.506628275],
  ['POWER(5,2)', 25], ['POWER(98.6,3.2)', 2401077.222, 1e-9], ['POWER(4,5/4)', 5.656854249, 1e-9], ['0^0', err('#NUM!')], ['POWER(0,-1)', err('#DIV/0!')],
  ['LOG(10)', 1], ['LOG(8,2)', 3], ['LOG(86,2.7182818)', 4.454347, 1e-6], ['LN(86)', 4.454347296], ['LOG10(86)', 1.934498451], ['LOG10(1E5)', 5], ['LN(0)', err('#NUM!')],
  ['EXP(1)', 2.718281828], ['DEGREES(PI())', 180], ['RADIANS(270)', 4.71238898],
  ['FACT(5)', 120], ['FACT(1.9)', 1], ['FACT(0)', 1], ['FACT(-1)', err('#NUM!')], ['FACTDOUBLE(6)', 48], ['FACTDOUBLE(7)', 105],
  ['COMBIN(8,2)', 28], ['COMBINA(4,3)', 20], ['COMBINA(10,3)', 220], ['PERMUT(100,3)', 970200], ['PERMUT(3,2)', 6], ['PERMUTATIONA(3,2)', 9], ['PERMUTATIONA(2,2)', 4],
  ['GCD(5,2)', 1], ['GCD(24,36)', 12], ['GCD(7,1)', 1], ['GCD(5,0)', 5], ['LCM(5,2)', 10], ['LCM(24,36)', 72], ['MULTINOMIAL(2,3,4)', 1260],
  ['SUMSQ(3,4)', 25], ['SUMPRODUCT({3,4;8,6;1,9},{2,7;6,7;5,3})', 156],
  ['SUMX2MY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', -55], ['SUMX2PY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', 521], ['SUMXMY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', 79],
  ['SERIESSUM(PI()/4,0,2,{1,-0.5,0.041666667,-0.001388889})', 0.707103, 1e-6],
  ['PRODUCT(5,15,30)', 2250], ['SUM(1,"2",TRUE)', 4], ['SUM("x")', err('#VALUE!')],
]));
test('τριγωνομετρικές', (t) => cases(t, [
  ['SIN(PI()/2)', 1], ['COS(0)', 1], ['TAN(PI()/4)', 1, 1e-12], ['ASIN(-0.5)', -0.523598776], ['ACOS(-0.5)', 2.094395102], ['ATAN(1)', 0.785398163],
  ['ATAN2(1,1)', 0.785398163], ['ATAN2(-1,-1)', -2.35619449], ['ATAN2(0,0)', err('#DIV/0!')],
  ['ACOSH(10)', 2.993222846], ['ASINH(10)', 2.99822295], ['ATANH(0.76159416)', 1.00000001, 1e-7], ['SINH(1)', 1.175201194], ['COSH(4)', 27.30823284], ['TANH(-2)', -0.96402758],
  ['COT(30)', -0.156119952], ['COTH(2)', 1.037314721], ['ACOT(2)', 0.463647609], ['ACOTH(6)', 0.168236118], ['CSC(15)', 1.537780562], ['CSCH(1.5)', 0.469642441], ['SEC(45)', 1.903594407], ['SECH(45)', 5.73e-20, 1e-2], ['COT(0)', err('#DIV/0!')],
]));
test('πίνακες και βάσεις', () => {
  near(calc('MDETERM({3,6,1;1,1,0;3,10,2})'), 1, 1e-12); near(calc('MDETERM({1,3,8,5;1,3,6,1;1,1,1,0;7,3,10,2})'), 88, 1e-12); near(calc('MDETERM({3,6;1,1})'), -3);
  const inv = arr(calc('MINVERSE({4,-1;2,0})')); near(inv[0][0], 0); near(inv[0][1], 0.5); near(inv[1][0], -1); near(inv[1][1], 2);
  near(arr(calc('MMULT({1,3;7,2},{2,0;0,2})')), [[2, 6], [14, 4]]); near(arr(calc('MUNIT(2)')), [[1, 0], [0, 1]]);
  near(calc('MINVERSE({1,2;2,4})'), err('#NUM!'));
  near(calc('ROMAN(499,0)'), 'CDXCIX'); near(calc('ROMAN(499,1)'), 'LDVLIV'); near(calc('ROMAN(499,2)'), 'XDIX'); near(calc('ROMAN(499,3)'), 'VDIV'); near(calc('ROMAN(499,4)'), 'ID'); near(calc('ROMAN(1993)'), 'MCMXCIII');
  near(calc('ARABIC("LVII")'), 57); near(calc('ARABIC("mcmxii")'), 1912); near(calc('ARABIC("-MMXI")'), -2011);
  near(calc('BASE(7,2)'), '111'); near(calc('BASE(100,16)'), '64'); near(calc('BASE(15,2,10)'), '0000001111');
  near(calc('DECIMAL("FF",16)'), 255); near(calc('DECIMAL("111",2)'), 7); near(calc('DECIMAL("zap",36)'), 45745);
  near(arr(calc('SEQUENCE(2,3,10,5)')), [[10, 15, 20], [25, 30, 35]]);
  const r = calc('RANDARRAY(3,2,1,6,TRUE)'); const d = arr(r); near(d.length, 3); for (const row of d) for (const v of row) { if (v < 1 || v > 6 || !Number.isInteger(v)) throw new Error('RANDARRAY εκτός ορίων'); }
  const x = calc('RANDBETWEEN(5,7)'); if (x < 5 || x > 7) throw new Error('RANDBETWEEN');
});
test('SUMIF/SUMIFS/SUBTOTAL/AGGREGATE', () => {
  const wb = book({ A1: 100000, A2: 200000, A3: 300000, A4: 400000, B1: 7000, B2: 14000, B3: 21000, B4: 28000, C1: 250000 });
  near(calc('SUMIF(A1:A4,">160000",B1:B4)', wb), 63000); near(calc('SUMIF(A1:A4,">160000")', wb), 900000); near(calc('SUMIF(A1:A4,300000,B1:B4)', wb), 21000);
  near(calc('SUMIF(A1:A4,">" & C1,B1:B4)', wb), 49000);
  const w2 = book({ A1: 'Vegetables', A2: 'Vegetables', A3: 'Fruits', A4: '', A5: 'Vegetables', A6: 'Fruits', B1: 'Tomatoes', B2: 'Celery', B3: 'Oranges', B4: 'Butter', B5: 'Carrots', B6: 'Apples', C1: 2300, C2: 5500, C3: 800, C4: 400, C5: 4200, C6: 1200 });
  near(calc('SUMIF(A1:A6,"Fruits",C1:C6)', w2), 2000); near(calc('SUMIF(A1:A6,"Vegetables",C1:C6)', w2), 12000); near(calc('SUMIF(B1:B6,"*es",C1:C6)', w2), 4300); near(calc('SUMIF(A1:A6,"",C1:C6)', w2), 400);
  const w3 = book({ A1: 5, A2: 4, A3: 15, A4: 3, A5: 22, A6: 12, A7: 10, A8: 33, B1: 'Apples', B2: 'Apples', B3: 'Artichokes', B4: 'Artichokes', B5: 'Bananas', B6: 'Bananas', B7: 'Carrots', B8: 'Carrots', C1: 'Tom', C2: 'Sarah', C3: 'Tom', C4: 'Sarah', C5: 'Tom', C6: 'Sarah', C7: 'Tom', C8: 'Sarah' });
  near(calc('SUMIFS(A1:A8,B1:B8,"=A*",C1:C8,"Tom")', w3), 20); near(calc('SUMIFS(A1:A8,B1:B8,"<>Bananas",C1:C8,"Tom")', w3), 30);
  const w4 = book({ A1: 120, A2: 10, A3: 150, A4: 23, B1: '=SUBTOTAL(9,A1:A4)', B2: '=SUBTOTAL(1,A1:A4)', C1: '#DIV/0!', C2: 72, C3: 30, C4: '#NUM!', C5: 31, C6: 96, C7: 32, C8: 81, C9: 33, C10: 53, C11: 34 });
  near(wb.get ? w4.get('B1') : 0, 303); near(w4.get('B2'), 75.75);
  near(calc('SUBTOTAL(9,A1:A4,B1)', w4), 303);
  near(calc('AGGREGATE(4,6,C1:C11)', w4), 96); near(calc('AGGREGATE(14,6,C1:C11,3)', w4), 72); near(calc('AGGREGATE(15,6,C1:C11)', w4), err('#VALUE!')); near(calc('AGGREGATE(12,6,C1:C11)', w4), 34); near(calc('MAX(C1:C11)', w4), err('#DIV/0!'));
  w4.sheets[0].rows.set(1, { hidden: true });
  near(calc('SUBTOTAL(109,A1:A4)', w4), 293); near(calc('SUBTOTAL(9,A1:A4)', w4), 303);
});
