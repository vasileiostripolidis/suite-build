import { test } from 'node:test';
import { cases, calc, near, err, arr, book } from './helpers.mjs';
const C = '{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11}';
const P = '{4.14,4.19,5.17,5.77,6.39}', R = '{"red","orange","yellow","green","blue"}';
test('MATCH/VLOOKUP/HLOOKUP/LOOKUP/INDEX/ADDRESS', (t) => cases(t, [
  ['MATCH(39,{25;38;40;41},1)', 2], ['MATCH(41,{25;38;40;41},0)', 4], ['MATCH(40,{25;38;40;41},-1)', err('#N/A')], ['MATCH(40,{41;40;38;25},-1)', 2], ['MATCH("b*",{"abc";"bcd";"cde"},0)', 2], ['MATCH("BCD",{"abc";"bcd"},0)', 2],
  [`HLOOKUP("Axles",${C},2,TRUE)`, 4], [`HLOOKUP("Bearings",${C},3,FALSE)`, 7], [`HLOOKUP("B",${C},3,TRUE)`, 5], [`HLOOKUP("Bolts",${C},4)`, 11], ['HLOOKUP(3,{1,2,3;"a","b","c";"d","e","f"},2,TRUE)', 'c'], [`HLOOKUP("Axles",${C},5,FALSE)`, err('#REF!')],
  [`LOOKUP(4.19,${P},${R})`, 'orange'], [`LOOKUP(5,${P},${R})`, 'orange'], [`LOOKUP(7.66,${P},${R})`, 'blue'], [`LOOKUP(0,${P},${R})`, err('#N/A')], ['LOOKUP("c",{"a","b","c","d";1,2,3,4})', 3], ['LOOKUP("bump",{"a",1;"b",2;"c",3})', 2],
  ['VLOOKUP(1,{0.457,3.55;0.525,3.25;0.606,2.93;0.675,2.75;0.746,2.57;0.835,2.38;0.946,2.17;1.09,1.95;1.29,1.71},2)', 2.17], ['VLOOKUP(0.1,{0.457,3.55;0.525,3.25},2,TRUE)', err('#N/A')], ['VLOOKUP("b",{"a",1;"B",2},2,FALSE)', 2], ['VLOOKUP("x",{"a",1;"B",2},2,FALSE)', err('#N/A')],
  ['INDEX({1,2;3,4},2,2)', 4], ['INDEX({1,2;3,4},1,3)', err('#REF!')], ['INDEX({"a","b","c"},2)', 'b'], ['SUM(INDEX({1,2;3,4},0,2))', 6],
  ['ADDRESS(2,3)', '$C$2'], ['ADDRESS(2,3,2)', 'C$2'], ['ADDRESS(2,3,2,FALSE)', 'R2C[3]'], ['ADDRESS(2,3,1,FALSE,"[Book1]Sheet1")', "'[Book1]Sheet1'!R2C3"], ['ADDRESS(2,3,1,FALSE,"EXCEL SHEET")', "'EXCEL SHEET'!R2C3"], ['ADDRESS(1,16384,4)', 'XFD1'],
  ['CHOOSE(2,"1st","2nd","3rd")', '2nd'], ['CHOOSE(4,"a","b")', err('#VALUE!')], ['SUM(CHOOSE(2,{1,2},{3,4}))', 7],
  ['ROWS({1,2;3,4;5,6})', 3], ['COLUMNS({1,2;3,4;5,6})', 2],
]));
test('αναφορές σε φύλλο', () => {
  const wb = book({ A1: 'Gizmo', A2: 'Widget', A3: 'Sprocket', B1: 10, B2: 20, B3: 30, C1: 'B2', D1: 1.333, D2: 45, D3: 'George', D4: 10, D5: 62 });
  near(calc('INDIRECT(C1)', wb), 20); near(calc('INDIRECT("B"&3)', wb), 30); near(calc('SUM(INDIRECT("B1:B3"))', wb), 60); near(calc('INDIRECT("R2C2",FALSE)', wb), 20); near(calc('INDIRECT("nowhere!!")', wb), err('#REF!'));
  near(calc('SUM(OFFSET(B1,1,0,2,1))', wb), 50); near(calc('OFFSET(A1,2,1)', wb), 30); near(calc('OFFSET(A1,-1,0)', wb), err('#REF!'));
  near(calc('ROW(B3)', wb), 3); near(calc('COLUMN(D1)', wb), 4); near(arr(calc('ROW(A1:A3)', wb)), [[1], [2], [3]]);
  near(calc('AREAS((B1:B3,D1))', wb), 2); near(calc('INDEX((A1:B3,D1:D5),2,1,2)', wb), 45); near(calc('SUM(B1:INDEX(B1:B3,2))', wb), 30);
  near(calc('ISREF(B1)', wb), true); near(calc('ISREF(1)', wb), false);
  near(calc('SUM(B1:B3 B2:C2)', wb), 20); near(calc('SUM(B1 C3)', wb), err('#NULL!'));
  wb.set('E1', '=SUM(B1:B3)'); near(calc('FORMULATEXT(E1)', wb), '=SUM(B1:B3)'); near(calc('ISFORMULA(E1)', wb), true);
});
test('XLOOKUP/XMATCH', () => {
  const wb = book({ A1: 'China', A2: 'India', A3: 'United States', A4: 'Indonesia', B1: 86, B2: 91, B3: 1, B4: 62, C1: 'Beijing', C2: 'New Delhi', C3: 'Washington', C4: 'Jakarta' });
  near(calc('XLOOKUP("India",A1:A4,B1:B4)', wb), 91); near(calc('XLOOKUP("Brazil",A1:A4,B1:B4)', wb), err('#N/A')); near(calc('XLOOKUP("Brazil",A1:A4,B1:B4,"—")', wb), '—');
  near(arr(calc('XLOOKUP("India",A1:A4,B1:C4)', wb)), [[91, 'New Delhi']]); near(calc('XLOOKUP("In*",A1:A4,C1:C4,,2)', wb), 'New Delhi'); near(calc('XLOOKUP("In*",A1:A4,C1:C4,,2,-1)', wb), 'Jakarta');
  const t = book({ A1: 0, A2: 9701, A3: 39476, A4: 84201, A5: 160726, A6: 204101, B1: 0.1, B2: 0.22, B3: 0.24, B4: 0.32, B5: 0.35, B6: 0.37 });
  near(calc('XLOOKUP(46523,A1:A6,B1:B6,0,1,1)', t), 0.32); near(calc('XLOOKUP(46523,A1:A6,B1:B6,0,-1,1)', t), 0.24); near(calc('XLOOKUP(46523,A1:A6,B1:B6,0,-1,2)', t), 0.24); near(calc('XLOOKUP(84201,A1:A6,B1:B6,0,0,2)', t), 0.32);
  near(calc('SUM(XLOOKUP(9701,A1:A6,B1:B6):XLOOKUP(84201,A1:A6,B1:B6))', t), 0.78);
  near(arr(calc('XLOOKUP({9701;0},A1:A6,B1:B6)', t)), [[0.22], [0.1]]);
  near(calc('XMATCH(84201,A1:A6)', t), 4); near(calc('XMATCH(50000,A1:A6,1)', t), 4); near(calc('XMATCH(50000,A1:A6,-1)', t), 3); near(calc('XMATCH(204101,A1:A6,0,-1)', t), 6);
});
test('δυναμικοί πίνακες', () => {
  near(arr(calc('SORT({3;1;2})')), [[1], [2], [3]]); near(arr(calc('SORT({3;1;2},1,-1)')), [[3], [2], [1]]);
  near(arr(calc('SORT({"b",2;"a",3;"c",1},2)')), [['c', 1], ['b', 2], ['a', 3]]); near(arr(calc('SORT({3,1,2},1,1,TRUE)')), [[1, 2, 3]]);
  near(arr(calc('SORTBY({"a";"b";"c"},{3;1;2})')), [['b'], ['c'], ['a']]); near(arr(calc('SORTBY({"a";"b";"c"},{1;1;2},-1,{9;8;7},1)')), [['c'], ['b'], ['a']]);
  near(arr(calc('UNIQUE({1;2;2;3;1})')), [[1], [2], [3]]); near(calc('UNIQUE({1;2;2;3;1},,TRUE)'), 3); near(arr(calc('UNIQUE({"a";"A";"b"})')), [['a'], ['b']]);
  near(arr(calc('FILTER({1;2;3;4},{1;2;3;4}>2)')), [[3], [4]]); near(calc('FILTER({1;2},{FALSE;FALSE},"κανένα")'), 'κανένα'); near(calc('FILTER({1;2},{FALSE;FALSE})'), err('#CALC!'));
  near(arr(calc('FILTER({1,2,3;4,5,6},{1,0,1})')), [[1, 3], [4, 6]]);
  near(arr(calc('TAKE({1,2,3;4,5,6;7,8,9},2)')), [[1, 2, 3], [4, 5, 6]]); near(arr(calc('TAKE({1,2,3;4,5,6;7,8,9},-1,2)')), [[7, 8]]); near(arr(calc('DROP({1,2,3;4,5,6;7,8,9},2,1)')), [[8, 9]]);
  near(arr(calc('CHOOSEROWS({1,2;3,4;5,6},3,1)')), [[5, 6], [1, 2]]); near(arr(calc('CHOOSECOLS({1,2,3;4,5,6},-1)')), [[3], [6]]);
  near(arr(calc('VSTACK({1,2},{3})')), [[1, 2], [3, err('#N/A')]]); near(arr(calc('HSTACK({1;2},{3;4})')), [[1, 3], [2, 4]]);
  near(arr(calc('TOCOL({1,2;3,4})')), [[1], [2], [3], [4]]); near(arr(calc('TOROW({1,2;3,4},0,TRUE)')), [[1, 3, 2, 4]]);
  near(arr(calc('WRAPROWS({1,2,3,4,5},2,0)')), [[1, 2], [3, 4], [5, 0]]); near(arr(calc('WRAPCOLS({1,2,3,4},2)')), [[1, 3], [2, 4]]);
  near(arr(calc('EXPAND({1,2},2,3,"-")')), [[1, 2, '-'], ['-', '-', '-']]); near(arr(calc('TRANSPOSE({1,2,3})')), [[1], [2], [3]]);
  near(arr(calc('{1,2,3}*{10;20}')), [[10, 20, 30], [20, 40, 60]]); near(arr(calc('{1,2}+{1,2,3}')), [[2, 4, err('#N/A')]]);
});
