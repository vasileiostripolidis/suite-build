import { test } from 'node:test';
import { cases, calc, near, err, arr, book } from './helpers.mjs';
test('λογικές', (t) => cases(t, [
  ['AND(TRUE,FALSE)', false], ['AND(1,2)', true], ['AND({TRUE,TRUE})', true], ['AND("a")', err('#VALUE!')], ['OR(FALSE,0,1)', true], ['OR({FALSE,FALSE})', false],
  ['XOR(3>0,2<9)', false], ['XOR(3>12,4>6)', false], ['XOR(3>12,4<6)', true], ['NOT(FALSE)', true], ['NOT(1+1=2)', false],
  ['IF(1>2,"a","b")', 'b'], ['IF(1<2,"a")', 'a'], ['IF(1>2,"a")', false], ['IF(TRUE,,1)', 0], ['IF(1>2,1/0,5)', 5], ['IF("x",1,2)', err('#VALUE!')],
  ['IFS(1>2,"a",2>1,"b")', 'b'], ['IFS(1>2,"a")', err('#N/A')], ['IFS(1>2,"a",TRUE,"z")', 'z'],
  ['IFERROR(1/0,"x")', 'x'], ['IFERROR(5,"x")', 5], ['IFNA(NA(),"n")', 'n'], ['IFNA(1/0,"n")', err('#DIV/0!')],
  ['SWITCH(2,1,"a",2,"b")', 'b'], ['SWITCH(3,1,"a",2,"b")', err('#N/A')], ['SWITCH(3,1,"a",2,"b","def")', 'def'], ['SWITCH("B","a",1,"b",2)', 2],
  ['LET(x,5,y,x*2,x+y)', 15], ['LET(x,1,LET(x,2,x)+x)', 3], ['LAMBDA(a,b,a*b)(3,4)', 12], ['LAMBDA(x,x+1)', err('#CALC!')], ['LAMBDA(a,b,IF(ISOMITTED(b),a,a+b))(1)', 1], ['LAMBDA(a,b,IF(ISOMITTED(b),a,a+b))(1,2)', 3],
  ['LET(f,LAMBDA(n,n*n),f(7))', 49], ['REDUCE(0,{1,2,3,4},LAMBDA(a,b,a+b))', 10], ['REDUCE(1,{1,2,3,4},LAMBDA(a,b,a*b))', 24],
]));
test('υψηλής τάξης και πίνακες', () => {
  near(arr(calc('MAP({1,2;3,4},LAMBDA(x,x*10))')), [[10, 20], [30, 40]]); near(arr(calc('MAP({1,2},{3,4},LAMBDA(a,b,a+b))')), [[4, 6]]);
  near(arr(calc('SCAN(0,{1,2,3},LAMBDA(a,b,a+b))')), [[1, 3, 6]]); near(arr(calc('BYROW({1,2;3,4},LAMBDA(r,SUM(r)))')), [[3], [7]]); near(arr(calc('BYCOL({1,2;3,4},LAMBDA(c,MAX(c)))')), [[3, 4]]);
  near(arr(calc('MAKEARRAY(2,3,LAMBDA(r,c,r*c))')), [[1, 2, 3], [2, 4, 6]]);
  near(arr(calc('IF({1,0,1},"y","n")')), [['y', 'n', 'y']]); near(arr(calc('IFERROR({1,0}/{0,1},-1)')), [[-1, 0]]);
  const wb = book({ A1: 3, A2: 5 }); wb.defineName('Square', '=LAMBDA(x,x*x)'); near(calc('Square(A2)', wb), 25);
  wb.defineName('Fact', '=LAMBDA(n,IF(n<=1,1,n*Fact(n-1)))'); near(calc('Fact(5)', wb), 120);
});
