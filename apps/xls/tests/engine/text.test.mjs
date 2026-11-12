import { test } from 'node:test';
import { cases, calc, near, err, arr } from './helpers.mjs';
test('TEXT και μορφές', (t) => cases(t, [
  ['TEXT(0.285,"0.0%")', '28.5%'], ['TEXT(1234.567,"$#,##0.00")', '$1,234.57'], ['TEXT(4.34,"# ?/?")', '4 1/3'], ['TEXT(12200000,"0.00E+00")', '1.22E+07'], ['TEXT(0.000123,"0.00E+00")', '1.23E-04'],
  ['TEXT(1234,"0000000")', '0001234'], ['TEXT(DATE(2012,3,14),"mmmm d, yyyy")', 'March 14, 2012'], ['TEXT(DATE(2012,3,14),"ddd dd/mm/yy")', 'Wed 14/03/12'], ['TEXT(0.5,"h:mm AM/PM")', '12:00 PM'], ['TEXT(0.75,"hh:mm:ss")', '18:00:00'],
  ['TEXT(1.5,"[h]:mm")', '36:00'], ['TEXT(-5,"0;(0)")', '(5)'], ['TEXT(0,"0;-0;""zero""")', 'zero'], ['TEXT(1234567,"#,##0,")', '1,235'], ['TEXT(1234567,"0.0,,""M""")', '1.2M'],
  ['TEXT(5,"00.00")', '05.00'], ['TEXT(0.5,"#.##")', '.5'], ['TEXT(3,"#.##")', '3.'], ['TEXT(12345.678,"#,##0.0")', '12,345.7'], ['TEXT(-1234.5,"#,##0.00")', '-1,234.50'],
  ['TEXT(150,"[>100]""big"";""small""")', 'big'], ['TEXT(50,"[>100]""big"";""small""")', 'small'], ['TEXT("abc","@""!""")', 'abc!'], ['TEXT(0.3333,"# ??/??")', '  1/3 '],
  ['TEXT(45000.75,"yyyy-mm-dd hh:mm")', '2023-03-15 18:00'], ['TEXT(1,"General")', '1'], ['TEXT(1/3,"General")', '0.333333333333333'], ['TEXT(0.123456,"0.00%")', '12.35%'], ['TEXT(3.5,"$0.00 ""each""")', '$3.50 each'],
  ['TEXT(1.25,"# ?/4")', '1 1/4'], ['TEXT(1.3,"# ?/4")', '1 1/4'], ['TEXT(0.6,"?/?")', '3/5'], ['TEXT(2.9,"0")', '3'], ['TEXT(-0.4,"0")', '-0'],
]));
test('κείμενο', (t) => cases(t, [
  ['FIXED(1234.567,1)', '1,234.6'], ['FIXED(1234.567,-1)', '1,230'], ['FIXED(-1234.567,-1,TRUE)', '-1230'], ['FIXED(44.332)', '44.33'],
  ['DOLLAR(1234.567,2)', '$1,234.57'], ['DOLLAR(-1234.567,-2)', '($1,200)'], ['DOLLAR(-0.123,4)', '($0.1230)'], ['DOLLAR(99.888)', '$99.89'],
  ['PROPER("this is a TITLE")', 'This Is A Title'], ['PROPER("2-way street")', '2-Way Street'], ['PROPER("76BudGet")', '76Budget'], ['PROPER("καλή μέρα")', 'Καλή Μέρα'],
  ['TRIM(" First   Quarter Earnings ")', 'First Quarter Earnings'], ['UPPER("total")', 'TOTAL'], ['LOWER("E. E. Cummings")', 'e. e. cummings'],
  ['SUBSTITUTE("Quarter 1, 2008","1","2",1)', 'Quarter 2, 2008'], ['SUBSTITUTE("Quarter 1, 2011","1","2",3)', 'Quarter 1, 2012'], ['SUBSTITUTE("Sales Data","Sales","Cost")', 'Cost Data'],
  ['REPLACE("abcdefghijk",6,5,"*")', 'abcde*k'], ['REPLACE("2009",3,2,"10")', '2010'], ['REPLACE("123456",1,3,"@")', '@456'],
  ['FIND("M","Miriam McGovern")', 1], ['FIND("m","Miriam McGovern")', 6], ['FIND("M","Miriam McGovern",3)', 8], ['FIND("z","abc")', err('#VALUE!')],
  ['SEARCH("e","Statements",6)', 7], ['SEARCH("margin","Profit Margin")', 8], ['SEARCH("?a","Xbaz")', 2], ['SEARCH("~*","a*b")', 2],
  ['MID("Fluid Flow",1,5)', 'Fluid'], ['MID("Fluid Flow",7,20)', 'Flow'], ['MID("Fluid Flow",20,5)', ''], ['LEFT("Sale Price",4)', 'Sale'], ['LEFT("Sweden")', 'S'], ['RIGHT("Sale Price",5)', 'Price'], ['RIGHT("Stock Number")', 'r'],
  ['LEN("Phoenix, AZ")', 11], ['LEN("")', 0], ['LEN("     One   ")', 11], ['REPT("*-",3)', '*-*-*-'], ['EXACT("word","Word")', false], ['EXACT("w","w")', true],
  ['CHAR(65)', 'A'], ['CHAR(33)', '!'], ['CHAR(128)', '€'], ['CODE("A")', 65], ['CODE("!")', 33], ['CODE("€")', 128], ['UNICODE("B")', 66], ['UNICHAR(66)', 'B'], ['UNICODE("Ω")', 937],
  ['TEXTJOIN(", ",TRUE,"a","","b")', 'a, b'], ['TEXTJOIN(", ",FALSE,"a","","b")', 'a, , b'], ['TEXTJOIN({"-","+"},TRUE,1,2,3,4)', '1-2+3-4'], ['CONCAT("a",{1,2})', 'a12'], ['CONCATENATE("Stream population for ","brook"," is ",32,"/mile")', 'Stream population for brook is 32/mile'], ['"a"&1&TRUE', 'a1TRUE'],
  ['TEXTBEFORE("Red riding hood\'s, red hood","hood")', 'Red riding '], ['TEXTAFTER("Red riding hood\'s, red hood","hood")', "'s, red hood"], ['TEXTAFTER("Red riding hood\'s, red hood","HOOD",1,1)', "'s, red hood"], ['TEXTAFTER("Red riding hood\'s, red hood","hood",2)', ''], ['TEXTBEFORE("Red riding hood","x")', err('#N/A')], ['TEXTBEFORE("Red riding hood","x",,,,"-")', '-'], ['TEXTBEFORE("a b c"," ",-1)', 'a b'],
  ['VALUE("$1,000")', 1000], ['VALUE("16:48:00")-VALUE("12:00:00")', 0.2], ['VALUE("12%")', 0.12], ['VALUE("abc")', err('#VALUE!')], ['VALUE("(50)")', -50],
  ['NUMBERVALUE("2.500,27",",",".")', 2500.27], ['NUMBERVALUE("3.5%")', 0.035], ['NUMBERVALUE("1 234,5",",")', 1234.5],
  ['CLEAN(CHAR(9)&"Monthly report"&CHAR(10))', 'Monthly report'], ['T("Rainfall")', 'Rainfall'], ['T(19)', ''], ['T(TRUE)', ''],
  ['REGEXEXTRACT("abc123def","[0-9]+")', '123'], ['REGEXTEST("abc","^A",1)', true], ['REGEXTEST("abc","^A")', false], ['REGEXREPLACE("a1b2","[0-9]","#")', 'a#b#'], ['REGEXREPLACE("a1b2","[0-9]","#",2)', 'a1b#'],
  ['VALUETOTEXT("x",1)', '"x"'], ['ARRAYTOTEXT({1,"b";TRUE,2})', '1, b, TRUE, 2'], ['ARRAYTOTEXT({1,"b";TRUE,2},1)', '{1,"b";TRUE,2}'], ['ASC("ＡＢＣ")', 'ABC'],
]));
test('TEXTSPLIT', () => {
  near(arr(calc('TEXTSPLIT("Dakota Ken Mike"," ")')), [['Dakota', 'Ken', 'Mike']]);
  near(arr(calc('TEXTSPLIT("1,2,3;4,5,6",",",";")')), [['1', '2', '3'], ['4', '5', '6']]);
  const r = arr(calc('TEXTSPLIT("a,b;c",",",";")')); near(r[0], ['a', 'b']); near(r[1][0], 'c'); near(r[1][1], err('#N/A'));
  near(arr(calc('TEXTSPLIT("a,,b",",",,TRUE)')), [['a', 'b']]);
  near(arr(calc('REGEXEXTRACT("a1b22c333","[0-9]+",1)')), [['1'], ['22'], ['333']]);
});
