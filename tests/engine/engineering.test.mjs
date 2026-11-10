import { test } from 'node:test';
import { cases, err } from './helpers.mjs';
test('βάσεις και bits', (t) => cases(t, [
  ['BIN2DEC("1100100")', 100], ['BIN2DEC("1111111111")', -1], ['BIN2DEC("1000000000")', -512], ['BIN2HEX("11111011",4)', '00FB'], ['BIN2HEX("1110")', 'E'], ['BIN2HEX("1111111111")', 'FFFFFFFFFF'], ['BIN2OCT("1001",3)', '011'], ['BIN2OCT("1111111111")', '7777777777'], ['BIN2DEC("12")', err('#NUM!')],
  ['DEC2BIN(9,4)', '1001'], ['DEC2BIN(-100)', '1110011100'], ['DEC2BIN(512)', err('#NUM!')], ['DEC2HEX(100,4)', '0064'], ['DEC2HEX(-54)', 'FFFFFFFFCA'], ['DEC2HEX(28)', '1C'], ['DEC2HEX(64,1)', err('#NUM!')], ['DEC2OCT(58,3)', '072'], ['DEC2OCT(-100)', '7777777634'],
  ['HEX2BIN("F",8)', '00001111'], ['HEX2BIN("B7")', '10110111'], ['HEX2BIN("FFFFFFFFFF")', '1111111111'], ['HEX2DEC("A5")', 165], ['HEX2DEC("FFFFFFFF5B")', -165], ['HEX2DEC("3DA408B9")', 1034160313], ['HEX2OCT("F",3)', '017'], ['HEX2OCT("3B4E")', '35516'], ['HEX2OCT("FFFFFFFF00")', '7777777400'],
  ['OCT2BIN("3",3)', '011'], ['OCT2BIN("7777777000")', '1000000000'], ['OCT2DEC("54")', 44], ['OCT2DEC("7777777533")', -165], ['OCT2HEX("100",4)', '0040'], ['OCT2HEX("7777777533")', 'FFFFFFFF5B'],
  ['BITAND(1,5)', 1], ['BITAND(13,25)', 9], ['BITOR(23,10)', 31], ['BITXOR(5,3)', 6], ['BITLSHIFT(4,2)', 16], ['BITRSHIFT(13,2)', 3], ['BITAND(-1,2)', err('#NUM!')],
  ['DELTA(5,4)', 0], ['DELTA(5,5)', 1], ['DELTA(0.5,0)', 0], ['GESTEP(5,4)', 1], ['GESTEP(5,5)', 1], ['GESTEP(-4,-5)', 1], ['GESTEP(-1)', 0],
]));
test('erf/Bessel', (t) => cases(t, [
  ['ERF(0.745)', 0.70792892], ['ERF(1)', 0.84270079], ['ERF(0,1)', 0.84270079], ['ERFC(1)', 0.15729921], ['ERF.PRECISE(0.745)', 0.70792892], ['ERFC.PRECISE(1)', 0.15729921], ['ERFC(4)', 1.541725790e-8, 1e-6],
  ['BESSELJ(1.9,2)', 0.329925829, 1e-6], ['BESSELI(1.5,1)', 0.981666428, 1e-7], ['BESSELK(1.5,1)', 0.277387804, 1e-7], ['BESSELY(2.5,1)', 0.145918138, 1e-7], ['BESSELJ(30,0)', -0.086367983, 1e-6], ['BESSELY(1,0)', 0.088256964, 1e-7],
]));
import { calc, near } from './helpers.mjs';
/** Οι μιγαδικοί συγκρίνονται αριθμητικά (το ίδιο το Excel διαφέρει στο 15ο ψηφίο). */
const cx = (s) => { const re = calc(`IMREAL("${s}")`); const im = calc(`IMAGINARY("${s}")`); return [re, im]; };
function cpx(list) { for (const [f, exp] of list) { const v = calc(f); if (typeof exp !== 'string' || typeof v !== 'string') { near(v, exp, 1e-8, f); continue; } const [a, b] = cx(v); const [c, d] = cx(exp); near(a, c, 1e-12, f); near(b, d, 1e-12, f); } }
test('μιγαδικοί', () => cpx([
  ['COMPLEX(3,4)', '3+4i'], ['COMPLEX(3,4,"j")', '3+4j'], ['COMPLEX(0,1)', 'i'], ['COMPLEX(1,0)', '1'], ['COMPLEX(0,-1)', '-i'],
  ['IMABS("5+12i")', 13], ['IMAGINARY("3+4i")', 4], ['IMAGINARY("0-j")', -1], ['IMAGINARY(4)', 0], ['IMAGINARY("i")', 1], ['IMREAL("6-9i")', 6], ['IMARGUMENT("3+4i")', 0.92729522], ['IMCONJUGATE("3+4i")', '3-4i'],
  ['IMCOS("1+i")', '0.833730025131149-0.988897705762865i'], ['IMSIN("4+3i")', '-7.61923172032141-6.548120040911i'], ['IMDIV("-238+240i","10+24i")', '5+12i'], ['IMEXP("1+i")', '1.46869393991589+2.28735528717884i'],
  ['IMLN("3+4i")', '1.6094379124341+0.927295218001612i'], ['IMLOG10("3+4i")', '0.698970004336019+0.402719196273373i'], ['IMLOG2("3+4i")', '2.32192809488736+1.33780421245098i'],
  ['IMPOWER("2+3i",3)', '-46+9i'], ['IMPRODUCT("3+4i","5-3i")', '27+11i'], ['IMPRODUCT("1+2i",30)', '30+60i'], ['IMSQRT("1+i")', '1.09868411346781+0.455089860562227i'],
  ['IMSUB("13+4i","5+3i")', '8+i'], ['IMSUM("3+4i","5-3i")', '8+i'], ['IMTAN("4+3i")', '0.00490825806749606+1.00070953606723i'], ['IMSINH("4+3i")', '-27.0168132580039+3.85373803791938i'], ['IMCOSH("4+3i")', '-27.0349456030742+3.85115333481178i'],
  ['IMSEC("4+3i")', '-0.0652940278579471-0.0752249603027732i'], ['IMCSC("4+3i")', '-0.0754898329158637+0.0648774713706355i'], ['IMCOT("4+3i")', '0.0049011823943045-0.999266927805902i'],
  ['IMSUB("1+i","1+j")', err('#VALUE!')],
]));
test('μιγαδικοί: ακριβής μορφή', (t) => cases(t, [['IMPOWER("2+3i",3)', '-46+9i'], ['IMPRODUCT("3+4i","5-3i")', '27+11i'], ['IMSUM("3+4i","5-3i")', '8+i'], ['IMDIV("-238+240i","10+24i")', '5+12i']]));
test('CONVERT', (t) => cases(t, [
  ['CONVERT(1,"lbm","kg")', 0.45359237], ['CONVERT(68,"F","C")', 20], ['CONVERT(2.5,"ft","sec")', err('#N/A')], ['CONVERT(CONVERT(100,"ft","m"),"ft","m")', 9.290304], ['CONVERT(1,"km","m")', 1000], ['CONVERT(100,"C","K")', 373.15],
  ['CONVERT(1,"mi","km")', 1.609344], ['CONVERT(1,"hr","mn")', 60], ['CONVERT(1,"gal","l")', 3.785411784], ['CONVERT(1,"kbyte","bit")', 8000], ['CONVERT(1,"kibyte","byte")', 1024], ['CONVERT(1,"m2","ft2")', 10.7639104167097], ['CONVERT(1,"atm","Pa")', 101325], ['CONVERT(1,"kW","W")', 1000],
]));
