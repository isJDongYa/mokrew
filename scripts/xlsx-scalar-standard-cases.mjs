/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
export const scalarFormulaFixtures = ['xlsx-40-standard-scalar-formulas.xlsx'];
export const scalarSheetName = 'Formula checks';
export const activationCell = 'E2';
// The clauses below are in ECMA-376 Part 1 §18.17.7. Expected values use the normative
// function definitions where a worked example has a sign, magnitude or range-shape erratum.
export const scalarFormulaCases = [
  [21, 'AVERAGEIFS(K8:K11,K8:K11,"<>Incomplete",K8:K11,">80")', 87.5],
  [21, 'AVERAGEIFS(I8:I11,I8:I11,">70",I8:I11,"<90")', 80.5],
  [21, 'AVERAGEIFS(I8:I11,I8:I11,">100")', '#DIV/0!'],
  [22, 'BAHTTEXT(1234)', 'หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน'],
  [22, 'BAHTTEXT(21.25)', 'ยี่สิบเอ็ดบาทยี่สิบห้าสตางค์'],
  [22, 'BAHTTEXT(-0.25)', 'ลบยี่สิบห้าสตางค์'],
  [28, 'BETAINV(0.5,1,2)', 1 - Math.sqrt(.5)],
  [28, 'BETAINV(0.5,1,2,-4.5,7.3)', -4.5 + (7.3 + 4.5) * (1 - Math.sqrt(.5))],
  [28, 'BETAINV(0,2,3,4,9)', '#NUM!'],
  [35, 'CHAR(65)', 'A'],
  [35, 'CHAR(H26)', 'A'],
  [35, 'CHAR(0)', '#VALUE!'],
  [40, 'CLEAN("A"&CHAR(2)&"BC")', 'ABC'],
  [40, 'CLEAN(CHAR(9)&"north"&CHAR(31)&"gate")', 'northgate'],
  [41, 'CODE("abc")', 97],
  [41, 'CODE(CHAR(128))', 128],
  [41, 'CODE("")', '#VALUE!'],
  [55, 'COUNTIF(H5:K5,"=10")', 2],
  [55, 'COUNTIF(H5:K5,">5")', 3],
  [55, 'COUNTIF(H6:K6,"*es")', 3],
  [55, 'COUNTIF(H6:K6,"??a*")', 2],
  [88, 'DELTA(10.5,10.5)', 1],
  [88, 'DELTA(10.5,10.6)', 0],
  [88, 'DELTA(0)', 1],
  [94, 'DOLLAR(1234.567)', '$1,234.57'],
  [94, 'DOLLAR(-1234.567,4)', '($1,234.5670)'],
  [94, 'DOLLAR(1234.567,-2)', '$1,200'],
  [104, 'ECMA.CEILING(4.3,2)', 6],
  [104, 'ECMA.CEILING(4.3,-2)', '#NUM!'],
  [104, 'ECMA.CEILING(-4.3,2)', -4],
  [104, 'ECMA.CEILING(-4.3,-2)', -6],
  [123, 'FISHERINV(-0.43)', -0.4053213086894629],
  [123, 'FISHERINV(0.578)', 0.521210268886687],
  [124, 'FIXED(1234567)', '1,234,567.00'],
  [124, 'FIXED(1234567.555555,4,TRUE)', '1234567.5556'],
  [124, 'FIXED(.555555,10)', '0.5555550000'],
  [124, 'FIXED(1234567,-3)', '1,235,000'],
  [124, 'FIXED(24.125,,TRUE)', '24.13'],
  [136, 'GESTEP(5.6,-4.3)', 1],
  [136, 'GESTEP(5.6,5.6)', 1],
  [136, 'GESTEP(-5.6)', 0],
  [139, 'HARMEAN(4.6,5.8,8.3,7)', 4 / (1 / 4.6 + 1 / 5.8 + 1 / 8.3 + 1 / 7)],
  [139, 'HARMEAN(10.5,{5.3,2.9},"12")', 4 / (1 / 10.5 + 1 / 5.3 + 1 / 2.9 + 1 / 12)],
  [139, 'HARMEAN(4,0,8)', '#NUM!'],
  [150, 'IMAGINARY("3+4i")', 4],
  [150, 'IMAGINARY("-2.5-34.6j")', -34.6],
  [157, 'LEFT(IMLOG10("3+4i"),10)', '0.69897000'],
  [157, 'IMAGINARY(IMLOG10("3+4i"))', Math.atan2(4, 3) / Math.LN10],
  [157, 'IMREAL(IMLOG10("-2.5-34.6j"))', Math.log10(Math.hypot(2.5, 34.6))],
  [177, 'ISEVEN(12.456)', true],
  [177, 'ISEVEN(H27)', false],
  [177, 'ISEVEN("not numeric")', '#VALUE!'],
  [182, 'ISO.CEILING(4.3)', 5],
  [182, 'ISO.CEILING(-4.3)', -4],
  [182, 'ISO.CEILING(4.3,-2)', 6],
  [182, 'ISO.CEILING(-4.3,-2)', -4],
  [183, 'ISODD(12.456)', false],
  [183, 'ISODD(H27)', true],
  [206, 'MAXA(10.4,{-3.5,12.6})', 12.6],
  [206, 'MAXA(-10,-12,-15,H28)', 0],
  [206, 'MAXA({0,TRUE,FALSE})', 1],
  [213, 'MINA(10.4,{-3.5,12.6})', -3.5],
  [213, 'MINA(10,12,15,H28)', 0],
  [213, 'MINA({0,TRUE,FALSE})', 0],
  [222, 'MULTINOMIAL(2)', 1],
  [222, 'MULTINOMIAL(2,3,4)', 1260],
  [222, 'MULTINOMIAL(H29:H31)', 1260],
  [222, 'MULTINOMIAL(3,-1)', '#NUM!'],
  [226, 'NETWORKDAYS(DATE(2006,1,1),DATE(2006,1,31))', 22],
  [226, 'NETWORKDAYS(DATE(2006,1,31),DATE(2006,1,1))', -22],
  [226, 'NETWORKDAYS(DATE(2006,1,1),DATE(2006,2,1),{"2006/1/2","2006/1/16"})', 21],
  [227, 'NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))', 22],
  [227, 'NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,{"2006/1/2","2006/1/16"})', 22],
  [227, 'NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0000110",{"2006/1/2","2006/1/16"})', 22],
  [234, 'NOW()', { volatile: 'time' }],
  [262, 'PROPER("12aBC d123aD#$%sd^")', '12Abc D123Ad#$%Sd^'],
  [262, 'PROPER("éCOLE a-b c2d")', 'École A-B C2D'],
  [267, 'RAND()', { volatile: 'random' }],
  [268, 'RANDBETWEEN(1,6)', { volatile: 'between', low: 1, high: 6 }],
  [268, 'RANDBETWEEN(-10,10)', { volatile: 'between', low: -10, high: 10 }],
  [268, 'RANDBETWEEN(7,7)', 7],
  [268, 'RANDBETWEEN(5,2)', '#NUM!'],
  [274, 'REPT("ABC",3)', 'ABCABCABC'],
  [274, 'LEN(REPT("ABC",0))', 0],
  [274, 'REPT("ABC",-1)', '#VALUE!'],
  [274, 'REPT("ABC",32768)', '#VALUE!'],
  [277, 'ROMAN(499,0)', 'CDXCIX'],
  [277, 'ROMAN(499,1)', 'LDVLIV'],
  [277, 'ROMAN(499,2)', 'XDIX'],
  [277, 'ROMAN(499,3)', 'VDIV'],
  [277, 'ROMAN(499,4)', 'ID'],
  [277, 'ROMAN(2013)', 'MMXIII'],
  [277, 'ROMAN(4000)', '#VALUE!'],
  [288, 'SERIESSUM(PI()/4,0,2,H33:H36)', .7071032148228457],
  [288, 'SERIESSUM(2,1,1,{1,2,3})', 34],
  [305, 'SUBTOTAL(2,H19:H22)', 3],
  [305, 'SUBTOTAL(4,H19:H22)', 5],
  [305, 'SUBTOTAL(106,H19:H22)', 30],
  [305, 'SUBTOTAL(0,H19:H22)', '#NUM!'],
  [308, 'SUMIFS(I14:I17,H14:H17,"=Julie")', 353],
  [308, 'SUMIFS(I14:I17,H14:H17,"=Julie",H14:H17,"=Hans")', 0],
  [308, 'SUMIFS(I14:I17,H14:H17,"=Julie",J14:J17,"<25")', 353],
  [311, 'SUMX2MY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', -55],
  [311, 'SUMX2MY2({2,3,9;1,8,7},{6,5,11;7,5,4})', -64],
  [326, 'TODAY()', { volatile: 'date' }],
  [336, 'USDOLLAR(1234.567)', '$1,234.57'],
  [336, 'USDOLLAR(1234.567,-2)', '$1,200'],
  [336, 'USDOLLAR(-1234.567,4)', '($1,234.5670)'],
  [337, 'VALUE("123.456")', 123.456],
  [337, 'VALUE("$1,000")', 1000],
  [337, 'VALUE("23-Mar-2002")', 37338],
  [337, 'VALUE("16:48:00")-VALUE("12:17:12")', (4 * 3600 + 30 * 60 + 48) / 86400],
  [337, 'VALUE("(1,000.25)")', -1000.25],
  [337, 'VALUE("12.5%")', .125],
  [337, 'VALUE("wrong number")', '#VALUE!'],
  [345, 'WEEKNUM(DATE(2006,1,1),1)', 1],
  [345, 'WEEKNUM(DATE(2006,2,1),2)', 6],
  [345, 'WEEKNUM(DATE(2006,1,4),21)', 1],
  [348, 'WORKDAY.INTL(DATE(2006,1,1),0)', 38718],
  [348, 'WORKDAY.INTL(DATE(2006,1,1),10,7)', 38732],
  [348, 'WORKDAY.INTL(DATE(2006,1,1),20,"0000011",{"2006/1/2","2006/1/16"})', 38748],
];
export const expectedCaseFormula = formula => 'IF($E$2=0,"Pending",' + formula + ')';
export const scalarFunctionName = (clause, formula) => clause === 157 ? 'IMLOG10' : formula.split('(')[0];
export const caseId = clause => 'XLSX-V' + String(clause + 28).padStart(3, '0');
export const scalarCaseRow = index => index + 5;
export const scalarCell = index => 'D' + scalarCaseRow(index);

export function matchScalarValue(actual, expected, clock = () => new Date()) {
  if (typeof expected === 'object') {
    if (typeof actual !== 'number') return false;
    if (expected.volatile === 'random') return actual >= 0 && actual < 1;
    if (expected.volatile === 'between') return Number.isInteger(actual) && actual >= expected.low && actual <= expected.high;
    const now = clock();
    const serial = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate(), now.getHours(), now.getMinutes(), now.getSeconds())
      / 86_400_000 + 25_569;
    return expected.volatile === 'date' ? Math.floor(serial) === actual : Math.abs(actual - serial) < 30 / 86_400;
  }
  return typeof expected === 'number' ? typeof actual === 'number' && Math.abs(actual - expected) <= Math.max(1e-10, Math.abs(expected) * 2e-9)
    : actual === expected;
}
