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
const feed = "'Feed''s inputs'!";
const items = `${feed}A2:A7`;
const rates = `${feed}B2:B7`;
const report = [
  ['V034', [
    ['ADDRESS(5,7,1)', '$G$5'], ['ADDRESS(5,7,2)', 'G$5'], ['ADDRESS(5,7,3)', '$G5'], ['ADDRESS(5,7,4)', 'G5'],
    ['ADDRESS(5,7,,,"Sheet1")', 'Sheet1!$G$5'], ['ADDRESS(5,7,1,FALSE)', 'R5C7'], ['ADDRESS(5,7,2,FALSE)', 'R5C[7]'],
    ['ADDRESS(5,7,3,FALSE)', 'R[5]C7'], ['ADDRESS(5,7,4,FALSE)', 'R[5]C[7]'],
  ]],
  ['V171', [
    ['HLOOKUP("Axles",Tables!A1:C4,2,TRUE)', 4], ['HLOOKUP("Bearings",Tables!A1:C4,3,FALSE)', 7],
    ['HLOOKUP("B",Tables!A1:C4,3,TRUE)', 5], ['HLOOKUP("Bolts",Tables!A1:C4,4)', 11],
    ['HLOOKUP(3,{1,2,3;"a","b","c";"d","e","f"},2,TRUE)', 'c'],
  ]],
  ['V194', [
    ['INDEX({"Apples","Lemons";"Bananas","Pears"},2,2)', 'Pears'],
    ['INDEX({"Apples","Lemons";"Bananas","Pears"},2,1)', 'Bananas'],
    ['INDEX({"Apples","Lemons"},,2)', 'Lemons'], ['INDEX({"Apples";"Bananas"},1)', 'Apples'],
    ['INDEX(Tables!E2:G7,2,3)', 38], ['INDEX((Tables!E2:G4,Tables!E6:G7),2,2,2)', 2.8],
    ['INDEX((Tables!E2:G4,Tables!E6:G7),2,2,1)', .34],
  ]],
  ['V195', [
    ['INDIRECT("Tables!"&Tables!I2)', 1.333], ['INDIRECT("Tables!"&Tables!I3)', 45],
    ['INDIRECT(Tables!I4)', 10], ['INDIRECT("Tables!J"&Tables!I5)', 62], ['INDIRECT("R[-1]C",FALSE)', 62],
  ]],
  ['V230', [
    ['LOOKUP(4.19,Tables!L2:L6,Tables!M2:M6)', 'orange'], ['LOOKUP(5,Tables!L2:L6,Tables!M2:M6)', 'orange'],
    ['LOOKUP(7.66,Tables!L2:L6,Tables!M2:M6)', 'blue'], ['LOOKUP("C",{"a","b","c","d";1,2,3,4})', 3],
    ['LOOKUP("bump",{"a",1;"b",2;"c",3})', 2],
  ]],
  ['V232', [['MATCH(39,{25,38,40,41},1)', 2], ['MATCH(41,{25,38,40,41},0)', 4]]],
  ['V273', [['OFFSET(Tables!S3,2,3,1,1)', 77], ['SUM(OFFSET(Tables!S3:U5,-1,0,3,3))', 45]]],
  ['V371', [['VLOOKUP(1,Tables!O2:Q10,2)', 2.17], ['VLOOKUP(1,Tables!O2:Q10,3,TRUE)', 100],
    ['VLOOKUP(2,Tables!O2:Q10,2,TRUE)', 1.71]]],
];

const behavior = [
  ['V393', [
    [`XLOOKUP("AB-02",${items},${rates})`, 12],
    [`XLOOKUP("AB-02",${items},${rates},,0,-1)`, 16],
    [`XLOOKUP("missing",${items},${rates},"not found")`, 'not found'],
    [`SUM(XLOOKUP("AB-01",${items},${feed}B2:C7))`, 110],
  ]],
  ['V394', [
    [`XMATCH("AB-02",${items},0,-1)`, 3], [`XMATCH("AB-02",${items},0,1)`, 2],
    ['XMATCH(7,{1,4,6,10},-1,2)', 3], ['XMATCH(7,{10;6;4;1},1,-2)', 1],
  ]],
  ['Dynamic references', [
    [`INDIRECT("'Feed''s inputs'!"&${feed}F2)`, 10],
    [`SUM(OFFSET(${feed}B1,${feed}F3,0,${feed}F4,1))`, 22],
    ['C13+1', 11],
    [`INDIRECT(ADDRESS(2,3,1,TRUE,"Feed's inputs"))`, 100],
    ['SUM(INDIRECT("\'Feed\'\'s inputs\'!R2C2:R3C3",FALSE))', 232],
    [`ROWS(OFFSET(${feed}B2:C4,1,0))`, 3], ['COLUMN(INDIRECT("\'Feed\'\'s inputs\'!C3"))', 3],
    [`SUM(INDEX(${feed}B2:C5,0,2))`, 480], [`SUM(INDEX(${feed}B2:B5,1):INDEX(${feed}B2:B5,3))`, 38],
    [`ISREF(INDEX(${feed}A2:D5,2,3))`, true],
    [`SUM(INDIRECT("\'Feed\'\'s inputs\'!B2:B4"))`, 38],
  ]],
  ['Lookup typing', [
    [`VLOOKUP("ab-0?",${feed}A2:D7,2,FALSE)`, 10], [`VLOOKUP(3,${feed}A:D,2,FALSE)`, 24],
    [`VLOOKUP("3",${feed}A:D,2,FALSE)`, 30], [`MATCH("AB-0?",${items},0)`, 1],
    ['MATCH(35,{50;39;30;11},-1)', 2], ['MATCH("a~?",{"a*","a?","ab"},0)', 2],
    [`XLOOKUP("AB-0?",${items},${rates},,2,-1)`, 20],
    ['LOOKUP(5,{1,2,4,9})', 4], [`ROWS(INDEX(${feed}B2:C5,0,2))`, 4],
  ]],
  ['Reference errors', [
    ['ADDRESS(0,1)', '#NUM!'], ['ADDRESS(1,16385)', '#NUM!'], ['ADDRESS(1,1,5)', '#NUM!'],
    ['INDIRECT("missing reference")', '#REF!'], ['INDIRECT("[closed.xlsx]Sheet1!A1")', '#REF!'],
    [`OFFSET(${feed}A1,-1,0)`, '#REF!'], [`INDEX(${feed}A2:D5,5,1)`, '#REF!'],
    [`VLOOKUP("AB-01",${feed}A2:D7,5,FALSE)`, '#REF!'], [`MATCH("AB-08",${items},0)`, '#N/A'],
    ['LOOKUP(0,{1,2,3},{4,5,6})', '#N/A'], ['MATCH(39,{25,38;40,41},0)', '#N/A'],
  ]],
];

export const xlsxLookupSheets = [['Reference cases', report], ['Lookup behavior', behavior]];
export { financeRows as lookupRows } from './xlsx-finance-cases.mjs';
