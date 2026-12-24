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
const radices = [
  ['V057', [['BIN2DEC(111)', 7], ['BIN2DEC(11111111)', 255], ['BIN2DEC(1111111110)', -2], ['BIN2DEC(1000000000)', -512]]],
  ['V058', [['BIN2HEX(1)', '1'], ['BIN2HEX(1,4)', '0001'], ['BIN2HEX(111111)', '3F'], ['BIN2HEX(1111000000)', 'FFFFFFFFC0'], ['BIN2HEX(1000000000,3)', 'FFFFFFFE00']]],
  ['V059', [['BIN2OCT(1)', '1'], ['BIN2OCT(1,4)', '0001'], ['BIN2OCT(111111)', '77'], ['BIN2OCT(1111000000)', '7777777700'], ['BIN2OCT(1000000000,3)', '7777777000']]],
  ['V112', [['DEC2BIN(23)', '10111'], ['DEC2BIN(-256)', '1100000000'], ['DEC2BIN(18,7)', '0010010']]],
  ['V113', [['DEC2HEX(23)', '17'], ['DEC2HEX(-256)', 'FFFFFFFF00'], ['DEC2HEX(18,7)', '0000012']]],
  ['V114', [['DEC2OCT(23)', '27'], ['DEC2OCT(-256)', '7777777400'], ['DEC2OCT(18,7)', '0000022']]],
  ['V168', [['HEX2BIN("fE")', '11111110'], ['HEX2BIN("FFFFFFFFFE")', '1111111110'], ['HEX2BIN("2")', '10'], ['HEX2BIN("F",6)', '001111']]],
  ['V169', [['HEX2DEC("fE")', 254], ['HEX2DEC("FFFFFFFFFE")', -2], ['HEX2DEC("F000000000")', -68719476736]]],
  ['V170', [['HEX2OCT("fE")', '376'], ['HEX2OCT("FFFFFFFFFE")', '7777777776'], ['HEX2OCT("2")', '2'], ['HEX2OCT("F",6)', '000017']]],
  ['V265', [['OCT2BIN("67")', '110111'], ['OCT2BIN("7777777776")', '1111111110'], ['OCT2BIN("7",5)', '00111']]],
  ['V266', [['OCT2DEC("67")', 55], ['OCT2DEC("7777777776")', -2], ['OCT2DEC("7000000000")', -134217728]]],
  ['V267', [['OCT2HEX("777")', '1FF'], ['OCT2HEX("7777777776")', 'FFFFFFFFFE'], ['OCT2HEX("7",5)', '00007']]],
  ['base boundaries', [['DEC2BIN(512)', '#NUM!'], ['DEC2HEX(549755813888)', '#NUM!'], ['DEC2OCT(-536870913)', '#NUM!'],
    ['HEX2BIN("200")', '#NUM!'], ['HEX2BIN("FFFFFFFDFF")', '#NUM!'], ['OCT2BIN("7777776777")', '#NUM!'], ['HEX2OCT("0200000000")', '#NUM!'],
    ['BIN2DEC("0b01")', '#NUM!'], ['BIN2DEC("00000000001")', '#NUM!'], ['HEX2DEC("-F")', '#NUM!'], ['HEX2DEC("ABCG")', '#NUM!'], ['OCT2DEC("8")', '#NUM!'],
    ['DEC2BIN("text")', '#VALUE!'], ['DEC2HEX(8,11)', '#NUM!'], ['DEC2BIN(23,2)', '#NUM!'], ['HEX2BIN("4","x")', '#VALUE!'],
    ['DEC2BIN(2.9,5.5)', '00010'], ['DEC2BIN(0,4)', '0000'], ['DEC2BIN(3,)', '11'], ['DEC2HEX(-1,3)', 'FFFFFFFFFF'],
    ['BIN2HEX(LEFT(DEC2BIN(18,8),6),4)', '0004'], ['DEC2HEX(\'Signal inputs\'!B2,5)', '0005A']]],
];

const complex = [
  ['V073', [['COMPLEX(-3.5,19.6)', '-3.5+19.6i'], ['COMPLEX(3.5,-19.6,"j")', '3.5-19.6j'], ['COMPLEX(3.5,0)', '3.5'],
    ['COMPLEX(0,2.4)', '2.4i'], ['COMPLEX(0,0)', '0']]],
  ['V177', [['IMABS("3+4i")', 5], ['IMABS("-2.5-34.6j")', 34.69020035, 5e-9]]],
  ['V179', [['IMARGUMENT("13+4i")', .298498932, 5e-10], ['IMARGUMENT("-2.5-5j")', -2.034443936, 5e-10]]],
  ['V180', [['IMCONJUGATE("2.3+4.5i")', '2.3-4.5i'], ['IMCONJUGATE("-1-4j")', '-1+4j']]],
  ['V181', [['IMCOS("2.3+4.5i")', [-29.9918288739746, -33.5589799796873, 'i']], ['IMCOS("-1-4j")', [14.7547011704838, -22.963673499193, 'j']]]],
  ['V182', [['IMDIV("13+4i","5+3i")', [2.26470588235294, -.558823529411765, 'i']], ['IMDIV("-3-3.5i","5+3i")', '-0.75-0.25i']]],
  ['V183', [['IMEXP("2.3+4.5i")', [-2.10251576423113, -9.75006374866818, 'i']], ['IMEXP("-1-4j")', [-.240462049968584, .278412079051034, 'j']]]],
  ['V184', [['IMLN("3+4i")', [1.6094379124341, .927295218001612, 'i']], ['IMLN("-2.5-34.6j")', [3.54645723627033, -1.64292531532225, 'j']]]],
  // Both published IMLOG2 examples differ from exact ln(2) scaling by about 8e-11 relative.
  ['V186', [['IMLOG2("3+4i")', [2.32192809506607, 1.33780421255394, 'i'], 1e-10],
    ['IMLOG2("-2.5-34.6j")', [5.11645626788577, -2.37024020514877, 'j'], 1e-10]]],
  ['V187', [['IMPOWER("2.3+4.5i",2.5)', [-52.9752689709953, 22.138528463954, 'i']], ['IMPOWER("-1-4j",-3.56)', [.00634818926783845, .00116156377299512, 'j']]]],
  ['V188', [['IMPRODUCT("13+4i")', '13+4i'], ['IMPRODUCT("-3-3.5i","5+3i")', '-4.5-26.5i'], ['IMPRODUCT("1.3-2j","-3.4+3j","2.3-6j")', '67.834+15.13j']]],
  ['V189', [['IMREAL("3+4i")', 3], ['IMREAL("-2.5-34.6j")', -2.5]]],
  ['V190', [['IMSIN("2.3+4.5i")', [33.567264016308, -29.9844272159606, 'i']], ['IMSIN("-1-4j")', [-22.9790855778861, -14.7448051885587, 'j']]]],
  ['V191', [['IMSQRT("2.3+4.5i")', [1.91751290835255, 1.17339496918073, 'i']], ['IMSQRT("-1-4j")', [1.24962106768765, -1.60048518044024, 'j']]]],
  ['V192', [['IMSUB("13+4i","5+3i")', '8+i'], ['IMSUB("-3-3.5i","5+3i")', '-8-6.5i']]],
  ['V193', [['IMSUM("3+4i")', '3+4i'], ['IMSUM("3+4i","5-3i")', '8+i']]],
  ['complex boundaries', [['IMAGINARY("-2.5-34.6j")', -34.6], ['IMLOG10("3+4i")', [.698970004336019, .402719196273373, 'i']],
    ['IMLOG10("-2.5-34.6j")', [1.54020680801806, -.713513398623614, 'j']], ['IMAGINARY("0-j")', -1],
    ['IMAGINARY("2E+12-1.5E-2j")', -.015], ['COMPLEX(0,1)', 'i'], ['COMPLEX(0,-1,"j")', '-j'], ['COMPLEX(1,2,)', '1+2i'],
    ['IMSUM(\'Signal inputs\'!C2:C5)', '6+4j'], ['IMPRODUCT(\'Signal inputs\'!C2:C5)', '-3+15j'],
    ['IMABS(COMPLEX(3,4,"j"))', 5], ['IMABS("3+4k")', '#NUM!'], ['COMPLEX(3,4,"J")', '#VALUE!'], ['IMDIV("3+4i",0)', '#NUM!'],
    ['IMLOG2(0)', '#NUM!'], ['IMPOWER(0,-1)', '#NUM!'], ['IMSUB("3+i","2-j")', '#VALUE!'], ['IMSQRT(-4)', '2i'],
    ['IMABS(IMDIV("1e300+1e300i","1e300+1e300i"))', 1], ['IMSUM(1,#N/A)', '#N/A']]],
];

export const xlsxEngineeringSheets = [['Number systems', radices], ['Complex values', complex]];

export function engineeringRows(groups) {
  let next = 5;
  return groups.map(([id, cases]) => [id, cases.map(([formula, expected, tolerance]) => ({ row: next++, formula, expected, tolerance }))]);
}
