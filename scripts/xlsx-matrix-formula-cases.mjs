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
export const matrixFormulaFixtures = ['xlsx-42-matrix-formula-results.xlsx'];
export const matrixFormulaCases = [
  [127, 'INDEX(FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89}),3,1)', 4],
  [127, 'ROWS(FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89}))', 4],
  [138, 'INDEX(GROWTH({3,6,12,24},{0,1,2,3},{4,5}),1,2)', 96],
  [138, 'INDEX(GROWTH({3;6;12;24},{0;1;2;3},{4;5}),1,1)', 48],
  [138, 'GROWTH({-1,2,3},{0,1,2},3)', '#NUM!'],
  [195, 'INDEX(LINEST({1,9,5,7},{0,4,2,3},,FALSE),1,1)', 2],
  [195, 'INDEX(LINEST({1,9,5,7},{0,4,2,3},,FALSE),1,2)', 1],
  [195, 'INDEX(LINEST({1;3;4;7},{0;1;2;3},TRUE,TRUE),4,2)', 2],
  [195, 'INDEX(LINEST({1;3;4;7},{0;1;2;3},TRUE,TRUE),3,1)', 0.9626666666666667],
  [199, 'INDEX(LOGEST({33100;47300;69000;102000;150000;220000},{11;12;13;14;15;16},TRUE,FALSE),1,1)', 1.463275628],
  [199, 'INDEX(LOGEST({3,6,12,24},{0,1,2,3},TRUE,FALSE),1,2)', 3],
  [207, 'MDETERM({3,6,1;1,1,0;3,10,2})', 1],
  [207, 'MDETERM({3,6;1,1})', -3],
  [207, 'MDETERM({3,6;1,2})', 0],
  [207, 'MDETERM({1,2,3;4,5,6})', '#VALUE!'],
  [215, 'INDEX(MINVERSE({3,6;1,1}),1,1)', -1 / 3],
  [215, 'INDEX(MINVERSE({3,6;1,1}),1,2)', 2],
  [215, 'MINVERSE({3,6;1,2})', '#NUM!'],
  [217, 'INDEX(MMULT({3,6,1;1,1,0},{5,7;4,6;2,5}),1,1)', 41],
  [217, 'INDEX(MMULT({3,6,1;1,1,0},{5,7;4,6;2,5}),1,2)', 62],
  [217, 'MMULT({1,2},{2,3})', '#VALUE!'],
  [260, 'PROB({0,1,2,3},{0.2,0.3,0.1,0.4},2)', 0.1],
  [260, 'PROB({0,1,2,3},{0.2,0.3,0.1,0.4},1,4)', 0.8],
  [260, 'PROB({0,1,2,3},{0.2,0.3,0.1,0.3},1,4)', '#NUM!'],
  [260, 'PROB({0,1},{0,1},1)', '#NUM!'],
  [327, 'INDEX(TRANSPOSE({10,20,30}),2,1)', 20],
  [327, 'ROWS(TRANSPOSE({10,20,30}))', 3],
  [327, 'COLUMNS(TRANSPOSE({10;20;30}))', 3],
  [328, 'INDEX(TREND({1,3,5},{0,1,2},{3,4}),1,1)', 7],
  [328, 'INDEX(TREND({1,3,5},{0,1,2},{3,4}),1,2)', 9],
  [328, 'INDEX(TREND({1;3;5},{0;1;2},{3;4}),2,1)', 9],
];

export const matrixFunctionName = new Map([[127,'FREQUENCY'],[138,'GROWTH'],[195,'LINEST'],[199,'LOGEST'],[207,'MDETERM'],
  [215,'MINVERSE'],[217,'MMULT'],[260,'PROB'],[327,'TRANSPOSE'],[328,'TREND']]);

// Each array has its own native <f t="array" ref="..."> anchor; the adjacent
// cells are actual values owned by that group, not duplicated formulas.
export const matrixRanges = [
  ['J5:J7', 'TRANSPOSE({10,20,30})', [[10], [20], [30]]],
  ['J9:J12', 'FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89})', [[1], [2], [4], [2]]],
  ['J14:K15', 'MINVERSE({3,6;1,1})', [[-1 / 3, 2], [1 / 3, -1]]],
  ['J17:K18', 'MMULT({3,6,1;1,1,0},{5,7;4,6;2,5})', [[41, 62], [9, 13]]],
  ['J20:K20', 'LINEST({1,9,5,7},{0,4,2,3},,FALSE)', [[2, 1]]],
  ['J22:K22', 'LOGEST({3,6,12,24},{0,1,2,3},TRUE,FALSE)', [[2, 3]]],
  ['J24:J25', 'GROWTH({3;6;12;24},{0;1;2;3},{4;5})', [[48], [96]]],
  ['J27:J28', 'TREND({1;3;5},{0;1;2},{3;4})', [[7], [9]]],
];
export const followerFormulaCell = 'J31';
export const followerFormula = 'J7+J12';
