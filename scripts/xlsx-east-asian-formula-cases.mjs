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
export const eastAsianFormulaFixtures = ['xlsx-41-multilingual-label-formulas.xlsx'];
export const eastAsianCaseFamily = [
  [11, 'ASC("ＡＢＣ")', 'ABC'],
  [11, 'ASC("ガラス表記")', 'ｶﾞﾗｽ表記'],
  [11, 'ASC("Æ １")', 'Æ 1'],
  [120, 'FINDB("de","abcdef")', 4],
  [120, 'FINDB("B","A東京B")', 6],
  [120, 'FINDB("京","A東京B",3)', 4],
  [120, 'FINDB("a","東京ABC")', '#VALUE!'],
  [187, 'JIS("ABC")', 'ＡＢＣ'],
  [187, 'JIS("ｶﾞﾗｽ表記")', 'ガラス表記'],
  [187, 'JIS("ABC 1")', 'ＡＢＣ　１'],
  [192, 'LEFTB("abcdef",2)', 'ab'],
  [192, 'LEFTB("A東京B",5)', 'A東京'],
  [192, 'LENB(LEFTB("東京",3))', 3],
  [194, 'LENB("abc")', 3],
  [194, 'LENB("A東京ｶ")', 6],
  [194, 'LENB("한글")', 4],
  [211, 'MIDB("abcdef",3,2)', 'cd'],
  [211, 'MIDB("A東京B",2,4)', '東京'],
  [211, 'MIDB("abcdef",4,5)', 'def'],
  [211, 'MIDB("東京",0,2)', '#VALUE!'],
  [251, 'PHONETIC(H5)', 'トウキョウト'],
  [251, 'PHONETIC(H6)', 'オオサカフ'],
  [251, 'PHONETIC(H5:H6)', 'トウキョウト'],
  [251, 'PHONETIC((H5,H7))', '#N/A'],
  [273, 'REPLACEB("abcdefghijk",3,4,"XY")', 'abXYghijk'],
  [273, 'REPLACEB("A東京B",2,4,"大阪")', 'A大阪B'],
  [273, 'REPLACEB("abcdefghijk",15,4,"XY")', 'abcdefghijkXY'],
  [276, 'RIGHTB("abcdef",2)', 'ef'],
  [276, 'RIGHTB("A東京B",3)', '京B'],
  [276, 'LENB(RIGHTB("東京",1))', 1],
  [286, 'SEARCHB("de","abcdEF")', 4],
  [286, 'SEARCHB("?c*e","abcdEF")', 2],
  [286, 'SEARCHB("~?","東京?標識")', 5],
  [286, 'SEARCHB("b","A東京B")', 6],
  [286, 'SEARCHB("b","A東京B",7)', '#VALUE!'],
];
