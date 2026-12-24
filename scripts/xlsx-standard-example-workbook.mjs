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
import assert from 'node:assert/strict';
import { unzipSync, zipSync } from 'fflate';
import { xlsxStandardFormulas } from './xlsx-standard-formulas.mjs';

export const xlsxStandardExampleFixture = 'xlsx-132-ecma-376-formula-examples.xlsx';
export const xlsxCoordinateExampleFixture = 'xlsx-133-ecma-376-coordinate-formulas.xlsx';
export const xlsxCoordinateExamples = [
  ['V309', 'D16', 'ROW()', 16],
  ['V070', 'D17', 'COLUMN()', 4],
  ['V070', 'D18', 'COLUMN(E17:E19)', 5],
  ['V309', 'D19', 'ROW(E17:G17)', 17],
  ['V070', 'D20', 'INDEX(COLUMN(E16:F17),1,1)', 5],
  ['V070', 'D21', 'INDEX(COLUMN(E16:F17),1,2)', 6],
  ['V309', 'D22', 'INDEX(ROW(E16:G17),1,1)', 16],
  ['V309', 'D23', 'INDEX(ROW(E16:G17),2,1)', 17],
];

let nextRow = 30;
export const standardFormulaRows = new Map(xlsxStandardFormulas.map(([clause, cases]) => [
  clause, cases.map(item => ({
    row: nextRow++,
    item,
    formula: item[0].replace(/\bA1\b/gu, 'H1').replace(/\bB1\b/gu, 'I1'),
  })),
]));

const escapeXml = text => text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
const inline = (ref, text) => `<x:c r="${ref}" t="inlineStr"><x:is><x:t>${escapeXml(text)}</x:t></x:is></x:c>`;

export function buildXlsxStandardExampleWorkbook(bytes) {
  const entries = unzipSync(bytes);
  const part = 'xl/worksheets/sheet2.xml';
  const original = Buffer.from(entries[part]).toString();
  const days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']
    .map((day, index) => inline('FGHIJKL'[index] + '7', day)).join('');
  const rows = [...standardFormulaRows.values()].flat().map(({ row, formula }) =>
    `<x:row r="${row}">${inline('J' + row, formula)}<x:c r="K${row}"><x:f>${escapeXml(formula)}</x:f></x:c></x:row>`).join('');
  const xml = original
    .replace('</x:cols>', '<x:col min="10" max="10" width="47" customWidth="1"/><x:col min="11" max="11" width="29" customWidth="1"/></x:cols>')
    .replace(/(<x:row r="1"[^>]*>)([\s\S]*?)(<\/x:row>)/u, '$1$2<x:c r="H1" t="e"><x:v>#DIV/0!</x:v></x:c><x:c r="I1" t="e"><x:v>#N/A</x:v></x:c>' + inline('J1', 'ECMA-376 Part 1 formula examples') + '$3')
    .replace(/(<x:row r="2"[^>]*>)([\s\S]*?)(<\/x:row>)/u, '$1$2<x:c r="E2" t="b"><x:v>1</x:v></x:c><x:c r="F2"><x:v>123</x:v></x:c>$3')
    .replace(/(<x:c r="C2"[^>]*?)\s*\/>/u, '$1><x:v>123</x:v></x:c>')
    .replace(/(<x:row r="7"[^>]*>)([\s\S]*?)(<\/x:row>)/u, '$1$2<x:c r="E7"><x:v>2</x:v></x:c>' + days + '$3')
    .replace('</x:sheetData>', rows + '</x:sheetData>');
  assert.notEqual(xml, original);
  entries[part] = Buffer.from(xml);
  return zipSync(entries);
}
