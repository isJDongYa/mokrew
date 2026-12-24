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
export const metadataFormulaFixtures = ['xlsx-52-cell-info-and-links.xlsx', 'xlsx-52-local-link-target.xlsx'];
const [workbookName, localWorkbook] = metadataFormulaFixtures;
const pathSuffix = '"[' + workbookName + ']Formula checks"';

export const metadataFormulaCases = [
  [34, 'CELL("address",H5:I6)', '$H$5'],
  [34, 'CELL("col",H5:I6)', 8],
  [34, 'CELL("row",H5:I6)', 5],
  [34, 'CELL("contents",H5:I6)', 'Baseline'],
  [34, 'CELL("contents",Destination!C6:D6)', 'Local destination'],
  [34, 'CELL("contents",H21)', 0],
  [34, 'CELL("type",H5)', 'l'],
  [34, 'CELL("type",H21)', 'b'],
  [34, 'CELL("type",H9)', 'v'],
  [34, 'CELL("type",H12)', 'v'],
  [34, 'CELL("prefix",H5)', "'"],
  [34, 'CELL("prefix",H11)', '"'],
  [34, 'CELL("prefix",H13)', '^'],
  [34, 'CELL("prefix",H10)', '\\'],
  [34, 'CELL("protect",H5)', 1],
  [34, 'CELL("protect",H14)', 0],
  [34, 'CELL("format",H5)', 'G'],
  [34, 'CELL("format",H6)', 'F2-'],
  [34, 'CELL("color",H6)', 1],
  [34, 'CELL("parentheses",H6)', 0],
  [34, 'CELL("format",H7)', 'F1()'],
  [34, 'CELL("parentheses",H7)', 1],
  [34, 'CELL("format",H8)', 'D6'],
  [34, 'CELL("format",H9)', 'S3'],
  [34, 'CELL("format",H15)', 'C3-'],
  [34, 'CELL("format",H16)', ',2'],
  [34, 'CELL("format",H17)', 'P2'],
  [34, 'CELL("format",H18)', 'D4'],
  [34, 'CELL("format",H19)', 'D1'],
  [34, 'CELL("format",H20)', 'D2'],
  [34, 'CELL("ligne",H5:I6)', 5],
  [34, 'CELL("Spalte",H5:I6)', 8],
  [34, 'CELL("содержимое",H5:I6)', 'Baseline'],
  [34, 'CELL("width",H5)>0', true],
  [34, 'RIGHT(CELL("filename",H5),LEN(' + pathSuffix + '))=' + pathSuffix, true],
  [34, 'CELL("contents")', 1],
  [34, 'CELL("unsupported",H5)', '#VALUE!'],
  [34, 'CELL("row",5)', '#VALUE!'],
  [145, 'HYPERLINK("#Destination!C6","Jump to destination")', 'Jump to destination'],
  [145, 'HYPERLINK(H22,H23)', 87],
  [145, 'HYPERLINK(H22,)', 'https://example.com/report'],
  [145, 'HYPERLINK(H22,NA())', '#N/A'],
  [145, 'HYPERLINK(100)', '#VALUE!'],
  [145, 'HYPERLINK("javascript:alert(1)","Blocked URL")', 'Blocked URL'],
  [145, 'HYPERLINK("./' + localWorkbook + '","Open local workbook")', 'Open local workbook'],
  [168, 'INFO("origin")', '$A:$A$1'],
  [168, 'INFO("recalc")', 'Automatic'],
  [168, 'INFO("numfile")>=2', true],
  [168, 'LEN(INFO("osversion"))>0', true],
  [168, 'LEN(INFO("system"))>0', true],
  [168, 'ISNUMBER(SEARCH(".",INFO("release")))', true],
  [168, 'OR(RIGHT(INFO(H24),1)="/",RIGHT(INFO(H24),1)=CHAR(92))', true],
  [168, 'INFO("memavail")>0', true],
  [168, 'INFO("memused")>0', true],
  [168, 'INFO("totmem")>=INFO("memavail")', true],
  [168, 'INFO("unsupported")', '#VALUE!'],
];

export const metadataCaseAddress = formula => 'D' + (5 + metadataFormulaCases.findIndex(([, text]) => text === formula));
