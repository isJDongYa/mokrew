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
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';

export const chartPart='word/charts/inspection-pressure.xml';
export const book='word/embeddings/Microsoft_Excel_Sheet1.xlsx';
export const sheet='xl/worksheets/sheet1.xml';
// Derive one parallel gap in the labels and the measured series. The
// release-floor series still has a real measurement at that position.
export function missingPoint(parts){
  const original=strFromU8(parts[chartPart]);
  const gap=original.replaceAll('<c:pt idx="1"><c:v>Batch 32</c:v></c:pt>','')
    .replace('<c:pt idx="1"><c:v>39</c:v></c:pt>','');
  assert.equal((original.match(/Batch 32/gu)??[]).length,2);
  assert.ok(!gap.includes('Batch 32')&&!gap.includes('<c:v>39</c:v>'));
  parts[chartPart]=strToU8(gap);
  const wb=unzipSync(parts[book]);
  const cells=strFromU8(wb[sheet]);
  const removed=cells.replace(/<c r="A3".*?<\/c>/u,'').replace(/<c r="B3".*?<\/c>/u,'');
  assert.ok(!removed.includes('"B3"')&&!removed.includes('"A3"')&&removed.includes('"C3"'));
  wb[sheet]=strToU8(removed);
  parts[book]=zipSync(wb);
  return parts;
}
