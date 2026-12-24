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
import {strFromU8, strToU8, unzipSync, zipSync} from 'fflate';

export const xlsxLocalCubeFixtures = ['xlsx-125-harbor-in-workbook-cube.xlsx', 'xlsx-125-harbor-detached-cube.xlsx'];

// Bind the two Harbor models to Mokrew in a test copy. Keep the workbook's
// original relationship targets, facts, formula caches and external providers.
export function withHarborModels(template) {
  const parts = unzipSync(template);
  const namespace = 'urn:mokrew:spreadsheet:local-cube:1';
  function set(part, field, value, count) {
    const xml = strFromU8(parts[part]);
    assert.equal([...xml.matchAll(field)].length, count, part);
    parts[part] = strToU8(xml.replace(field, '$1' + value + '"'));
  }
  for (const id of [1, 2]) {
    set('xl/cube/local-model-' + id + '.xml', /(<c:cube xmlns:c=")[^"]+"/gu, namespace, 1);
  }
  set('xl/_rels/workbook.xml.rels', /(Id="rIdCube[12]" Type=")[^"]+"/gu, namespace + '/workbook-cube', 2);
  set('[Content_Types].xml', /(PartName="\/xl\/cube\/local-model-[12]\.xml" ContentType=")[^"]+"/gu,
    'application/vnd.mokrew.xlsx-cube+xml', 2);
  set('xl/cube-connections.xml', /(<connection id="[12]"[^>]*><dbPr connection=")[^"]+"/gu, 'Provider=Mokrew.InWorkbookCube;', 2);
  return zipSync(parts, {mtime: new Date(2000, 0, 1)});
}
