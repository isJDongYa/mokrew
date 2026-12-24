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
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const controlDesignFixtures = ['docx-76-xml-control-mapping.docx', 'docx-76-protected-inspection-form.docx'];
export const boundStoreId = '{91C44FB0-7601-4ADC-B252-05BF8F760001}';
export const boundPath = '/n1:inspection[1]/n1:station[2]';
export const namedStation = 'Dry dock console West';
export const enteredOperator = 'Elena Mercer';

// The supplied order sample uses w15:val for two WML types. Leave the
// original for read-only tests. Generate the editable case in memory with
// CT_String and CT_OnOff attributes as defined by MS-DOCX §2.5.3.8.
export function editableOrderSample(source) {
  const parts = unzipSync(source);
  const main = 'word/document.xml';
  const xml = strFromU8(parts[main]);
  const sample = '<w15:sectionTitle w15:val="订单"/><w15:doNotAllowInsertDeleteSection w15:val="0"/>';
  assert.ok(xml.includes(sample));
  parts[main] = strToU8(xml.replace(sample, sample.replaceAll(' w15:val=', ' w:val=')));
  return Buffer.from(zipSync(parts));
}
