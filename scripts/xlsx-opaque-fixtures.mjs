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
import {join} from 'node:path';
import {readFileSync} from 'node:fs';
import {strToU8,strFromU8,zipSync,unzipSync} from 'fflate';

const sheet='xl/worksheets/sheet1.xml', id='workbook:sheet:1';
const relation='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const foreign='urn:example:unrecognized-worksheet-content';
const cell='<c r="A1" s="1" t="n"><v>417</v></c>';
const linked='<u:private r:id="uData">unique-payload</u:private>';
const resource='custom/unknown.xml';
const rels='xl/worksheets/_rels/sheet1.xml.rels';
const replacements={
  value:cell.replace('<v>','<v u:note="unique-payload">'),
  formula:'<c r="A1" s="1"><f u:note="unique-payload">416+1</f><v>417</v></c>',
  rich:'<c r="A1" s="1" t="inlineStr"><is><r><rPr>'+linked+'</rPr><t>417</t></r></is></c>',
  wrapper:'<c r="A1" s="1" t="inlineStr"><is><mc:AlternateContent><mc:Choice Requires="u"><t>unique-payload</t></mc:Choice><mc:Fallback><t>417</t></mc:Fallback></mc:AlternateContent></is></c>',
};
function make(replacement) {
  const original=readFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__/xlsx/arch07-X417-73b932fb.xlsx'));
  const parts=unzipSync(original);
  const raw=strFromU8(parts[sheet]);
  assert.ok(raw.includes(cell));
  const body=raw.replace('<worksheet ','<worksheet xmlns:u="'+foreign+'" xmlns:r="'+relation+'" '+
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="u" ');
  parts[sheet]=strToU8(body.replace(cell,replacement));
  if(replacement.includes('r:id="uData"')){
    assert.equal(parts[rels],undefined);
    parts[rels]=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
      '<Relationship Id="uData" Type="urn:example:unknown" Target="../../'+resource+'"/></Relationships>');
    parts[resource]=strToU8('<secret xmlns="'+foreign+'">foreign resource</secret>');
  }
  return Buffer.from(zipSync(parts));
}
export { make,replacements,sheet,id,cell,linked,resource,rels };
