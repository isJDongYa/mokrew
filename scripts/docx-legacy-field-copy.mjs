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
import {unzipSync,strFromU8} from 'fflate';
import {archive,replace,main} from './docx-linked-settings.mjs';
import {bibliographyFixtures} from './docx-bibliography-cases.mjs';

export const files=[bibliographyFixtures[0]];
export const catalog='customXml/item1.xml';
// The path literals are records only. This test never resolves them against the host.
export const cases=[
  ['BARCODE "12345" \\u','Original barcode'],
  ['INFO AUTHOR','Cache 1','Municipal Survey Office'],
  ['INFO Unknown','Unknown metadata'],
  ['QUOTE "Canal" " 47"','Cache 2','Canal 47'],
  ['CITATION Chen19 \\l 1033','Cache 3','(Chen, 2019)'],
  ['CITATION Chen19 \\l en-US','Cache 4','(Chen, 2019)'],
  ['CITATION Chen19 \\l 99999','Undefined language'],
  ['INCLUDETEXT "E:\\\\Route notes\\\\record.docx"','Text from archive'],
  ['INCLUDEPICTURE "E:\\\\Route notes\\\\plan.png"','Plan from archive'],
];
export function fixture(bytes){
  const parts=unzipSync(bytes);
  // Exercise the field locale in isolation from any source locale.
  const catalogXml=strFromU8(parts[catalog]);
  assert.ok(catalogXml.includes('SelectedStyle="\\APA.XSL"'));
  if(catalogXml.includes('<b:LCID>'))replace(parts,catalog,/<b:LCID>[^<]*<\/b:LCID>/gu,'');
  const body=cases.map(([instruction,cache])=>
    '<w:p><w:fldSimple w:instr="'+instruction.replaceAll('"','&quot;')+'"><w:r><w:t>'+cache+'</w:t></w:r></w:fldSimple></w:p>').join('');
  replace(parts,main,/<w:body>[\s\S]+?<w:sectPr\b/u,'<w:body>'+body+'<w:sectPr');
  return archive(parts);
}
export const expected=updated=>cases.map(([instruction,cache,value])=>[instruction,updated&&value||cache]);
