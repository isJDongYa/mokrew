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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
export const sourceName='docx-51-heading-contents.docx';
export function styleCopy(bytes){
  const parts=unzipSync(bytes);
  const xml=strFromU8(parts['word/document.xml']);
  const formatted=xml
    .replace('<w:outlineLvl w:val="9"/>','<w:spacing w:after="340"/><w:outlineLvl w:val="9"/>')
    .replace('<w:r><w:t xml:space="preserve">Tide board instructions (old)</w:t>','<w:r><w:rPr><w:b/><w:color w:val="903466"/></w:rPr><w:t xml:space="preserve">Tide board instructions (old)</w:t>')
    .replace('<w:r><w:t xml:space="preserve">9</w:t>', '<w:r><w:rPr><w:i/><w:color w:val="114499"/></w:rPr><w:t xml:space="preserve">9</w:t>')
    .replace('<w:r><w:t xml:space="preserve">Permit issuing procedure (old)</w:t>', '<w:r><w:rPr><w:color w:val="127762"/></w:rPr><w:t xml:space="preserve">Issue </w:t></w:r><w:r><w:rPr><w:u w:val="double"/></w:rPr><w:t xml:space="preserve">obsolete</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> permit</w:t>');
  assert.match(formatted,/903466.*114499.*127762.*obsolete/u);
  parts['word/document.xml']=strToU8(formatted);
  return Buffer.from(zipSync(parts,{level:3,mtime:new Date(2026,0,1)}));
}
export const entries=(w,t=w.contentsTables[0])=>t.paragraphIds.map(id=>w.blocks.find(b=>b.id===id)).filter(p=>p.text?.trim());
export function inspectStyle(bytes,scope){
  const xml=strFromU8(unzipSync(bytes)['word/document.xml']);
  const rows=xml.split('<w:sdtContent>').at(-1).split('</w:sdtContent>')[0].match(/<w:p(?: |>)((?!<\/w:p>).)*<\/w:p>/gu);
  const full=scope==='all',first=rows[0],second=rows[full?2:1];
  assert.match(first,/w:after="340"/u);
  assert.match(first,/w:pos="8600"/u);
  assert.match(first,/<w:b\b.*w:val="903466"/u);
  assert.match(first,/<w:i\b.*w:val="114499"/u);
  assert.match(second,/w:val="127762".*Issue .*w:val="double".*<w:i\b.* permit/u);
  assert.ok(second.includes(full?'access':'obsolete'));assert.ok(first.includes(full?'Check the tide board':'(old)'));
  if(full)assert.doesNotMatch(rows[1]+rows[3],/903466|114499|127762|w:val="double"/u);
  return {scope,paragraphs:rows.length,markers:['903466','114499','127762','double','340','8600']};
}
