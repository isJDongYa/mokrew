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
// Each input is packaged in memory, leaving the blank document unchanged.
import {readFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';

export const sourceName='docx-86-empty-paper.docx',main='word/document.xml',settings='word/settings.xml';
export const sha=data=>createHash('sha256').update(data).digest('hex');
export const readSource=root=>readFileSync(join(root,'__echoink_document_fixtures__','docx',sourceName));
const cases=JSON.parse(readFileSync(new URL('./docx-edition-cases.json',import.meta.url)));
const trans='http://schemas.openxmlformats.org/',strict='http://purl.oclc.org/ooxml/';
export function* editionInputs(source){
  const blank=unzipSync(source);
  for(const family of ['strict','transitional']){
    const isStrict=family==='strict',code=isStrict?'S':'T';
    const rel=isStrict?strict+'officeDocument/relationships':trans+'officeDocument/2006/relationships';
    const w=isStrict?strict+'wordprocessingml/main':trans+'wordprocessingml/2006/main';
    const m=isStrict?strict+'officeDocument/math':trans+'officeDocument/2006/math';
    const declarations='xmlns:w="'+w+'" xmlns:m="'+m+'" xmlns:o="urn:schemas-microsoft-com:office:office" '+
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:foo="urn:mokrew:test:unknown"';
    for(const {fragment,label,att,target,expected} of cases){
      const parts={...blank};
      parts['_rels/.rels']=strToU8(strFromU8(blank['_rels/.rels']).replace(trans+'officeDocument/2006/relationships',rel));
      const opening='<w:document '+declarations+(att?' '+att:'')+'>';
      const body=target===settings?'<w:p/>':/^<w:(pgNumType|docGrid|pgMar)\b/u.test(fragment)
        ?'<w:p/><w:sectPr>'+fragment+'</w:sectPr>':fragment;
      parts[main]=strToU8(opening+'<w:body>'+body+'</w:body></w:document>');
      if(target===settings){
        parts[settings]=strToU8('<w:settings '+declarations+'>'+fragment+'</w:settings>');
        parts['word/_rels/document.xml.rels']=strToU8('<Relationships xmlns="'+trans+'package/2006/relationships">'+
          '<Relationship Id="rId1" Type="'+rel+'/settings" Target="settings.xml"/></Relationships>');
        parts['[Content_Types].xml']=strToU8(strFromU8(blank['[Content_Types].xml']).replace('</Types>',
          '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>'));
      }
      const bytes=zipSync(parts,{mtime:new Date(2001,0,1)});
      const name=code+'-'+label+'.docx',[ecma,iso]=expected[code];
      const contentType='application/vnd.openxmlformats-officedocument.wordprocessingml.'+(target===settings?'settings':'document.main')+'+xml';
      yield {name,label,family,fragment,att,bytes,part:{path:target,contentType},target,ecma,iso,sourceHash:sha(bytes),partHash:sha(parts[target])};
    }
  }
}
