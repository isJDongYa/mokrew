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
export const name='docx-22-relay-cabinet-stories.docx';
export const main='word/document.xml',header='word/header1.xml';
export const title='word:para:3AD50002';
const field=(code,representation,locked=false)=>{
  const lock=locked?' w:fldLock="1"':'',cache=locked?'LOCK':'OLD';
  if(representation==='simple')return '<w:fldSimple w:instr="'+code.replaceAll('"','&quot;')+'"'+lock+'><w:r><w:t>'+cache+'</w:t></w:r></w:fldSimple>';
  return '<w:r><w:fldChar w:fldCharType="begin"'+lock+'/></w:r><w:r><w:instrText>'+code+'</w:instrText></w:r>'+
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>'+cache+'</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
};
export function fixture(bytes,representation='complex'){
  const parts=unzipSync(bytes),body=strFromU8(parts[main]),story=strFromU8(parts[header]).replace(/^<\?xml[^?]*\?>/u,text=>text.replaceAll("'","\""));
  const first='STYLEREF Heading1',last='STYLEREF "Heading 1" \\l';
  const other=representation==='complex'?'simple':'complex';
  const divider='<w:r><w:t>|</w:t></w:r>';
  parts[header]=strToU8(story.replace(/<w:p[ >][\s\S]*<\/w:p>/u,
    '<w:p>'+[field(first,representation),field(last,other),field(first,other,true),field('STYLEREF NotPresent',representation)].join(divider)+'</w:p>'));
  const rows=[
    ['Opening',0,0,first],['Arrow',1,1],['Bridge',1],['Trailing',0,0,first],
    ['No heading here',0,1,first],['Cedar',1,1],['Delta',1],['Closing',0,1,first],
  ];
  const xml=rows.map(([label,heading,page,code],i)=>'<w:p w14:paraId="3AD5000'+i+'"><w:pPr>'+
    (heading?'<w:pStyle w:val="Heading1"/>':'')+(page?'<w:pageBreakBefore/>':'')+
    '</w:pPr><w:r><w:t xml:space="preserve">'+label+(code?' / ':'')+'</w:t></w:r>'+(code?field(code,representation):'')+'</w:p>').join('');
  const section=body.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/u)[0];
  assert.ok(section.includes('rId9'));
  parts[main]=strToU8(body.replace(/<w:body>[\s\S]*<\/w:body>/u,'<w:body>'+xml+section+'</w:body>'));
  return zipSync(parts);
}
export function expected(label='Bridge'){
  return [['Arrow','Arrow'],['Arrow',label],[label,label],['Cedar','Delta'],['Delta','Delta']].map(([a,b])=>[a,b,'LOCK','OLD'].join('|'));
}
export const results=word=>word.fields.filter(f=>f.sourcePartPath===main).map(f=>f.result);
