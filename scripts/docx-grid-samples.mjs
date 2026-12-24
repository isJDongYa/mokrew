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
import {strFromU8,strToU8} from 'fflate';

const off='<w:snapToGrid w:val="0"/>';
const on='<w:snapToGrid/>';
const name=id=>'14'+String(id).padStart(6,'0');
export const gridId=n=>'word:para:'+name(n);
const run=(text,properties='')=>'<w:r><w:rPr>'+properties+'<w:sz w:val="20"/></w:rPr><w:t>'+text+'</w:t></w:r>';
const lines=(first='',second=off)=>run('甲乙丙',first)+run('丁戊己',second)+'<w:r><w:br/></w:r>'+run('壬癸');
const p=(n,pr='',body=lines(),extra='')=>'<w:p w14:paraId="'+name(n)+'"><w:pPr>'+pr+
  '<w:spacing w:before="0" w:after="0" '+extra+'/></w:pPr>'+body+'</w:p>';
const section=(advance,pitch=481,props='')=>'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'+
  '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="400" w:footer="400" w:gutter="0"/>'+
  props+'<w:docGrid w:type="linesAndChars" w:linePitch="'+pitch+'"'+
  (advance===undefined?'':' w:charSpace="'+advance+'"')+'/></w:sectPr>';
const end=sect=>'<w:p><w:pPr>'+sect+'</w:pPr></w:p>';

// Author controls only in the isolated copy, before opening it from the file tree.
export function gridDocument(xml,parts,adjust){
  const add=(name,marker,data)=>{
    const file='word/'+name+'.xml',source=strFromU8(parts[file]);
    assert.equal(source.split(marker).length,2);
    parts[file]=strToU8(source.replace(marker,data));
  };
  add('styles','</w:styles>',
    '<w:style w:type="paragraph" w:styleId="GridFree"><w:name w:val="Free lines"/><w:basedOn w:val="Normal"/><w:pPr>'+off+'</w:pPr></w:style>'+
    '<w:style w:type="character" w:styleId="GridLetters"><w:name w:val="Free letters"/><w:rPr>'+off+'</w:rPr></w:style></w:styles>');
  assert.doesNotMatch(strFromU8(parts['word/settings.xml']),/<w:adjustLineHeightInTable\b/u);
  if(adjust)add('settings','<w:compat>','<w:compat><w:adjustLineHeightInTable/>');
  const free='<w:pStyle w:val="GridFree"/>',letters='<w:rStyle w:val="GridLetters"/>';
  const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>'+
    '<w:tc>'+p(5)+'</w:tc><w:tc>'+p(6,off)+'</w:tc></w:tr></w:tbl>';
  const body=p(1)+p(2,'',lines(),'w:lineRule="exact" w:line="350"')+
    p(3,free,lines(letters,on))+p(4,free+on,lines(letters+on,letters),'w:lineRule="atLeast" w:line="550"')+
    table+end(section(6144))+p(7)+end(section(undefined,460))+p(8)+end(section(0,460))+
    p(9)+end(section(8192,450,'<w:textDirection w:val="tbRl"/>'))+
    p(10,'<w:bidi/>')+section(-2048,410,'<w:bidi/>');
  assert.match(xml,/<w:body>/u);
  return xml.replace(/<w:body>[\s\S]+?<\/w:body>/u,'<w:body>'+body+'</w:body>');
}

function grid(sectionId,linePitch,characterSpace){
  return {kind:'word.setSectionLayout',sectionId,grid:{type:'linesAndChars',linePitch,characterSpace}};
}
export function gridSteps(word){
  const id=word.sections[0].id,paragraphId=gridId(1);
  return [
    ['pitch',grid(id,28.05,6144)],
    ['letters',grid(id,28.05,9216)],
    ['paragraph-off',{kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{snapToGrid:false}}],
    ['both-off',{kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:3,format:{snapToGrid:false}}],
    ['line-only',{kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{snapToGrid:true}}],
    ['pitch-only',{kind:'word.setSectionLayout',sectionId:word.sections[1].id,grid:{type:'linesAndChars',linePitch:21.05}}],
    ['zero',{kind:'word.setSectionLayout',sectionId:word.sections[2].id,grid:{type:'linesAndChars',linePitch:21.05,characterSpace:0}}],
  ];
}
