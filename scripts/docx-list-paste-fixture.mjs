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
import {strFromU8,strToU8} from 'fflate';

export const pair=['docx-19-operating-procedures-numbering.docx','docx-46-cedar-well-input-clipboard.docx'];
export const range=word=>word.blocks.filter(p=>p.numberingId==='10');
export const paras=word=>word.blocks.filter(p=>p.type==='paragraph');
export const target=word=>{
  const [a,b]=paras(word).slice(4,6);
  return {kind:'word.editList',action:'set',scope:'selected',startParagraphId:a.id,endParagraphId:b.id,
    listType:'number',levels:Array.from({length:9},(_,i)=>({format:'decimal',pattern:'%'+(i+1)+'.',
      start:i?1:2,indent:42+24*i,hanging:20,restart:i,suffix:'tab'}))};
};

// The two documents both use local numId 10. Copy only the last two items,
// after a section, an empty paragraph and a table. Do not copy the start.
export function collisions(xml,pkg){
  const file='word/numbering.xml';
  pkg[file]=strToU8(strFromU8(pkg[file]).replace('w:numId="202"','w:numId="10"')
    .replace('<w:startOverride w:val="7"/>','<w:startOverride w:val="6"/>'));
  const prefix='<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="10"/></w:numPr>';
  const wall=prefix+'<w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr><w:r><w:t>Prepare the standby pump</w:t></w:r></w:p>'+
    '<w:p/><w:tbl><w:tblPr><w:tblW w:w="2400" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>'+
    '<w:tr><w:tc><w:p><w:r><w:t>Technician signoff</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  return xml.replaceAll('w:numId w:val="202"','w:numId w:val="10"').replace(prefix,wall+prefix);
}

export function flow(xml,pkg,reset){
  const source=collisions(xml,pkg),file='word/numbering.xml';
  pkg[file]=strToU8(strFromU8(pkg[file]).replace('<w:abstractNum w:abstractNumId="91">',
    '<w:abstractNum w:abstractNumId="91" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" w15:restartNumberingAfterBreak="'+Number(reset)+'">'));
  const field=instruction=>'<w:fldSimple w:instr=" '+instruction+' "><w:r><w:t>OLD</w:t></w:r></w:fldSimple>';
  const numbered='<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="10"/></w:numPr></w:pPr>';
  const begin='<w:r><w:t>Begin the external runbook at its seventh step.</w:t></w:r>';
  const end='<w:r><w:t>Record the standby pump response.</w:t></w:r></w:p>';
  const heading=numbered.replace('<w:p>','<w:p w14:paraId="7A090001">').replace('</w:pPr>','<w:outlineLvl w:val="0"/></w:pPr>');
  return source.replace(numbered+begin,heading+'<w:bookmarkStart w:id="45" w:name="StepSeven"/>'+begin+'<w:bookmarkEnd w:id="45"/>')
    .replace(numbered+end,numbered.replace('<w:p>','<w:p w14:paraId="7A090002">')+end+
      '<w:p w14:paraId="7A090003"><w:r><w:t xml:space="preserve">Readout </w:t></w:r>'+field('REF StepSeven \\n')+
      '<w:r><w:t xml:space="preserve"> next </w:t></w:r>'+field('LISTNUM \\l 1')+'</w:p>');
}
