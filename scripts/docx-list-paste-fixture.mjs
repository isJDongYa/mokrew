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
