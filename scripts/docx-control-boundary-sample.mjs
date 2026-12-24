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
// Unlocked D013 derivative used in the native and on-paper RV-10 tests.
export const boundaryName='docx-06-content-controls.docx';
export const boundaryLevels=['inline','block','row','cell'];
export const boundaryValues=['Line','Block','Row','Cell'];
export function boundaryForm(xml) {
  const sdt=(n,label,content,properties='')=>'<w:sdt><w:sdtPr><w:alias w:val="'+label+'"/><w:tag w:val="'+label+'"/>'+
    '<w:id w:val="'+n+'"/>'+properties+'</w:sdtPr><w:sdtEndPr><w:rPr><w:b/></w:rPr></w:sdtEndPr>'+
    '<w:sdtContent>'+content+'</w:sdtContent></w:sdt>';
  const r=t=>'<w:r><w:t>'+t+'</w:t></w:r>',p=t=>'<w:p>'+r(t)+'</w:p>';
  const cell=x=>'<w:tc>'+x+'</w:tc>',row=x=>'<w:tr>'+x+'</w:tr>';
  const repeated=(prefix,n)=>{
    const inline='<w:p>'+r('Before ')+sdt(n+1,prefix+'Line',r('A'+prefix+'LineZ'),'<w:text/>')+r(' After')+'</w:p>';
    const block=sdt(n+2,prefix+'Block',p('A'+prefix+'BlockZ'));
    const byRow=sdt(n+3,prefix+'Row',row(cell(p('A'+prefix+'Row'))+cell(p(prefix+'RowZ'))));
    const byCell=row(sdt(n+4,prefix+'Cell',cell(p('A'+prefix+'Cell')+p(prefix+'CellZ')))+cell(p(prefix+'Peer')));
    const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3200"/><w:gridCol w:w="3200"/></w:tblGrid>'+byRow+byCell+'</w:tbl>';
    return sdt(n,prefix+'Entry',inline+block+table,'<w15:repeatingSectionItem/>');
  };
  const body=p('Case report')+sdt(800,'Entries',repeated('East',810)+repeated('West',820),'<w15:repeatingSection/>')+p('End report');
  if(!xml.includes('xmlns:w15='))xml=xml.replace('<w:document ','<w:document xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ');
  xml=xml.replace(/mc:Ignorable="([^"]+)"/u,(_,value)=>'mc:Ignorable="'+[...new Set([...value.split(/\s+/u),'w15'])].join(' ')+'"');
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>');
}
