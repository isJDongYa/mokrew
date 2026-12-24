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
export const files=['docx-68-south-reach-grid-and-floating-table.docx'];
export const setting='allowTextAfterFloatingTableBreak';
export const count=14;
export function floatingBreakInput(enable,lead=0){
  return (xml,parts)=>{
    const settings='word/settings.xml';
    const flag='<w:compatSetting w:name="'+setting+'" w:uri="http://schemas.microsoft.com/office/word" w:val="'+Number(enable)+'"/>';
    parts[settings]=strToU8(strFromU8(parts[settings]).replace('w:val="14"','w:val="15"').replace('</w:compat>',flag+'</w:compat>'));
    const prefix=xml.match(/<w:tbl>[\s\S]*?<\/w:tblGrid>/u)[0];
    const cell=xml.match(/<w:tc>[\s\S]*?<\/w:tc>/u)[0];
    const rows=Array.from({length:lead?3:count},(_,i)=>
      '<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="820" w:hRule="exact"/>'+(i?'':'<w:tblHeader/>')+
      '</w:trPr>'+cell.replace('Gate A',i?'S-'+i:'Gauge')+'</w:tr>').join('');
    const para=(i,text)=>'<w:p w14:paraId="00BA'+String(i).padStart(4,'0')+'"><w:pPr><w:spacing w:before="0" w:after="0" w:line="380" w:lineRule="exact"/></w:pPr><w:r><w:t>'+text+'</w:t></w:r></w:p>';
    const before=lead?Array.from({length:lead},(_,i)=>para(100+i,'Before '+(i+1))).join(''):para(0,'Station readings');
    const after=Array.from({length:lead?8:18},(_,i)=>para(i+1,'After '+(i+1)+(lead?'':' water level report'))).join('');
    const section='<w:sectPr><w:pgSz w:w="9120" w:h="8640"/><w:pgMar w:top="800" w:right="920" w:bottom="800" w:left="920" w:header="360" w:footer="360" w:gutter="0"/>'+
      (lead?'<w:cols w:space="640" w:num="2"/>':'')+'</w:sectPr>';
    const doc=before+prefix+rows+'</w:tbl>'+after+section;
    return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+doc+'</w:body>');
  };
}
