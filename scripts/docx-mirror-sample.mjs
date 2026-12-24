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
export const files=['docx-01-operations-handbook.docx'];
const p=(id,text,ind,other='')=>'<w:p w14:paraId="'+id+'"><w:pPr>'+other+ind+
  '<w:mirrorIndents/></w:pPr><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
export function mirrorInput(enabled){
  return (xml,parts)=>{
    const settings='word/settings.xml';
    parts[settings]=strToU8(strFromU8(parts[settings]).replace('<w:defaultTabStop','<w:mirrorMargins/><w:defaultTabStop')
      .replace(/(<w:compatSetting w:name="doNotFlipMirrorIndents"[^>]*w:val=")1"/u,'$1'+(enabled?'true':'false')+'"'));
    const body=['1','2'].map((n,i)=>{
      const id='00D020'+n;
      return p(id+'1','Physical '+n,'<w:ind w:left="1080" w:right="360"/>',i?'<w:pageBreakBefore/>':'')+
        p(id+'2','Logical '+n,'<w:ind w:left="160" w:right="240" w:start="1080" w:end="360"/>')+
        p(id+'3','Characters '+n,'<w:ind w:startChars="450" w:endChars="150"/>')+
        '<w:p w14:paraId="'+id+'4"><w:pPr><w:ind w:left="1080" w:right="360"/><w:mirrorIndents w:val="0"/></w:pPr><w:r><w:t>Fixed '+n+'</w:t></w:r></w:p>';
    }).join('');
    const section='<w:sectPr><w:pgSz w:w="10080" w:h="12960"/><w:pgMar w:top="1080" w:right="900" w:bottom="1080" w:left="1440" w:header="360" w:footer="360" w:gutter="300"/><w:pgNumType w:start="8"/></w:sectPr>';
    return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+section+'</w:body>');
  };
}
