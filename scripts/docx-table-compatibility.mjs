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

export const files=['docx-03-repeated-table-headers.docx'];
export const wordUri='http://schemas.microsoft.com/office/word';
export const priorities='overrideTableStyleFontSizeAndJustification';
export const multi='differentiateMultirowTableHeaders';
const band=(type,fill)=>'<w:tblStylePr w:type="'+type+'"><w:tcPr><w:shd w:val="clear" w:fill="'+fill+'"/></w:tcPr></w:tblStylePr>';
const style='<w:style w:type="table" w:styleId="LedgerBand"><w:name w:val="Ledger Band"/><w:basedOn w:val="TableNormal"/>'+
  '<w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="30"/></w:rPr>'+
  band('firstRow','B1DAED')+band('band1Horz','FFEDCF')+band('band2Horz','CDE8C1')+'</w:style>';
const other='<w:style w:type="paragraph" w:styleId="CellText"><w:name w:val="Cell Text"/><w:basedOn w:val="Normal"/>'+
  '<w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:style>';

export function compatibilitySample({override,headers,uri=wordUri,normal=11,align='left'}){
  return (xml,parts)=>{
    const settings='word/settings.xml';
    const flags=[[priorities,override],[multi,headers]].map(([name,value])=>value===undefined?''
      :'<w:compatSetting w:name="'+name+'" w:uri="'+uri+'" w:val="'+value+'"/>').join('');
    parts[settings]=strToU8(strFromU8(parts[settings]).replace(/<w:compatSetting w:name="(?:overrideTableStyleFontSizeAndJustification|differentiateMultirowTableHeaders)"[^>]*\/>/gu,'')
      .replace('</w:compat>',flags+'</w:compat>'));
    for(const styles of ['word/styles.xml','word/stylesWithEffects.xml'])parts[styles]=strToU8(strFromU8(parts[styles]).replace(/<w:style w:type="paragraph" w:default="1"[\s\S]*?<\/w:style>/u,block=>block
      .replace('</w:pPr>','<w:jc w:val="'+align+'"/></w:pPr>').replace('<w:sz w:val="22"/>','<w:sz w:val="'+normal*2+'"/>'))
      .replace('</w:styles>',style+other+'</w:styles>'));
    assert.match(xml,/NB-001/u);
    return xml.replace('LightShading-Accent1','LedgerBand')
      .replace('<w:cantSplit/>','<w:cantSplit/><w:tblHeader/>')
      .replace('<w:p><w:r><w:t>NB-001','<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:t>NB-001')
      .replace('<w:p><w:r><w:t>北岸','<w:p><w:pPr><w:pStyle w:val="CellText"/></w:pPr><w:r><w:t>北岸')
      .replace('<w:p><w:r><w:t>21.00','<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:sz w:val="36"/></w:rPr><w:t>21.00');
  };
}
