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
export const styles='word/styles.xml',main='word/document.xml';
const style=(id,content)=>'<w:style w:type="paragraph" w:styleId="'+id+'"><w:name w:val="'+id+'"/>'+content+'</w:style>';
const base=style('UnitBase','<w:pPr><w:keepNext/><w:keepLines/><w:widowControl/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="798"/></w:numPr>'+
  '<w:tabs><w:tab w:val="right" w:pos="1440" w:leader="dot"/></w:tabs><w:bidi/><w:spacing w:before="60" w:after="140" w:line="360" w:lineRule="exact"/>'+
  '<w:ind w:left="460" w:right="100"/></w:pPr>'+
  '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Georgia" w:eastAsia="PingFang SC" w:cs="Times New Roman"/>'+
  '<w:b/><w:bCs w:val="false"/><w:color w:val="076681"/><w:sz w:val="24"/><w:szCs w:val="34"/></w:rPr>');
const derived=style('UnitText','<w:basedOn w:val="UnitBase"/>');
const overrides='<w:keepNext w:val="0"/><w:keepLines w:val="0"/><w:widowControl w:val="0"/>'+
  '<w:tabs><w:tab w:val="clear" w:pos="1440"/><w:tab w:val="left" w:pos="2160" w:leader="hyphen"/></w:tabs><w:bidi w:val="0"/>';
const slots='Aé林ع…';
const paragraph=(id,direct,properties,text=slots)=>'<w:p w14:paraId="CAFEB00'+id+'"><w:pPr>'+direct+'</w:pPr><w:r><w:rPr>'+properties+'</w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
const choose='<w:pStyle w:val="UnitText"/>';
export function originXml(xml,parts){
  const modify=(name,change)=>{
    const source=strFromU8(parts[name]),result=change(source);assert.notEqual(result,source);parts[name]=strToU8(result);
  };
  for(const path of [styles,'word/stylesWithEffects.xml'])modify(path,s=>s.replace('</w:styles>',base+derived+'</w:styles>'));
  modify('word/numbering.xml',s=>s.replace('<w:num w:numId=','<w:abstractNum w:abstractNumId="798"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'+
    '<w:pPr><w:ind w:hanging="160"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=')
    .replace('</w:numbering>','<w:num w:numId="798"><w:abstractNumId w:val="798"/></w:num></w:numbering>'));
  modify('word/theme/theme1.xml',s=>s.replaceAll('<a:ea typeface=""','<a:ea typeface="PingFang SC"').replaceAll('<a:cs typeface=""','<a:cs typeface="Times New Roman"'));
  return xml.replace('<w:body>','<w:body>'+[
    paragraph(0,'','','Plain'),
    paragraph(1,choose,'<w:rFonts w:hint="default"/>'),
    paragraph(2,choose+overrides,'<w:rFonts w:hint="cs"/><w:color w:val="076681"/>'),
    paragraph(3,choose,'<w:rFonts w:hint="eastAsia"/>'),
    paragraph(4,choose,'<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="minorBidi"/>'),
  ].join(''));
}
export function originCopy(bytes){
  const parts=unzipSync(bytes);parts[main]=strToU8(originXml(strFromU8(parts[main]),parts));return zipSync(parts);
}
