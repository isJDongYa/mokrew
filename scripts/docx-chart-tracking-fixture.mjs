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
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';

export const trackedChart='word/charts/inspection-pressure.xml';
export const workbook='word/embeddings/Microsoft_Excel_Sheet1.xlsx';
export const trackingTarget="'Review Data'!$B$3:$B$5";
export const trackingInputs=['docx-45-pressure-trends-during-drawdown.docx','docx-94-canal-shift-smartart-hierarchy.docx'];

export function trackingCase(input,donor,flag){
  const parts=unzipSync(input);
  const settings=strFromU8(unzipSync(donor)['word/settings.xml']);
  const toggle=settings.match(/<w15:chartTrackingRefBased\/>/u)[0];
  const ns=settings.match(/xmlns:w15="[^"]+"/u)[0];
  const original=flag===undefined?toggle:toggle.replace('/>', ' w:val="'+flag+'"/>');
  parts['word/settings-track.xml']=strToU8('<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '+ns+
    ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">'+original+'</w:settings>');
  const patch=(path,from,to)=>{parts[path]=strToU8(strFromU8(parts[path]).replace(from,to))};
  patch('word/_rels/document.xml.rels','</Relationships>',
    '<Relationship Id="tracking" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings-track.xml"/></Relationships>');
  patch('[Content_Types].xml','</Types>','<Override PartName="/word/settings-track.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>');
  const point=(index,color)=>'<c:dPt><c:idx val="'+index+'"/><c:spPr><a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill></c:spPr></c:dPt>';
  const label=(index,value)=>'<c:dLbl><c:idx val="'+index+'"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>'+value+'</a:t></a:r></a:p></c:rich></c:tx></c:dLbl>';
  patch(trackedChart,'<c:cat>',point(0,'AB1479')+point(1,'139157')+'<c:dLbls>'+label(0,'From B2')+label(1,'From B3')+
    '<c:showVal val="1"/></c:dLbls><c:cat>');
  const book=unzipSync(parts[workbook]),sheet='xl/worksheets/sheet1.xml';
  book[sheet]=strToU8(strFromU8(book[sheet]).replace('</sheetData>','<row r="5"><c r="B5" t="n"><v>68</v></c></row></sheetData>')
    .replace('ref="A1:E4"','ref="A1:E5"'));
  parts[workbook]=zipSync(book);
  return zipSync(parts);
}
