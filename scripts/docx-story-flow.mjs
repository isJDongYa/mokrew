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

export const name='docx-71-spillway-textbox-dispatch.docx';
export const text='فحص 1234، بوابة';
export const revised=text.replace('1234','1834');
export const origin='Valve clearance logged at intake.';
export const chain='word:story:body:text-box:thread:7';

function replace(xml,previous,next){
  const offset=xml.indexOf(previous);
  assert.ok(offset>=0 && xml.lastIndexOf(previous)===offset,previous);
  return xml.slice(0,offset)+next+xml.slice(offset+previous.length);
}

// D110 owns all paragraph content in the first text box. The third, rotated
// box is independent, and remains a control except in the two collision cases.
export function flowXml(xml,mode) {
  const link='<wps:linkedTxbx id="7" seq="1"/>';
  switch(mode){
    case 'gap':return replace(xml,link,'<wps:linkedTxbx id="7" seq="2"/>');
    case 'zero':return replace(xml,link,'<wps:linkedTxbx id="7" seq="0"/>');
    case 'missing':return replace(xml,link,'<wps:linkedTxbx id="7"/>');
    case 'orphan':return replace(xml,link,'<wps:linkedTxbx id="8" seq="1"/>');
    case 'heads':return replace(xml,'<wps:txbx id="9">','<wps:txbx id="7">');
    case 'duplicate':return replace(xml,
      '<wps:txbx id="9"><w:txbxContent><w:p><w:r><w:t>Watcher</w:t></w:r></w:p></w:txbxContent></wps:txbx>',link);
    case 'bidi':
    case 'ltr':{
      const p='<w:p><w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr>'+
        '<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">فحص </w:t></w:r>'+
        '<w:r><w:rPr><w:rtl w:val="0"/></w:rPr><w:t>1234</w:t></w:r>'+
        '<w:r><w:rPr><w:rtl/></w:rPr><w:t>،</w:t></w:r>'+
        '<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve"> بوابة</w:t></w:r></w:p>';
      const table='<w:tbl><w:tblPr>'+(mode==='ltr'?'<w:bidiVisual w:val="0"/>':'<w:bidiVisual/>')+
        '<w:tblW w:w="6600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
        '<w:tblGrid><w:gridCol w:w="3300"/><w:gridCol w:w="3300"/></w:tblGrid><w:tr><w:tc>'+p+
        '</w:tc><w:tc><w:p><w:pPr><w:bidi w:val="0"/></w:pPr><w:r><w:t>Control</w:t></w:r></w:p>'+
        '</w:tc></w:tr></w:tbl>';
      return replace(replace(xml,'<w:body>','<w:body>'+table),
        '<w:p><w:r><w:rPr><w:color w:val="356567"/></w:rPr><w:t>'+origin+'</w:t></w:r></w:p>',p);
    }
    default:throw new RangeError(mode);
  }
}
