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
import {createHash} from 'node:crypto';
import {unzipSync,strFromU8} from 'fflate';
import {fixture,baseName,main,intact} from './docx-gvml-fixture.mjs';

export const book=[baseName];
const hash=b=>createHash('sha256').update(b).digest('hex');
const category='http://schemas.microsoft.com/office/drawing/2020/classificationShape';
const sketch='http://schemas.microsoft.com/office/drawing/2018/sketchyshapes';
const link='http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor';
const relation='rGaugeReference',memberId='111';
const marker=(uri,xml)=>'<a:ext uri="'+uri+'">'+xml+'</a:ext>';
const payload={
  classification:marker(category,'<mark:classification xmlns:mark="'+category+'" classificationOutcomeType="watermark"/>'),
  lineSketchStyleProps:marker(sketch,'<sk:lineSketchStyleProps xmlns:sk="'+sketch+'" sd="1420"><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>'+
    '<sk:type><sk:lineSketchCurved/></sk:type><sk:seed>394</sk:seed></sk:lineSketchStyleProps>'),
  hlinkClr:marker(link,'<color:hlinkClr xmlns:color="'+link+'" val="tx"/>'),
};
const list=key=>'<a:extLst>'+payload[key]+marker('urn:other:'+key,'<other:keep xmlns:other="urn:other"/>')+'</a:extLst>';
export const records=[
  {kind:'classification',memberId,uri:category,value:'watermark'},
  {kind:'lineSketchStyleProps',memberId,uri:sketch,value:'lineSketchCurved',preset:'roundRect',seed:'394',sd:'1420'},
  {kind:'hlinkClr',memberId,uri:link,value:'tx',relationshipId:relation},
];
export function memberCopy(input,modify=xml=>xml){
  assert.equal(hash(input),'20d6721f2d3418b1c599b7e249899b94c78bf4e0d0edc9cbf9d3e91a5048d25d');
  const text='<a:txSp><a:txBody><a:bodyPr/><a:p><a:r><a:rPr><a:hlinkClick r:id="'+relation+'">'+list('hlinkClr')+
    '</a:hlinkClick></a:rPr><a:t>Gauge details</a:t></a:r></a:p></a:txBody><a:useSpRect/></a:txSp>';
  return fixture(input,xml=>{
    const next=xml.replace('<a:cNvPr id="111" name="Backing"/>','<a:cNvPr id="111" name="Backing">'+list('classification')+'</a:cNvPr>')
      .replace('</a:spPr></a:sp>',list('lineSketchStyleProps')+'</a:spPr>'+text+'</a:sp>');
    for(const tag of Object.values(payload))assert.equal(next.split(tag).length,2);
    return modify(next);
  },original=>original+'<Relationship Id="'+relation+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '+
    'TargetMode="External" Target="https://example.org/river/gauge"/>');
}
export function compareMembers(bytes,original,removed){
  const kept=intact(original,bytes),src=unzipSync(original),out=unzipSync(bytes);
  assert.deepEqual(Object.keys(src).sort(),Object.keys(out).sort());
  assert.deepEqual(Object.keys(src).filter(k=>hash(src[k])!==hash(out[k])),[main]);
  const expected=removed.reduce((xml,kind)=>xml.replace(payload[kind],''),strFromU8(src[main]));
  assert.equal(strFromU8(out[main]),expected);
  return {kept,input:hash(original),output:hash(bytes),removed};
}
