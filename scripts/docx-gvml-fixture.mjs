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
import {strToU8,strFromU8,unzipSync,zipSync} from 'fflate';

// Add a second reference to D109's existing ink and a second rendition of
// its image. The original Word ink, picture and attachment remain owners.
export const baseName='docx-70-archived-gate-markings.docx';
export const inputName='design2-d109-gvml-content-c1661b77.docx';
export const main='word/document.xml',relations='word/_rels/document.xml.rels';
export const id='rGvmlTide2';
const a='http://schemas.openxmlformats.org/drawingml/2006/main';
const a14='http://schemas.microsoft.com/office/drawing/2010/main';
export const canvasUri='{42C33886-CC25-47f2-ACA8-312CCD89CECE}';
const shadowUri='{53640926-AAD7-44d8-BBD7-CCE9431645EC}';
const custom='http://schemas.openxmlformats.org/officeDocument/2006/customXml';
const marker=(uri,body)=>'<a:ext uri="'+uri+'">'+body+'</a:ext>';
const list=(role,record)=>'<a:extLst xmlns:a="'+a+'">'+record+
  marker('urn:waterworks:'+role,'<ww:local xmlns:ww="urn:waterworks" key="'+role+'"/>')+'</a:extLst>';
const rect=(x,y,w,h)=>'<a:off x="'+x+'" y="'+y+'"/><a:ext cx="'+w+'" cy="'+h+'"/>';
const identity=(id,name)=>'<a:cNvPr id="'+id+'" name="'+name+'"/>';
const canvas=marker(canvasUri,'<a14:isCanvas val="1"/>');
const shadow=marker(shadowUri,'<a14:shadowObscured val="true"/>');
const group='<w:p w14:paraId="9100D109"><w:r><w:drawing><wp:inline><wp:extent cx="3810000" cy="1270000"/>'+
  '<wp:docPr id="109" name="Tide gauge group"/><a:graphic xmlns:a="'+a+'"><a:graphicData uri="'+a+'">'+
  '<a:grpSp><a:nvGrpSpPr>'+identity(110,'Gauge')+'<a:cNvGrpSpPr/></a:nvGrpSpPr>'+
  '<a:grpSpPr><a:xfrm>'+rect(0,0,3810000,1270000)+'<a:chOff x="0" y="0"/><a:chExt cx="3810000" cy="1270000"/></a:xfrm></a:grpSpPr>'+
  '<a:sp><a:nvSpPr>'+identity(111,'Backing')+'<a:cNvSpPr/></a:nvSpPr><a:spPr><a:xfrm>'+rect(0,0,3810000,1270000)+'</a:xfrm>'+
  '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="E2ECE9"/></a:solidFill></a:spPr></a:sp>'+
  '<a:pic><a:nvPicPr>'+identity(112,'Seal')+'<a:cNvPicPr/></a:nvPicPr>'+
  '<a:blipFill><a:blip r:embed="rTidalFallback"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'+
  '<a:spPr><a:xfrm>'+rect(127000,127000,889000,889000)+'</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></a:spPr></a:pic>'+
  '<a14:contentPart r:id="'+id+'" bwMode="clr"><a14:nvContentPartPr><a14:cNvPr id="113" name="Ink record"/>'+
  '<a14:cNvContentPartPr/></a14:nvContentPartPr><a14:xfrm>'+rect(1120000,152400,2540000,812800)+'</a14:xfrm></a14:contentPart>'+
  list('group',canvas)+'</a:grpSp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
const relation='<Relationship Id="'+id+'" Type="'+custom+'" TargetMode="Internal" Target="../customXml/tidal-ink.xml"/>';
export function fixture(bytes,mutate=s=>s,changeRelationship=s=>s){
  const files=unzipSync(bytes);
  const src=strFromU8(files[main]),links=strFromU8(files[relations]);
  assert.ok(src.includes('rTidalInk')&&links.includes('rTidalFallback')&&!src.includes('xmlns:a14='));
  const next=src.replace('mc:Ignorable="w14 wp14"','xmlns:a14="'+a14+'" mc:Ignorable="w14 wp14 a14"')
    .replace('</pic:spPr>',list('picture',shadow)+'</pic:spPr>').replace('<w:body>','<w:body>'+group);
  assert.ok(next.includes(group)&&next.includes(shadow));
  files[main]=strToU8(mutate(next));
  files[relations]=strToU8(links.replace('</Relationships>',changeRelationship(relation)+'</Relationships>'));
  return Buffer.from(zipSync(files));
}
export function intact(before,after){
  const a=unzipSync(before),b=unzipSync(after);
  const kept=['word/media/image1.png','word/media/tidal-seal.png',relations,'word/embeddings/archive-report.bin','customXml/tidal-ink.xml'];
  for(const name of kept){assert.ok(a[name]);assert.deepEqual(a[name],b[name],name)}
  const xml=strFromU8(b[main]);
  for(const key of ['key="group"','key="picture"','r:id="rTidalInk"','r:embed="rTidalFallback"','name="Backing"','name="Seal"'])assert.ok(xml.includes(key),key);
  return kept;
}
