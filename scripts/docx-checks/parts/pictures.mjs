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
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {unzipSync} from 'fflate';
import {crc32} from 'node:zlib';
import {open,act,roundtrip,edit,main,nodes,at,attr,tree,sha,record,sample,parsed,pack,children} from './fixture.mjs';
const file='docx-96-intake-signal.svg',svg=sample(file);
const canvas=createCanvas(320,200);canvas.getContext('2d').drawImage(await loadImage(svg),0,0,320,200);
const bitmap=canvas.toBuffer('image/png');
// Explicit PNG source resolution for the local-compression contrast, in pixels per metre.
const density=Buffer.alloc(21);density.writeUInt32BE(9);density.write('pHYs',4);
density.writeUInt32BE(5669,8);density.writeUInt32BE(5669,12);density[16]=1;
density.writeUInt32BE(crc32(density.subarray(4,17)),17);
const png=Buffer.concat([bitmap.subarray(0,33),density,bitmap.subarray(33)]);
assert.equal(Math.round(png.readUInt32BE(png.indexOf('pHYs')+4)*0.0254),144);
const base=sample('docx-96-water-shift-icon-legend.docx');
const launch=open('icons.docx',base);
act(launch,{kind:'word.insertImage',fileName:file,alt:'Intake signal',width:96,height:60,mimeType:'image/png',
 svgBase64:svg.toString('base64'),base64:png.toString('base64')});
const bytes=launch.serialize();launch.close();
const a='http://schemas.openxmlformats.org/drawingml/2006/main';
const get=ast=>ast.word.blocks.flatMap(b=>b.runs??[]).map(r=>r.image).filter(img=>img?.name===file);
const seed=(local,decorative,wrong=false)=>edit(bytes,main,root=>{
 const docPr=at(root,'docPr'),blip=at(root,'blip',a);
 const deco='<a:extLst xmlns:a="'+a+'"><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}">'+
  '<d:decorative xmlns:d="http://schemas.microsoft.com/office/drawing/2017/decorative" val="'+decorative+'"/></a:ext></a:extLst>';
 docPr.children.push(at(parsed(deco),'extLst',a));
 const localXml='<a:ext xmlns:a="'+a+'" uri="'+(wrong?'other':'{28A0092B-C50C-407E-A947-70E740481C1C}')+'">'+
  '<a14:useLocalDpi xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" '+(local===undefined?'':'val="'+local+'"')+'/></a:ext>';
 at(blip,'extLst',a).children.push(at(parsed(localXml),'ext',a));
 const n=at(parsed('<p cstate="print" dpi="144"/>'),'p');
 blip.attributes.push(attr(n,'cstate'));at(root,'blipFill').attributes.push(attr(n,'dpi'));
 const drawing=at(root,'drawing');
 const run=nodes(root,'r').find(n=>n.children.includes(drawing));
 const copy=structuredClone(drawing);attr(at(copy,'docPr'),'id').value='9961';
 attr(at(copy,'docPr'),'descr').value='Shared';
 run.children.push(copy);
});
const rows=[];
for(const [name,local,deco,wrong] of [['on','1','0'],['off','0','1'],['default',undefined,'1'],['wrong','1','1',true]]){
 const source=seed(local,deco,wrong);
 rows.push(roundtrip('pictures-'+name,source,s=>{
   const [first,copy]=get(s.ast());
   assert.equal(first.vectorPartPath,copy.vectorPartPath);assert.equal(first.fallbackResourceId,copy.fallbackResourceId);
   assert.equal(first.alt,'Intake signal');assert.equal(copy.alt,'Shared');
   assert.equal(first.decorative,deco==='1');assert.equal(first.pictureResolution.defaultDpi,300);
   assert.equal(first.pictureResolution.dpi,144);assert.equal(first.pictureResolution.state,'print');
   assert.equal(first.pictureResolution.useLocalDpi,wrong?undefined:local!=='0');
   assert.equal(first.pictureResolution.compressionSource,!wrong&&local!=='0'?'blip':'document');
   act(s,{kind:'word.deleteDrawing',drawingId:first.drawingId});
   return {base:sha(base),preset:sha(bytes),pair:[first.drawingId,copy.drawingId]};
 },(ast,data,cold)=>{
   const images=get(ast);assert.equal(images.length,1);
   const img=images[0];assert.equal(img.alt,'Shared');assert.equal(img.decorative,deco==='1');
   assert.equal(img.resourceId,img.vectorPartPath);assert.ok(img.fallbackResourceId!==img.vectorPartPath);
   assert.equal(nodes(tree(ast),'svgBlip').length,1);
   if(cold){
     const zip=unzipSync(data);
     assert.deepEqual(Buffer.from(zip[img.vectorPartPath]),svg);
     assert.deepEqual(Buffer.from(zip[img.fallbackResourceId]),png);
     const content=Buffer.from(zip['[Content_Types].xml']).toString('utf8');assert.ok(content.includes('image/svg+xml'));assert.ok(content.includes('image/png'));
     const disabled=open('fallback.docx',pack({...zip,[img.vectorPartPath]:new Uint8Array([0])}));
     try{assert.equal(get(disabled.ast())[0].resourceId,img.fallbackResourceId)}finally{disabled.close()}
   }
   return {id:img.drawingId,sourcePngDpi:144,dpi:img.pictureResolution,decorative:img.decorative,alt:img.alt,svg:sha(svg),png:sha(png)};
 }));
}
record('pictures',rows);
