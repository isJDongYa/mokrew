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
import {strToU8,unzipSync} from 'fflate';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {open,act,roundtrip,main,nodes,at,attr,tree,sha,record,sample,xml,pack,out,w,w14,mc,r} from './fixture.mjs';
const original=sample('docx-24-gantry-clearance-anchors.docx');
const source=xml(original);
const wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const wp14='http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing';
const v='urn:schemas-microsoft-com:vml';
const before=source.match(/<w:drawing>[\s\S]*?<\/w:drawing>/u)[0];
const placement=before.replace('<wp:anchor ','<wp:anchor wp14:anchorId="7FFFFFFF" wp14:editId="00000001" xmlns:q="urn:custom" q:anchorId="foreign" q:editId="x" ')
  .replace('<wp:align>center</wp:align>','<wp14:pctPosHOffset>12500</wp14:pctPosHOffset>')
  .replace('<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset>', '<wp:positionV relativeFrom="page"><wp14:pctPosVOffset>-3.5%</wp14:pctPosVOffset>')
  .replace('</wp:anchor>','<wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>40000</wp14:pctWidth></wp14:sizeRelH>'+
     '<wp14:sizeRelV relativeFrom="page"><wp14:pctHeight>12.5%</wp14:pctHeight></wp14:sizeRelV></wp:anchor>');
const fallback='<w:pict w14:anchorId="45F0A97C"><v:shape id="fallback" style="width:184pt;height:136pt"><v:imagedata r:id="rId9"/></v:shape></w:pict>';
const shape='<mc:AlternateContent><mc:Choice Requires="wp14">'+placement+'</mc:Choice><mc:Fallback>'+fallback+'</mc:Fallback></mc:AlternateContent>';
const fixture=(drawing=shape)=>pack({...unzipSync(original),[main]:strToU8(source.replace(before,drawing))});
const input=fixture();
writeFileSync(join(out,'placement-input.docx'),input);
const images=ast=>ast.word.blocks.flatMap(p=>(p.runs??[]).flatMap((run,i)=>run.image?[{...run.image,parent:p.id,index:i}]:[]));
const rows=[];
const payload=sha(unzipSync(original)['word/media/image1.png']);
function inspect(ast,bytes,mode){
  const copies=nodes(tree(ast),'AlternateContent',mc);
  assert.equal(copies.length,mode==='copy'?2:1);
  const records=[],used=new Set();
  for(const [i,copy] of copies.entries()){
    const selected=at(copy,'Choice',mc),fallback=at(copy,'Fallback',mc);
    const n=at(selected,'anchor',wp),id=attr(at(n,'docPr',wp),'id').value;
    const img=images(ast).find(image=>image.drawingId===id);
    assert.ok(img);
    const picture=at(fallback,'pict',w);
    const anchorId=attr(n,'anchorId',wp14).value,editId=attr(n,'editId',wp14)?.value,legacy=attr(picture,'anchorId',w14).value;
    const lookup=attr(at(fallback,'imagedata',v),'id',r).value;
    assert.equal(img.relationshipId,lookup);
    assert.equal(sha(unzipSync(bytes)[img.resourceId]),payload);
    assert.equal(attr(n,'anchorId','urn:custom').value,'foreign');assert.equal(attr(n,'editId','urn:custom').value,'x');
    assert.equal(nodes(selected,'pctPosVOffset',wp14).length,1);
    const a=img.anchor;
    assert.deepEqual(a.vertical,{relativeFrom:'page',percent:-3.5});
    assert.deepEqual(a.relativeWidth,{relativeFrom:'margin',percent:40});
    assert.deepEqual(a.relativeHeightSize,{relativeFrom:'page',percent:12.5});
    assert.deepEqual(a.horizontal,mode==='coordinate'?{relativeFrom:'margin',offset:51}:{relativeFrom:'margin',percent:12.5});
    if(i===0){
      assert.equal(anchorId,'7FFFFFFF');assert.equal(legacy,'45F0A97C');
      assert.equal(editId,mode==='copy'||mode==='sibling'?'00000001':undefined);
      if(mode==='move')assert.equal(img.parent,'word:para:E0000011');
    }else assert.ok(editId&&editId!=='00000001');
    for(const value of [anchorId,legacy,editId].filter(Boolean)){
      assert.match(value,/^[0-9A-F]{8}$/u);assert.ok(parseInt(value,16)>0&&parseInt(value,16)<0x80000000&&!used.has(value));
      used.add(value);
    }
    records.push({anchorId,editId,legacy,id,parent:img.parent,lookup,payload,geometry:[a.horizontal,a.vertical,a.relativeWidth,a.relativeHeightSize]});
  }
  return records;
}
for(const [tag,command] of [
  ['move',{kind:'word.moveImageAnchor',drawingId:'1',paragraphId:'word:para:E0000011',offset:2}],
  ['coordinate',{kind:'word.setImageProperties',drawingId:'1',horizontalOffset:51}],
  ['sibling',{kind:'word.setImageProperties',drawingId:'2',alt:'Changed peer'}],
  ['copy',{kind:'word.insertDocumentContent',base64:input.toString('base64')}],
]){
  let preview;
  rows.push(roundtrip('placement-'+tag,input,s=>{
    const before=inspect(s.ast(),input,'sibling');act(s,command);preview=s.serialize();
    return {before};
  },(ast,bytes,cold)=>inspect(ast,cold?bytes:preview,tag),{addedResources:tag==='copy'}));
}
record('placements',rows);
const negatives=[];
for(const [label,change,absent] of [
  ['wrong-axis',s=>s.replaceAll('wp14:pctPosHOffset','wp14:pctPosVOffset'),'horizontal'],
  ['foreign-offset',s=>s.replaceAll('wp14:pctPosVOffset','q:pctPosVOffset'),'vertical'],
  ['scientific',s=>s.replace('-3.5%','1e3%'),'vertical'],
  ['wrong-basis',s=>s.replace('sizeRelH relativeFrom="margin"','sizeRelH relativeFrom="topMargin"'),'relativeWidth'],
  ['wrong-dimension',s=>s.replaceAll('wp14:pctHeight','wp14:pctWidth'),'relativeHeightSize'],
  ['duplicate-width',s=>s.replace('</wp14:sizeRelH>','<wp14:pctWidth>10%</wp14:pctWidth></wp14:sizeRelH>'),'relativeWidth'],
  ['zero-size',s=>s.replace('12.5%','0%'),'relativeHeightSize'],
  ['wrong-namespace',s=>s.replaceAll('wp14:sizeRelH','q:sizeRelH'),'relativeWidth'],
]){
 const malformed=change(shape);
 assert.notEqual(malformed,shape);
 negatives.push(roundtrip('malformed-'+label,fixture(malformed),s=>{
   act(s,{kind:'word.setImageProperties',drawingId:'2',alt:'Peer only'});
 },ast=>{
   const img=images(ast).find(i=>i.drawingId==='1'),axis=img.anchor[absent];
   if(absent==='horizontal'||absent==='vertical')assert.equal(axis.percent,undefined);else assert.equal(axis,undefined);
   const anchor=at(tree(ast),'anchor',wp);
   assert.equal(attr(anchor,'editId',wp14).value,'00000001');
   const fallback=at(tree(ast),'pict',w);assert.equal(attr(fallback,'anchorId',w14).value,'45F0A97C');
   return {absent,geometry:[img.anchor.horizontal,img.anchor.vertical,img.anchor.relativeWidth,img.anchor.relativeHeightSize]};
 }));
}
record('placement-invalid',negatives);
