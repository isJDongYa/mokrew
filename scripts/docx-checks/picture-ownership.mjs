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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'picture-ownership');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, posix } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { wordStories } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/wordStories.js');
import { attachmentCommand, attachmentName, attachmentDocument, fallbackImage, assertPackageAttachment } from '../docx-attachment-cases.mjs';

const root=checkFiles.fixtures;
const output=checkFiles.output;
mkdirSync(output,{recursive:true});
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const report={build:buildId(),samples:{},edits:[],refused:[]};
const source={};
const main='word/document.xml',rels='word/_rels/document.xml.rels',shared='word/media/image1.png';
const fresh='docx-72-berth-route.png',replacement=readFileSync(join(root,fresh));
const png={fileName:'new-route.png',mimeType:'image/png',base64:replacement.toString('base64')};
report.replacement={name:fresh,sha256:hash(replacement)};
for(const [key,name,prefix] of [
  ['D034','docx-23-valve-marker-pictures.docx','3802ca01a370'],
  ['D035','docx-24-gantry-clearance-anchors.docx','bd0262fa9ac9'],
  ['D134',attachmentDocument,'81fc6a4b6367'],
  ['D136','docx-90-spillway-separate-stories.docx','fe5ea3fba69c'],
]){
  const data=source[key]=readFileSync(join(root,name));
  const sha256=hash(data);
  assert.ok(sha256.startsWith(prefix));
  report.samples[key]={name,sha256};
}
const get=(key,bytes=source[key])=>open(report.samples[key].name,Buffer.from(bytes));
const drawings=s=>s.read({scope:'drawings',limit:100}).word.items;
const selected=(s,id,storyId)=>s.read({scope:'drawings',id,...(storyId?{storyId}:{})}).word.item;
const media=s=>unzipSync(s.save());
const retired=(s,path)=>assert.equal(media(s)[path],undefined,path);
const cold=[];
const issues=async s=>(await s.validateSchema()).issues.map(x=>x.xpath).sort();
async function trial(s,key,label,command,verify,ids=['OB-02']){
  const before=s.ast(),prior=s.save(),revisions=[s.state().revision];
  const receipt=s.apply(command);
  assert.equal(receipt.changed,true,label);
  const after=s.ast(),values=verify(s);
  revisions.push(s.state().revision);
  assert.ok(s.undo());
  revisions.push(s.state().revision);
  assert.equal(s.ast(),before);
  assert.deepEqual(s.save(),prior);
  assert.ok(s.redo());
  revisions.push(s.state().revision);
  assert.equal(s.ast(),after);
  const bytes=s.save(),file=label+'.docx';
  const a=unzipSync(prior),b=unzipSync(bytes);
  const changed=[...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||hash(a[k])!==hash(b[k])).sort();
  assert.deepEqual([...receipt.changedParts].sort(),changed,label+' OPC');
  writeFileSync(join(output,file),bytes);
  cold.push(async()=>{
    const reopened=get(key,readFileSync(join(output,file)));
    assert.deepEqual(verify(reopened),values,label+' cold open');
    const schema=await issues(reopened);
    assert.deepEqual(schema,report.samples[key].schema,label+' XSD');
    reopened.close();
    report.edits.push({ids,key,label,command:command.kind,revisions,sourceHash:hash(prior),file,hash:hash(bytes),
      changed,schema,undo:true,redo:true,cold:true,values});
    console.log(label,'✓');
  });
}
function deny(s,key,label,command,match,ids=['OB-02']){
  const primary=s.ast(),state=s.state(),bytes=s.save();
  assert.throws(()=>s.apply(command),match);
  assert.equal(s.ast(),primary);
  assert.deepEqual(s.state(),state);
  assert.deepEqual(s.save(),bytes);
  report.refused.push({ids,key,label,command:command.kind,unchanged:true});
}
for(const key of Object.keys(source)){
  const s=get(key);
  report.samples[key].schema=await issues(s);
  s.close();
}
function display(s,id,expected,storyId){
  const info=selected(s,id,storyId);
  const blocks=new Map();
  wordStories(s.preview().word,s.ast().container,blocks);
  const all=blocks.get(info.storyId).flatMap(b=>b.runs??[]).map(r=>r.image).filter(im=>im?.drawingId===id);
  assert.equal(all.length,1);
  for(const field of ['resourceId','alt','placement','rotation','crop','anchor','width','height'])
    assert.deepEqual(all[0][field],info[field],id+' preview '+field);
  const resource=s.read({scope:'resources',limit:100}).word.items.find(item=>item.path===info.resourceId);
  assert.ok(resource);
  for(const path of [resource.id,info.resourceId]) assert.equal(hash(s.readPreviewResource(path).bytes),hash(expected));
  assert.equal(hash(media(s)[info.resourceId]),hash(expected));
  return info;
}
{
  const s=get('D034'),old=media(s)[shared];
  const one=display(s,'1',old),two=display(s,'2',old);
  assert.equal(one.resourceId,two.resourceId);
  assert.notEqual(hash(old),hash(replacement));
  await trial(s,'D034','replace-one-of-two',{kind:'word.replaceImage',drawingId:'1',...png},doc=>{
    const a=display(doc,'1',replacement),b=display(doc,'2',old),packed=media(doc);
    assert.notEqual(a.resourceId,b.resourceId);
    assert.equal(a.alt,one.alt);
    assert.deepEqual(b,two);
    const markers=strFromU8(packed[main]).match(/<a:blip\b[^>]*>/gu);
    assert.equal(markers.length,2);
    assert.ok(!markers[0].includes('rId9')&&markers[1].includes('rId9'));
    assert.match(strFromU8(packed[rels]),/<Relationship Id="rId9"[^>]*Target="media\/image1.png"/u);
    return {first:a.resourceId,second:b.resourceId,old:hash(old),new:hash(replacement)};
  },['OB-02','WC-072']);
  await trial(s,'D034','delete-last-original',{kind:'word.deleteDrawing',drawingId:'2'},doc=>{
    retired(doc,shared);
    const a=display(doc,'1',replacement);
    assert.doesNotMatch(strFromU8(media(doc)[rels]),/Id="rId9"/u);
    return {retired:shared,survived:a.resourceId};
  },['OB-02','WC-079']);
  s.close();
}
{
  const s=get('D035'),old=media(s)[shared],a=display(s,'1',old),dest='word:para:E0000011';
  const page=doc=>{
    const xml=strFromU8(media(doc)[main]);
    const start=xml.indexOf('<wp:docPr id="1"');
    assert.ok(start>0);
    return 1+(xml.slice(0,start).match(/<w:br w:type="page"/gu)??[]).length;
  };
  assert.equal(page(s),1);
  assert.equal(a.anchor.wrap,'tight');
  const previous=drawings(s).filter(o=>o.id!=='1').map(o=>selected(s,o.id));
  const verify=(target,offset,physical)=>doc=>{
    const b=display(doc,'1',old);
    assert.equal(b.paragraphId,target);
    assert.equal(b.startOffset,offset);
    assert.equal(page(doc),physical);
    assert.deepEqual(b.anchor,a.anchor);
    assert.deepEqual(drawings(doc).filter(o=>o.id!=='1').map(o=>selected(doc,o.id)),previous);
    return {target,offset,physical,anchor:b.anchor};
  };
  const move=(paragraphId,offset)=>({kind:'word.moveImageAnchor',drawingId:'1',paragraphId,offset});
  await trial(s,'D035','move-tight-to-next-page',move(dest,3),verify(dest,3,2),['OB-02','WC-074']);
  await trial(s,'D035','move-tight-back',move(a.paragraphId,0),verify(a.paragraphId,0,1),['OB-02','WC-074']);
  s.close();
}
{
  const derivative='embedded-'+attachmentDocument;
  const payload=readFileSync(join(root,attachmentName));
  // A full run can schedule either suite first. Build an isolated copy unless
  // the caller explicitly requested the other suite's persisted document.
  if (!process.env.MOKREW_DOCX_PICTURE_SAMPLES) {
    const input=get('D134');
    try {
      const previewImage={fileName:fallbackImage,mimeType:'image/png',base64:readFileSync(join(root,fallbackImage)).toString('base64')};
      assert.ok(input.apply(attachmentCommand(input,payload,previewImage)).changed);
      writeFileSync(join(output,derivative),input.save());
    } finally { input.close(); }
  }
  const bytes=readFileSync(join(process.env.MOKREW_DOCX_PICTURE_SAMPLES??output,derivative));
  const packagePart=assertPackageAttachment(bytes,payload);
  report.attachment={name:derivative,sha256:hash(bytes),source:'D134',payload:hash(payload)};
  const s=get('D134',bytes),packed=media(s);
  const retained='word/embeddings/river-reading.xlsx',capsule='word/embeddings/archive-report.bin';
  const pkg=s.preview().word.blocks.find(b=>b.partPath===packagePart);
  const other='archive-capsule-preview',drop=drawingId=>({kind:'word.deleteDrawing',drawingId});
  assert.ok(pkg.drawingId&&pkg.previewResourceId);
  assert.equal(selected(s,other).previewResourceId,shared);
  const original=hash(packed[shared]);
  const checkPackage=doc=>{
    const now=media(doc);
    assert.equal(assertPackageAttachment(doc.save(),payload),packagePart);
    assert.equal(hash(now[retained]),hash(packed[retained]));
    assert.equal(hash(now[pkg.previewResourceId]),hash(packed[pkg.previewResourceId]));
    return now;
  };
  await trial(s,'D134','delete-shared-picture',drop('1'),doc=>{
    const now=checkPackage(doc);
    assert.ok(!drawings(doc).some(d=>d.id==='1'));
    assert.equal(selected(doc,other).previewResourceId,shared);
    assert.equal(hash(now[shared]),original);
    assert.equal(hash(now[capsule]),hash(packed[capsule]));
    assert.match(strFromU8(now[rels]),/Id="rId9"/u);
    assert.match(strFromU8(now[main]),/<v:imagedata[^>]*r:id="rId9"/u);
    return {remaining:other,fallback:shared,sha256:original};
  },['WC-079']);
  await trial(s,'D134','delete-final-fallback',drop(other),doc=>{
    const now=checkPackage(doc);
    assert.ok(!now[shared]&&!now[capsule]);
    assert.doesNotMatch(strFromU8(now[rels]),/Id="(?:rId9|rOpaqueCapsule)"/u);
    assert.ok(!drawings(doc).some(d=>d.id===other));
    return {removed:[shared,capsule],kept:packagePart};
  },['WC-079']);
  await trial(s,'D134','delete-final-package',drop(pkg.drawingId),doc=>{
    const now=media(doc);
    assert.ok(!now[packagePart]&&!now[pkg.previewResourceId]);
    assert.equal(hash(now[retained]),hash(packed[retained]));
    assert.doesNotMatch(strFromU8(now[rels]),/relationships\/image"/u);
    const ole=parts=>strFromU8(parts[rels]).match(/<Relationship [^>]*relationships\/oleObject"[^>]*>/gu);
    assert.deepEqual(ole(now),ole(packed).filter(t=>t.includes('Id="rRemoteSheet"')));
    assert.match(ole(now)[0],/TargetMode="External"/u);
    assert.equal(drawings(doc).length,0);
    return {removed:[packagePart,pkg.previewResourceId],unrelated:retained};
  },['WC-079']);
  s.close();
}

// An in-memory D136 copy hosts D035's original wrap polygon in seven
// stories. Reuse the same rId in separate parts and the same binary target.
const stories=[
  ['body','word/document.xml','00009006'],
  ['header','word/header1.xml','00009020'],
  ['footer','word/footer1.xml','00009021'],
  ['footnote','word/annotations/field-notes.xml','00009031'],
  ['endnote','word/notes/closing-record.xml','00009032'],
  ['comment','word/comments.xml',null],
  ['text-box','word/document.xml','00009030'],
];
function seeded(source,donor){
  const files=unzipSync(source),images=unzipSync(donor);
  const drawing=strFromU8(images['word/document.xml']).match(/<w:drawing>.*?<\/w:drawing>/su)[0];
  const root='http://schemas.openxmlformats.org/',r=root+'officeDocument/2006/relationships',d=root+'drawingml/2006/';
  const namespaces=' xmlns:wp="'+d+'wordprocessingDrawing" xmlns:r="'+r+'" xmlns:a="'+d+'main" xmlns:pic="'+d+'picture"';
  const media='word/media/story.png';
  files[media]=images['word/media/image1.png'];
  const types=strFromU8(files['[Content_Types].xml']);
  if(!types.includes('Extension="png"')) files['[Content_Types].xml']=strToU8(types.replace('<Override ','<Default Extension="png" ContentType="image/png"/><Override '));
  for(const [i,[kind,path,paragraph]] of stories.entries()){
    const xml=strFromU8(files[path]);
    const target=xml.indexOf(paragraph??'<w:p>');
    const end=xml.indexOf('</w:p>',target);
    if(target<0||end<0)throw Error(kind);
    const copy=drawing.replace('<w:drawing>','<w:drawing'+namespaces+'>')
      .replace('r:embed="rId9"','r:embed="rScoped"')
      .replace('<wp:docPr id="1"','<wp:docPr id="'+(8001+i)+'"');
    const peer=copy.replace('relativeHeight="10"','relativeHeight="20"')
      .replace('<wp:docPr id="'+(8001+i)+'"','<wp:docPr id="'+(8101+i)+'"');
    files[path]=strToU8(xml.slice(0,end)+'<w:r>'+copy+'</w:r><w:r>'+peer+'</w:r>'+xml.slice(end));
    const dir=posix.dirname(path),rels=dir+'/_rels/'+posix.basename(path)+'.rels';
    const doc=files[rels]?strFromU8(files[rels]):'<Relationships xmlns="'+root+'package/2006/relationships"></Relationships>';
    if(!doc.includes('Id="rScoped"'))files[rels]=strToU8(doc.replace('</Relationships>',
      '<Relationship Id="rScoped" Type="'+r+'/image" Target="'+posix.relative(dir,media)+'"/></Relationships>'));
  }
  return zipSync(files);
}
{
  const input=seeded(source.D136,source.D035),s=get('D136',input);
  report.variant={source:'D136',drawing:'D035',sha256:hash(input)};
  assert.deepEqual(await issues(s),report.samples.D136.schema);
  const original='word/media/story.png',old=media(s)[original],all=drawings(s);
  assert.equal(all.filter(o=>o.resourceId===original).length,14);
  const box=all.find(o=>o.id==='900');
  assert.equal(box.drawingKind,'text-box');
  const crop={left:3,top:4,right:5,bottom:6};
  for(const [i,[kind,partPath]] of stories.entries()){
    const drawingId=String(8001+i),peer=String(8101+i),storyId=all.find(item=>item.id===drawingId).storyId;
    const scope={drawingId,storyId},picture=doc=>selected(doc,drawingId,storyId);
    const one=display(s,drawingId,old,storyId);
    assert.equal(one.storyKind,kind);
    assert.equal(one.partPath,partPath);
    assert.equal(one.anchor.relativeHeight,10);
    assert.equal(one.access,'editable');
    assert.equal(selected(s,peer,storyId).anchor.relativeHeight,20);
    const {items}=s.read({scope:'drawings',storyId,limit:32}).word;
    assert.ok(items.every(item=>item.storyId===storyId));
    const localRels=posix.join(posix.dirname(partPath),'_rels',posix.basename(partPath)+'.rels');
    const originalBinding=hash(media(s)[localRels]);
    const otherStory=all.find(item=>item.storyId!==storyId).storyId;
    deny(s,'D136',kind+'-other-owner',{kind:'word.replaceImage',...scope,storyId:otherStory,...png},/selected story/u);
    await trial(s,'D136',kind+'-layer',{kind:'word.shiftImageLayer',...scope,direction:'forward',peerIds:[peer]},doc=>{
      const now=display(doc,drawingId,old,storyId);
      assert.equal(now.anchor.relativeHeight,20);
      assert.equal(selected(doc,peer,storyId).anchor.relativeHeight,10);
      assert.equal(hash(media(doc)[localRels]),originalBinding);
      return {...scope,partPath,layer:now.anchor.relativeHeight,peerHeight:10,source:hash(old)};
    });
    const properties={alt:'Crop '+kind,rotation:17,crop,horizontalOffset:12,verticalOffset:23,
      horizontalRelativeFrom:'margin',verticalRelativeFrom:'paragraph'};
    const geometry=doc=>{
      const now=picture(doc);
      assert.equal(now.alt,properties.alt);
      assert.equal(now.rotation,17);
      assert.deepEqual(now.crop,crop);
      assert.deepEqual(now.anchor.horizontal,{relativeFrom:'margin',offset:12});
      assert.deepEqual(now.anchor.vertical,{relativeFrom:'paragraph',offset:23});
      assert.equal(now.anchor.relativeHeight,20);
      assert.deepEqual(now.anchor.polygon,one.anchor.polygon);
      assert.equal(now.anchor.wrap,'tight');
      assert.equal(now.paragraphId,one.paragraphId);
      return {...scope,partPath,owner:now.paragraphId,crop:now.crop,rotation:now.rotation,
        alt:now.alt,layer:now.anchor.relativeHeight,x:now.anchor.horizontal,y:now.anchor.vertical};
    };
    await trial(s,'D136',kind+'-geometry',{kind:'word.setImageProperties',...scope,...properties},doc=>{
      display(doc,drawingId,old,storyId);
      assert.equal(hash(media(doc)[localRels]),originalBinding);
      return geometry(doc);
    });
    await trial(s,'D136',kind+'-replace',{kind:'word.replaceImage',...scope,...png,fileName:kind+'-route.png'},doc=>{
      const current=display(doc,drawingId,replacement,storyId);
      const remaining=display(doc,peer,old,storyId);
      assert.equal(remaining.resourceId,original);
      assert.notEqual(current.resourceId,original);
      assert.ok(strFromU8(media(doc)[localRels]).includes('Id="rScoped"'));
      return {...geometry(doc),resource:current.resourceId,peer:remaining.resourceId};
    });
    const last=i===stories.length-1;
    await trial(s,'D136',kind+'-remove-original',{kind:'word.deleteDrawing',drawingId:peer,storyId},doc=>{
      const packed=media(doc);
      display(doc,drawingId,replacement,storyId);
      const retained=drawings(doc).filter(item=>item.resourceId===original);
      assert.equal(retained.length,12-i*2);
      assert.equal(!!packed[original],!last);
      const localUsage=retained.some(item=>item.partPath===partPath);
      assert.equal(strFromU8(packed[localRels]).includes('Id="rScoped"'),localUsage);
      assert.equal(drawings(doc).find(d=>d.id==='900').drawingKind,'text-box');
      return {...geometry(doc),remaining:retained.length,originalReleased:last,localUsage};
    });
  }
  s.close();
}
for(const verify of cold) await verify();
for(const {name,sha256} of Object.values(report.samples)) assert.equal(hash(readFileSync(join(root,name))),sha256);
assert.equal(buildId(),report.build);
writeFileSync(join(output,'picture-ownership.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.build,report.edits.length+' edits',report.refused.length+' refusals');
