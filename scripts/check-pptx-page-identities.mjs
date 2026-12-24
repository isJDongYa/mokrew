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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const [root,dir]=process.argv.slice(2);
mkdirSync(dir,{recursive:true});
const sha=b=>createHash('sha256').update(b).digest('hex');
const report={build:buildId(),sources:{},cases:[]};
function load(file){
 const b=readFileSync(join(root,file));report.sources[file]=sha(b);
 return b;
}
const save=(file,b)=>{writeFileSync(join(dir,file),b);return sha(readFileSync(join(dir,file)))};
const write=()=>save('identity.json',JSON.stringify(report,null,2));
const cmd=(kind,props)=>({kind:'presentation.'+kind,...props});
const model=d=>d.ast().presentation;
const slide=(d,id)=>model(d).slides.find(s=>s.id===id);
const get=(d,selector)=>d.preview({view:'pptx-agent-ast',selector}).pptx;
const img=(d,page,tag)=>save(tag+'.png',d.preview({view:'pptx-agent-page',selector:{page,width:1024}}).bytes);
function cycle(d,caseName,commands,inspect){
 const original=d.serialize();
 const input=save(caseName+'-original.pptx',original);d.close();
 const live=open(caseName+'.pptx',original);
 const read=(d,tag)=>JSON.parse(JSON.stringify(inspect(d,caseName+'-'+tag)));
 const before=read(live,'before');
 live.apply({kind:'document.batch',commands});
 const after=read(live,'after');
 assert.ok(live.undo());assert.deepEqual(read(live,'undo'),before);
 assert.ok(live.redo());assert.deepEqual(read(live,'redo'),after);
 const output=save(caseName+'-saved.pptx',live.serialize());
 live.close();
 const cold=open(caseName+'.pptx',readFileSync(join(dir,caseName+'-saved.pptx')));
 const restored=read(cold,'reopen');
 assert.deepEqual(restored,after);
 cold.close();report.cases.push({tag:caseName,input,output,before,after,restored});write();
 return {before,after};
}
{
 const name='pptx-15-section-organization.pptx',d=open(name,load(name));
 const ids=['258','259'];
 d.apply(cmd('setSlideHidden',{slideId:ids[0],hidden:true}));
 for(const [i,id]of ids.entries())d.apply(cmd('setShapeAction',{slideId:'256',shapeId:String(i+2),action:{kind:'slide',targetSlideId:id}}));
 d.apply(cmd('addCustomShow',{name:'Two hidden pages',slideIds:[...ids,'261',ids[0]]}));
 const custom=model(d).customShows.at(-1);
 d.apply(cmd('setShowProperties',{selection:{kind:'customShow',id:custom.id}}));
 const inspect=d=>{
   const view=get(d,{scope:'slides',detail:true});
   const links=['2','3'].map(shapeId=>{
     const link=get(d,{scope:'shape',page:1,shapeId,detail:true}).shape.clickAction;
     assert.equal(link.kind,'slide');
     return model(d).slides.find(s=>s.partPath===link.target).id;
   });
   const pages=ids.map(id=>({id,hidden:slide(d,id).hidden,part:slide(d,id).partPath,section:model(d).sections.find(s=>s.slideIds.includes(id)).id}));
   return {links,pages,order:model(d).slides.map(s=>s.id),roster:view.showOrder.items.map(s=>[s.slideId,s.page])};
 };
 const {before,after}=cycle(d,'hidden',[cmd('addSlide',{position:2,name:'Before hidden'})],inspect);
 assert.deepEqual(before.links,ids);assert.deepEqual(after.links,ids);
 assert.deepEqual(before.pages,after.pages);assert.ok(after.pages.every(s=>s.hidden));
 assert.deepEqual(before.roster.map(([id])=>id),custom.slideIds);
 assert.deepEqual(after.roster,before.roster.map(([id,n])=>[id,n+1]));
 assert.deepEqual(after.order.filter(id=>before.order.includes(id)),before.order);
 console.log('hidden',after.roster);
}
{
 const name='pptx-17-master-layout-design.pptx',d=open(name,load(name));
 const layoutPartPath='ppt/slideLayouts/slideLayout9.xml';
 d.apply(cmd('addSlide',{layoutPartPath,position:0}));
 const first=model(d).slides[0],slideId=first.id;
 const title=first.elements.find(e=>e.placeholder?.type==='title');
 const slot=first.elements.find(e=>e.placeholder?.type==='pic');
 assert.ok(title&&slot);
 d.apply(cmd('setShapeText',{slideId,shapeId:title.id,paragraphs:[{runs:[{text:'Lake test',bold:true,fontSize:29}]}]}));
 const poster=load('pptx-55-replacement-poster.png');
 d.apply(cmd('addImage',{slideId,name:'Observed lake',mimeType:'image/png',dataBase64:poster.toString('base64'),placeholderId:slot.id}));
 d.apply(cmd('reorderShape',{slideId,shapeId:slot.id,position:0}));
 const inspect=(d,tag)=>{
  const s=slide(d,slideId);
  const t=s.elements.find(e=>e.id===title.id),picture=s.elements.find(e=>e.id===slot.id);
  assert.ok(t&&picture);
  const run=t.textBody.paragraphs[0].runs[0];
  return {order:s.elements.map(e=>e.id),title:[t.id,t.placeholder,t.text,run.fontSize,run.bold],graphic:[picture.id,picture.placeholder,picture.type,sha(d.readPreviewResource(picture.resourceId).bytes)],
    master:s.master.partPath,layout:s.layout.partPath,bounds:t.bounds,pictureBounds:picture.bounds,image:img(d,1,tag)};
 };
 const {before,after}=cycle(d,'slots',[cmd('setSlideLayout',{slideId,layoutPartPath:'ppt/slideLayouts/slideLayout4.xml'})],inspect);
 assert.notEqual(before.layout,after.layout);
 assert.deepEqual(before.graphic,after.graphic);assert.equal(after.graphic[3],sha(poster));
 assert.deepEqual(before.title,after.title);assert.deepEqual(after.title.slice(2),['Lake test',29,true]);
 assert.equal(before.order[0],slot.id);
 console.log('slots',before.layout,after.layout,before.order);
}
{
 const name='pptx-17-master-layout-design.pptx',d=open(name,load(name));
 const slideId='256',text='Private lake briefing 7903';
 const layoutPartPath=model(d).layouts.find(l=>l.name==='Calibration worksheet').partPath;
 const inspect=(d,tag)=>{
   const s=slide(d,slideId);
   const notes=s.notes?.text;
   const audience=s.elements.map(e=>e.text).filter(Boolean);
   assert.ok(!audience.join('').includes(text));
   return {notes,audience,image:img(d,1,tag),layout:s.layout.partPath,master:s.master.partPath};
 };
 const {before,after}=cycle(d,'private',[cmd('setNotesText',{slideId,paragraphs:[{runs:[{text}]}]}),
  cmd('setSlideLayout',{slideId,layoutPartPath})],inspect);
 assert.notEqual(before.master,after.master);
 assert.deepEqual(before.audience,after.audience);
 assert.equal(after.notes,text);
 console.log('masters',before.master,after.master);
}
