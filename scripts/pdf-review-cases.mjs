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
import { sha } from './pdf-edit-cycle.mjs';

const cmd=(operation,parameters)=>({operation,pageNumber:1,...parameters});
const notes=s=>s.pages[0].notes;
const find=(s,type)=>notes(s).find(n=>n.subtype===type);
const fresh=(a,b)=>notes(a).find(n=>!notes(b).some(prior=>n.id===prior.id));
const root='annot:12:0';
const parent=s=>notes(s).find(n=>n.id===root);
const add=command=>({apply})=>apply(command);
const change=(type,parameters)=>s=>cmd('update'+type+'Annotation',{annotationId:find(s,type).id,...parameters});
const entry=async(query,note)=>{
  const [objectNumber,generationNumber]=note.ref.split(':').map(Number);
  return (await query('object',{objectNumber,generationNumber})).value.entries;
};
const quad=[114.028,600.6,137.38,600.6,114.028,588,137.38,588];
const asset='pdf-19-review-exchange.xfdf';
const attach=ctx=>cmd('addFileAttachmentAnnotation',{x:47,y:450,width:20,height:20,iconName:'Paperclip',
  filename:asset,dataBase64:ctx.sample(asset).toString('base64')});
const fileAttachment={file:4,async capture(query,{resource}){
  const note=(await query('annotations',{page:1})).items.find(row=>row.annotation.fileAttachment)?.annotation;
  if(!note)return {};
  return {attachment:sha(await resource(note.fileAttachment.resourceId)),icon:(await entry(query,note)).Name.value};
}};
const stamp=cmd('addStampAnnotation',{stampName:'Approved',x:45,y:275,width:120,height:40,text:'Reviewed',
  color:[.4,.2,.6],opacity:.6});
const popup=cmd('addPopupAnnotation',{parentAnnotationId:root,x:305,y:370,width:134,height:66,open:false});
const reply=cmd('addReplyAnnotation',{parentAnnotationId:root,text:'Checked',replyType:'R',
  authorName:'Reviewer A',x:180,y:588,width:20,height:20});
const ink=[[32,96,50,140,66,90],[100,112,155,160,184,90]];
const color=[.25,.5,.75],fillColor=[.8,.4,.2];
const exchange=ctx=>({operation:'importAnnotations',pageNumbers:[1],dataBase64:ctx.sample(asset).toString('base64')});

const checks=[
  {id:'002',...fileAttachment,edit:(_,ctx)=>attach(ctx),verify(a,b,ctx){
    assert.equal(a.attachment,sha(ctx.sample(asset)));
    assert.equal(a.icon,'Paperclip');
    assert.equal(fresh(a,b).fileAttachment.filename,asset);
  }},
  {id:'006',edit:popup,verify(a,b) {
    const note=fresh(a,b);
    assert.equal(notes(a).length,notes(b).length+1);
    assert.equal(note.subtype,'Popup');
    assert.equal(note.parentRef,parent(a).ref);
    assert.equal(note.ref,parent(a).popupRef);
    assert.equal(parent(a).contents,parent(b).contents);
  }},
  {id:'009',edit:cmd('addShapeAnnotation',{shapeType:'Square',geometry:[43,180,162,227],color,fillColor,width:3}),
   async verify(a,b,{query}){
    const n=fresh(a,b),obj=await entry(query,n);
    assert.equal(n.subtype,'Square');
    assert.equal(n.rect[2]-n.rect[0],119);
    assert.equal(n.rect[3]-n.rect[1],47);
    assert.deepEqual(obj.C,color);assert.deepEqual(obj.IC,fillColor);
    assert.ok(obj.AP);
   }},
  {id:'010',file:74,edit:stamp,async verify(a,b,{query}){
    const n=fresh(a,b),obj=await entry(query,n);
    assert.equal(n.subtype,'Stamp');
    assert.equal(obj.Name.value,'Approved');
    assert.equal(n.contents,'Reviewed');
    assert.ok(obj.AP);assert.deepEqual(obj.C,stamp.color);assert.equal(obj.CA,.6);
  }},
  {id:'015',file:19,edit:(_,ctx)=>exchange(ctx),verify(a,b){
    const byName=new Map(notes(a).map(n=>[n.name,n]));
    assert.equal(byName.size,notes(a).length);
    assert.equal(byName.get('nd-anchor').id,notes(b)[0].id);
    assert.equal(byName.get('nd-reply').inReplyToRef,byName.get('nd-anchor').ref);
    assert.equal(byName.get('nd-anchor').subject,'Access & handoff');
  },async after(a,b,ctx){
    if(ctx.env.publish)return;
    const prior=await ctx.status();
    await ctx.apply(exchange(ctx));
    assert.deepEqual(await ctx.status(),prior);
  }},
  {id:'017',file:74,edit:cmd('setAnnotationFlags',{annotationId:'annot:11:0',flags:36}),
    verify(a,b) {
      assert.deepEqual(notes(a).slice(1),notes(b).slice(1));
      const {flags,flagNames,modifiedAt,reviewDate,...rest}=notes(a)[0];
      const {flags:original,flagNames:oldFlags,modifiedAt:oldDate,reviewDate:priorDate,...before}=notes(b)[0];
      assert.equal(original,4);assert.equal(flags,36);assert.deepEqual(rest,before);
    }},
  {id:'018',prepare:add(reply),edit:b=>cmd('setAnnotationState',{annotationId:notes(b).at(-1).id,stateModel:'Review',state:'Accepted'}),
    verify(a,b){
      const note=notes(a).at(-1);
      assert.equal(note.stateModel,'Review');assert.equal(note.state,'Accepted');
      assert.equal(note.title,'Reviewer A');assert.equal(note.inReplyToRef,parent(a).ref);
      assert.deepEqual(parent(a),parent(b));
    }},
  {id:'019',prepare:add(reply),edit:cmd('updateAnnotationReviewMetadata',{annotationId:root,subject:'Gate status'}),
    verify(a,b){
      assert.equal(parent(a).subject,'Gate status');
      assert.equal(parent(a).contents,parent(b).contents);
      assert.deepEqual(notes(a).slice(1),notes(b).slice(1));
    }},
  {id:'020',prepare:add(cmd('addCaretAnnotation',{x:131.38,y:582,width:12,height:10,symbol:'None',text:'dock',replacementQuads:quad})),
    edit:change('Caret',{text:'pier'}),verify(a,b){
      assert.equal(find(a,'Caret').contents,'pier');
      assert.equal(notes(a).filter(n=>n.subtype==='Caret').length,1);
      assert.deepEqual(find(a,'StrikeOut'),find(b,'StrikeOut'));
      assert.deepEqual(find(a,'StrikeOut').quadPoints,quad);
      assert.equal(find(a,'StrikeOut').inReplyToRef,find(a,'Caret').ref);
    }},
  {id:'021',...fileAttachment,prepare:ctx=>ctx.apply(attach(ctx)),edit:change('FileAttachment',{iconName:'PushPin'}),
    verify(a,b,ctx){
      assert.equal(a.attachment,sha(ctx.sample(asset)));
      assert.equal(b.attachment,a.attachment);assert.equal(b.icon,'Paperclip');assert.equal(a.icon,'PushPin');
    }},
  {id:'022',prepare:add(cmd('addFreeTextAnnotation',{x:310,y:580,width:160,height:48,text:'Check',calloutTarget:[136,595]})),
    edit:change('FreeText',{x:310,y:580,width:180,height:72}),verify(a,b){
      const n=find(a,'FreeText');
      assert.equal(n.contents,find(b,'FreeText').contents);
      assert.deepEqual(n.calloutBox,[310,580,490,652]);
      assert.deepEqual(n.callout,[136,595,296,616,310,616]);
    }},
  {id:'023',prepare:add(cmd('addInkAnnotation',{inkList:ink,width:2,color})),
    edit:change('Ink',{width:4}),async verify(a,b,{query}){
      const n=find(a,'Ink');
      assert.deepEqual(n.inkList,ink);assert.deepEqual(n.inkList,find(b,'Ink').inkList);
      assert.equal((await entry(query,n)).BS.entries.W,4);
    }},
  {id:'025',prepare:add(popup),edit:change('Popup',{open:true}),async verify(a,b,{query}){
    const note=find(a,'Popup');
    assert.equal((await entry(query,note)).Open,true);
    assert.equal(note.parentRef,parent(a).ref);assert.equal(note.ref,parent(a).popupRef);
    assert.equal(parent(a).contents,parent(b).contents);
  }},
  {id:'027',prepare:add(cmd('addShapeAnnotation',{shapeType:'Line',geometry:[60,100,200,100],width:2,color})),
    edit:b=>cmd('updateShapeAnnotation',{annotationId:find(b,'Line').id,lineEndings:['None','OpenArrow']}),
    async verify(a,b,{query}){
      const n=find(a,'Line'),obj=await entry(query,n);
      assert.deepEqual(n.lineEndings,['None','OpenArrow']);
      assert.deepEqual(n.linePoints,[60,100,200,100]);assert.equal(obj.BS.entries.W,2);
      assert.ok(n.rect[0]<=60 && n.rect[2]>=200 && n.rect[1]<100 && n.rect[3]>100);
      assert.deepEqual(obj.C,color);
    }},
  {id:'028',file:74,async prepare({apply}) {
    await apply(stamp);await apply({operation:'duplicatePage',pageNumber:1,position:2});
  },async capture(query) {
    const source=async page=>(await query('annotations',{page})).items.find(row=>row.annotation.subtype==='Stamp').annotation;
    return {firstAP:(await entry(query,await source(1))).AP,secondAP:(await entry(query,await source(2))).AP};
  },edit:change('Stamp',{stampName:'Draft',color}),async verify(a,b,{query}){
    const n=find(a,'Stamp'),obj=await entry(query,n);
    assert.equal(obj.Name.value,'Draft');assert.deepEqual(obj.C,color);
    assert.deepEqual(b.firstAP,b.secondAP);
    assert.notDeepEqual(a.firstAP,a.secondAP);
    assert.deepEqual(a.secondAP,b.secondAP);
    assert.deepEqual(a.pages[1].notes,b.pages[1].notes);
    assert.deepEqual(notes(a).filter(n=>n.subtype!=='Stamp'),notes(b).filter(n=>n.subtype!=='Stamp'));
  }},
  {id:'030',prepare:add(cmd('addTextMarkupAnnotation',{markupType:'Highlight',quadPoints:quad,opacity:.55})),
    edit:b=>cmd('updateTextMarkupAnnotation',{annotationId:find(b,'Highlight').id,color}),async verify(a,b,{query}){
      const n=find(a,'Highlight'),obj=await entry(query,n);
      assert.deepEqual(obj.C,color);assert.equal(obj.CA,.55);
      assert.deepEqual(n.quadPoints,quad);assert.deepEqual(find(b,'Highlight').quadPoints,n.quadPoints);
    }},
];
export const cases=checks.map(({id,verify,...spec})=>({id:'KM2-'+id,file:18,...spec,async verify(a,b,ctx){
  // Reparse assigns fresh content-node epochs to a newly duplicated page.
  // Compare its stream reference, operator order and every operand digest.
  const comparable=page=>!ctx.bytes || id!=='028' ? page : {...page,
    operations:page.operations.map(stream=>({...stream,ops:stream.ops.map(([node,...rest])=>
      [node.replace(/:(\d+):op:/u,':op:'),...rest])}))};
  assert.deepEqual(a.pages.map(p=>comparable(p).operations),b.pages.map(p=>comparable(p).operations));
  assert.deepEqual(a.pages.slice(1).map(comparable),b.pages.slice(1).map(comparable));
  await verify(a,b,ctx);
}}));
