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
import {commands} from './support/commands.mjs';

const cmd=(operation,data)=>({operation,pageNumber:1,...data});
const notes=snapshot=>snapshot.pages[0].notes;
const match=(snapshot,subtype)=>notes(snapshot).find(n=>n.subtype===subtype);
const mark=cmd('addRedactAnnotation',{x:53,y:575,width:182,height:18,text:'Pending',color:[1,0,0]});
const strokes=[[32,96,50,140,66,90],[100,112,155,160,184,90]];
const reply=(parentAnnotationId,text)=>cmd('addReplyAnnotation',{parentAnnotationId,text,replyType:'R',
  authorName:'Team',x:180,y:588,width:20,height:20});
const root='annot:12:0',annotationId=root;
const first=({apply})=>apply(reply(root,'Please check'));
const gateQuad=[114.028,600.6,137.38,600.6,114.028,588,137.38,588];
const primary=s=>notes(s).find(n=>n.id===root);
function identicalBody(a,b) {
  assert.deepEqual(a.pages.map(p=>p.words),b.pages.map(p=>p.words));
  assert.deepEqual(a.pages.map(p=>p.operations),b.pages.map(p=>p.operations));
}
function pending(a,b) {
  assert.ok(a.pages[0].words.includes('HARBOR PRIVATE ALPHA'));
  assert.deepEqual(match(a,'Redact').rect,[53,575,235,593]);
  identicalBody(a,b);
}

const cases=[
  {id:'001',edit:cmd('addCaretAnnotation',{x:131.38,y:582,width:12,height:10,symbol:'None',
    text:'dock',replacementQuads:gateQuad}),
   verify(a,b) {
     identicalBody(a,b);
     const caret=match(a,'Caret'),strike=match(a,'StrikeOut');
     assert.equal(caret.intent,'Replace');
     assert.equal(caret.contents,'dock');
     assert.equal(strike.inReplyToRef,caret.ref);
     assert.equal(strike.replyType,'Group');
     assert.deepEqual(strike.quadPoints,gateQuad);
   }},
  {id:'003',edit:cmd('addFreeTextAnnotation',{x:310,y:580,width:160,height:48,text:'Confirm the gate',calloutTarget:[136,595]}),
   async verify(a,b,{query}) {
     const text=match(a,'FreeText');
     assert.deepEqual(a.pages[0].operations,b.pages[0].operations);
     assert.deepEqual(a.pages[0].words.filter(word=>word!==text.contents),b.pages[0].words);
     assert.equal(text.contents,'Confirm the gate');
     assert.deepEqual(text.callout,[136,595,296,604,310,604]);
     assert.deepEqual(text.calloutBox,[310,580,470,628]);
     const [objectNumber,generationNumber]=text.ref.split(':').map(Number);
     const item=await query('object',{objectNumber,generationNumber});
     assert.equal(item.value.entries.LE.value,'OpenArrow');
   }},
  {id:'004',edit:cmd('addInkAnnotation',{inkList:strokes,width:3,color:[.4,.6,.5]}),
   verify(a,b) {
     identicalBody(a,b);
     assert.deepEqual(match(a,'Ink').inkList,strokes);
   }},
  {id:'005',file:50,edit:cmd('addLinkAnnotation',{x:26,y:140,width:87,height:19,target:{kind:'page',pageNumber:2}}),
   verify(a,b) {
     identicalBody(a,b);
     const link=notes(a).find(n=>!notes(b).some(old=>old.ref===n.ref));
     assert.equal(link.subtype,'Link');
     assert.deepEqual(link.rect,[26,140,113,159]);
     assert.ok(!link.action || link.action.type==='GoTo');
     assert.equal(link.destination.pageRef,a.pages[1].pageId.replace('pdf:page:',''));
     assert.deepEqual(notes(a).find(n=>n.ref===notes(b)[0].ref),notes(b)[0]);
   }},
  {id:'007',file:25,edit:mark,verify:pending},
  {id:'008',prepare:first,edit:b=>reply(notes(b).find(n=>n.contents==='Please check').id,'Second reply'),
   verify(a,b) {
     identicalBody(a,b);
     const one=notes(a).find(n=>n.contents==='Please check'),two=notes(a).find(n=>n.contents==='Second reply');
     assert.equal(notes(a).length,4);
     assert.equal(notes(a).filter(n=>n.contents==='Check gate clearance').length,1);
     assert.equal(one.inReplyToRef,primary(a).ref);
     assert.equal(two.inReplyToRef,one.ref);
   }},
  {id:'011',edit:cmd('addTextAnnotation',{x:200,y:100,width:22,height:20,text:'Review in person',authorName:'Local tester'}),
   verify(a,b) {
     identicalBody(a,b);
     const item=notes(a).find(n=>n.contents==='Review in person');
     assert.deepEqual(item.rect,[200,100,222,120]);assert.equal(item.title,'Local tester');
   }},
  {id:'012',async edit(b,{query}) {
     const lines=(await query('text',{page:1,glyphDetails:true})).items;
     const pairs=[[3,17,26],[4,0,15]];
     const parts=pairs.map(([row,start,end])=>lines[row].text.slice(start,end));
     assert.deepEqual(parts,['und label','Record the gate']);
     const quadPoints=pairs.flatMap(([row,start,end])=>{
       const {x,y,advances}=lines[row];
       const edge=n=>x+advances.slice(0,n).reduce((sum,g)=>sum+g[2],0);
       return [edge(start),y+9.6,edge(end),y+9.6,edge(start),y-3,edge(end),y-3].map(v=>Number(v.toFixed(3)));
     });
     return cmd('addTextMarkupAnnotation',{markupType:'Highlight',text:parts.join(' '),quadPoints});
   },
   async verify(a,b,{query}) {
     identicalBody(a,b);
     const {quadPoints}=match(a,'Highlight');
     assert.equal(quadPoints.length,16);
     const lines=(await query('text',{page:1,glyphDetails:true})).items;
     for(const [i,row] of [3,4].entries()) {
       const [left,top,right,,x,bottom,r]=quadPoints.slice(i*8);
       assert.equal(left,x);assert.equal(right,r);
       let start=lines[row].x,covered='';
       for(const [glyph,,width] of lines[row].advances){
         if(start+width/2>=left && start+width/2<=right)covered+=glyph;
         start+=width;
       }
       assert.ok(bottom<lines[row].y && top>lines[row].y);
       assert.equal(covered,['und label','Record the gate'][i]);
     }
   }},
  {id:'013',prepare:first,
   reject:()=>[[cmd('deleteAnnotation',{annotationId}),/references|引用/u]],
   edit:b=>({operation:'batch',edits:notes(b).filter(n=>n.id===root||n.inReplyToRef===primary(b).ref).reverse()
      .map(n=>cmd('deleteAnnotation',{annotationId:n.id}))}),
   verify(a,b) {
     identicalBody(a,b);
     assert.deepEqual(notes(a),[match(b,'Square')]);
   }},
  {id:'014',file:74,edit:cmd('flattenAnnotations',{annotationIds:['annot:19:0']}),
   verify(a,b) {
     assert.deepEqual(notes(a),notes(b).filter(n=>n.id!=='annot:19:0'));
     const uses=p=>p.pages[0].operations.flatMap(s=>s.ops).filter(op=>op[1]==='Do');
     assert.equal(uses(a).length,uses(b).length+1);
   },
   async after(a,b,{apply,query}) {
     await apply(cmd('updateTextAnnotation',{annotationId:'annot:11:0',text:'Still editable'}));
     assert.equal((await query('annotations',{page:1})).items[0].annotation.contents,'Still editable');
   }},
  {id:'016',prepare:({apply})=>apply(cmd('addPopupAnnotation',{parentAnnotationId:root,x:305,y:370,width:134,height:66,open:false})),
   edit:cmd('moveAnnotation',{annotationId,x:135,y:160}),
   verify(a,b) {
     identicalBody(a,b);
     const note=primary(a),popup=match(a,'Popup');
     assert.deepEqual(note.rect,[135,160,159,184]);
     assert.equal(popup.parentRef,note.ref);assert.equal(note.popupRef,popup.ref);
     assert.equal(match(b,'Popup').ref,popup.ref);
   }},
  {id:'024',file:50,edit:cmd('updateLinkAnnotation',{annotationId:'annot:11:0',target:{kind:'page',pageNumber:3}}),
   verify(a,b) {
     identicalBody(a,b);
     const link=match(a,'Link'),old=match(b,'Link');
     assert.deepEqual(link.rect,old.rect);assert.deepEqual(link.border,old.border);
     assert.equal(link.id,old.id);assert.ok(!link.action||link.action.type==='GoTo');
     assert.equal(link.destination.pageRef,a.pages[2].pageId.replace('pdf:page:',''));
   }},
  {id:'026',file:25,prepare:({apply})=>apply(mark),
   edit:b=>cmd('updateRedactAnnotation',{annotationId:match(b,'Redact').id,text:'Review only',color:[.2,.5,1]}),
   verify(a,b) {
     pending(a,b);
     assert.equal(match(a,'Redact').contents,'Review only');
     assert.deepEqual(match(a,'Redact').color,[.2,.5,1]);
     assert.equal(notes(a).length,notes(b).length);
   }},
  {id:'029',prepare:first,edit:cmd('updateTextAnnotation',{annotationId,text:'Check apron clearance'}),
   verify(a,b) {
     identicalBody(a,b);
     assert.equal(primary(a).contents,'Check apron clearance');
     assert.deepEqual(notes(a).filter(n=>n.id!==root),notes(b).filter(n=>n.id!==root));
     assert.ok(notes(a).some(n=>n.inReplyToRef===primary(a).ref&&n.contents==='Please check'));
   }},
];

commands('Annotation edits with live and stale handles',cases.map(c=>({file:18,...c,id:'KM2-'+c.id})));
