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
import {parse,read,sample} from './support/runtime.mjs';

const outline=async query=>({outline:(await query('outline')).items});
const list=s=>s.pages.map(p=>p.pageId);
const original=(s,b,order)=>assert.deepEqual(list(s),order.map(n=>list(b)[n-1]));
const pageRef=s=>s.pageId.replace('pdf:page:','');
const bookmark=s=>s.outline.find(b=>b.title==='Calibration bookmark');
const links=s=>s.pages.flatMap(p=>p.notes.filter(n=>n.subtype==='Link'));
const destination=(s,index)=>{
  const target=s.pages[index-1];
  const item=bookmark(s);
  assert.equal(item.pageId,target.pageId);
  assert.equal(item.pageNumber,index);
  const [link]=links(s);
  assert.equal(link.destination.pageRef,pageRef(target));
  assert.equal(link.destination.pageNumber,index);
};
const redirect=[
  {operation:'updateOutlineItem',outlineId:'outline:20:0',pageNumber:5},
  {operation:'updateLinkAnnotation',pageNumber:2,annotationId:'annot:22:0',target:{kind:'page',pageNumber:5}},
];
const batch=(...edits)=>({operation:'batch',edits});
const blocked=operation=>()=>[
  [operation,/Calibration bookmark.*22:0/u],
  [batch(redirect[0],operation),/22:0/u],
  [batch(redirect[1],operation),/Calibration bookmark/u]
];
const keep={operation:'keepPages',pageNumbers:[2,5]};
const remove={operation:'deletePage',pageNumber:4};
const ordered=(a,b)=>assert.deepEqual(a.pages.map(p=>p.words),b.pages.map(p=>p.words));
const add=(title,pageNumber,parentOutlineId,position)=>({operation:'addOutlineItem',title,pageNumber,parentOutlineId,position});
const collect=async query=>({first:(await query('text',{page:1})).items.map(({userRect,transform})=>({userRect,transform}))});
const transform=([a,b,c,d,e,f],[x,y])=>[a*x+c*y+e,b*x+d*y+f];
const source='pdf-84-shared-form-instance-resources.pdf';
const donor=read(parse(sample(source)),{scope:'objects',page:1}).items.filter(t=>t.type==='form');
const cases=[
  {id:'013',edit:{operation:'insertBlankPage',position:2,width:480,height:520},
   verify(a,b) {
     assert.equal(a.pages.length,7);
     assert.deepEqual(a.pages[1].words,[]);
     assert.deepEqual([a.pages[1].width,a.pages[1].height],[480,520]);
     assert.deepEqual(list(a).filter((_,i)=>i!==1),list(b));destination(a,5);
   }},
  {id:'014',edit:{operation:'importPages',dataBase64:sample(source).toString('base64'),pageNumbers:[1]},
   async verify(a,b,{query}) {
     assert.equal(a.pages.length,7);
     // Imported pages cause the writer to materialize inherited page boxes.
     const effective=({boxes,...page})=>({...page,boxes:Object.fromEntries(Object.entries(boxes)
       .map(([name,box])=>[name,box.rect]))});
     assert.deepEqual(a.pages.slice(0,6).map(effective),b.pages.map(effective));destination(a,4);
     const objects=(await query('objects',{page:7})).items.filter(t=>t.type==='form');
     assert.equal(objects.length,4);
     const shape=t=>[t.item.points,t.item.matrix,t.item.fill];
     assert.deepEqual(objects.map(shape),donor.map(shape));
     const ids=objects.map(t=>t.item.source.formObjectNumber);
     assert.equal(new Set(ids).size,new Set(donor.map(t=>t.item.source.formObjectNumber)).size);
     for(const objectNumber of new Set(ids)) {
       assert.notEqual(objectNumber,6);
       const form=await query('object',{objectNumber,generationNumber:0});
       assert.equal(form.value.kind,'stream');
     }
   }},
  {id:'015',reject:blocked(keep),edit:batch(...redirect,keep),
   verify(a,b) {
     original(a,b,[2,5]);destination(a,2);
     assert.deepEqual(a.pages.map(p=>p.label),['ii','CAL-9']);
     assert.deepEqual(a.pages.map(p=>p.words),[b.pages[1].words,b.pages[4].words]);
   }},
  {id:'016',edit:{operation:'movePage',pageNumber:6,position:1},
   verify(a,b) {
     original(a,b,[6,1,2,3,4,5]);destination(a,5);
     assert.deepEqual(a.pages.map(p=>p.label),['CAL-10','i','ii','DIVIDER','CAL-8','CAL-9']);
   }},
  {id:'017',reject:blocked(remove),edit:batch(...redirect,remove),
   verify(a,b) {
     original(a,b,[1,2,3,5,6]);destination(a,4);
     assert.equal(a.pages[3].words[0],'Log sheet');
   },
   async after(a,b,{apply,status,query}) {
     await apply(batch({operation:'deleteAnnotation',pageNumber:2,annotationId:'annot:22:0'},
       {operation:'deleteOutlineItem',outlineId:'outline:20:0'},{operation:'keepPages',pageNumbers:[1]}));
     const one=await status();
     await assert.rejects(apply({operation:'deletePage',pageNumber:1}),/one page|保留/u);
     assert.deepEqual(await status(),one);
     assert.equal((await query('overview')).pageCount,1);
   }},
  {id:'018',file:53,edit:{operation:'duplicatePage',pageNumber:1,position:3},
   async capture(query) {
     const pages=(await query('overview')).pages;
     const keys=[];
     for(const {pageId} of pages) {
       const [, ,o,g]=pageId.split(':');
       const item=await query('object',{objectNumber:Number(o),generationNumber:Number(g)});
       keys.push(item.value.entries.StructParents);
     }
     return {keys};
   },
   verify(a,b) {
     assert.deepEqual(a.keys,[2,6,7]);
     assert.deepEqual(a.pages[0].words,b.pages[0].words);
     assert.deepEqual(a.pages[2].words,b.pages[0].words);
     assert.notEqual(a.pages[2].pageId,a.pages[0].pageId);
   },
   async followup({query}) {
     const target=(await query('text',{page:3})).items[0].editTarget;
     return {operation:'replaceText',pageNumber:3,target,text:'Dock inventory'};
   },
   verifyFollowup(snapshot) {
     assert.equal(snapshot.pages[0].words[0],'Pier inventory');
     assert.equal(snapshot.pages[2].words[0],'Dock inventory');
     assert.deepEqual(snapshot.keys,[2,6,7]);
   }},
  {id:'019',file:2,capture:collect,edit:{operation:'transformPageContent',pageNumber:1,scale:.75,dx:20,dy:16},
   verify(a,b) {
     ordered(a,b);
     assert.deepEqual(a.pages[0].boxes,b.pages[0].boxes);
     assert.deepEqual(a.pages.slice(1),b.pages.slice(1));
     const expected=b.first.map(t=>t.userRect.map((n,i)=>n*.75+(i%2===0?20:16)));
     assert.equal(a.first.length,b.first.length);
     a.first.forEach((row,n)=>row.userRect.forEach((v,i)=>assert.ok(Math.abs(v-expected[n][i])<.001)));
   }},
  {id:'020',file:2,capture:collect,edit:{operation:'setPageGeometry',pageNumber:1,cropBox:[25,25,565,760],rotation:90},
   verify(a,b) {
     ordered(a,b);
     assert.deepEqual(a.pages[0].operations,b.pages[0].operations);
     assert.equal(a.pages[0].rotation,90);
     assert.deepEqual(a.pages[0].boxes.CropBox.rect,[25,25,565,760]);
     const {userToPage,pageToUser}=a.pages[0].coordinates;
     for (const [index,row] of a.first.entries()) {
       assert.deepEqual(row.userRect,b.first[index].userRect);
       const xy=row.transform.slice(4);
       const from=b.first[index].transform.slice(4);
       assert.deepEqual(transform(userToPage,from),xy);
       assert.deepEqual(transform(pageToUser,xy),from);
     }
   }},
  {id:'029',file:50,
   async prepare({apply,query}) {
     await apply(add('Route',1,null));
     const root=(await query('outline')).items[0].id;
     await apply(add('First',1,root));await apply(add('Last',3,root));
   },
   edit:b=>add('Middle',2,b.outline[0].id,2),
   async verify(a,b,{query}) {
     const [parent]=a.outline;
     assert.equal(parent.title,'Route');
     assert.equal(Math.abs(parent.count),3);
     assert.deepEqual(parent.items.map(x=>[x.title,x.pageNumber]),[['First',1],['Middle',2],['Last',3]]);
     const ref=item=>Number(item.ref.split(':')[0]);
     for(const [n,item] of parent.items.entries()) {
       const dict=(await query('object',{objectNumber:ref(item),generationNumber:0})).value.entries;
       assert.equal(dict.Parent.objectNumber,ref(parent));
       assert.equal(dict.Prev?.objectNumber,n===0?undefined:ref(parent.items[n-1]));
       assert.equal(dict.Next?.objectNumber,n===2?undefined:ref(parent.items[n+1]));
     }
   }},
];

commands('Page tree and destination edits',cases.map(c=>({file:9,capture:outline,...c,id:'KM1-'+c.id})));
