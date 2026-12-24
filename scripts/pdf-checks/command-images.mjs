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
import { canvas } from './support/raster.mjs';
const { createCanvas } = canvas;
import {commands} from './support/commands.mjs';

const raster=createCanvas(48,24);
const pen=raster.getContext('2d');
pen.fillStyle='rgba(28,150,48,0.5)';
pen.fillRect(0,0,24,24);
pen.fillStyle='rgb(180,17,28)';
pen.fillRect(24,0,24,24);
const image={mimeType:'image/png',dataBase64:raster.toBuffer('image/png').toString('base64')};
const rows=async query=>(await query('objects',{limit:100})).items;
const capture=async query=>({objects:(await rows(query)).map(({page,type,item,rect})=>({
  page,type,rect,transform:item.transform,editable:item.editablePlacement,name:item.name,
  mask:item.softMask,clip:item.clip,definition:item.definition,width:item.width,height:item.height
}))});
const images=s=>s.objects.filter(o=>o.type==='image');
const occurrence=(operation,index,options)=>async(_,ctx)=>{
  const {page,item}=(await rows(ctx.query)).filter(o=>o.type==='image')[index];
  return {operation,pageNumber:page,imageName:item.name,target:item.editTarget,...options};
};
async function definition(_,ctx) {
  const q=await ctx.query('objects',{limit:100}),uses=q.items.filter(o=>o.type==='image');
  return {operation:'replaceImageDefinition',documentId:q.documentId,revision:q.revision,
    ...uses[0].item.definition,expectedInstances:uses.map(row=>row.item.instanceKey),...image};
}
function verifyRaster(v,ast) {
  assert.deepEqual([v.width,v.height],[48,24]);
  assert.ok(v.mask);
  if(!ast)return;
  const object=ast.model.objects.get(v.definition.objectNumber+' '+v.definition.generationNumber).value;
  assert.ok(object.dict.entries.SMask);
}
const cases=[
  {id:'001',file:'A',edit:{operation:'addImage',pageNumber:1,x:31,y:46,width:124,...image},verify(a,b,{ast}){
    const [old,pic]=images(a);
    assert.deepEqual(old,images(b)[0]);
    assert.deepEqual(pic.transform,[124,0,0,62,31,46]);
    verifyRaster(pic,ast);
  }},
  {id:'003',file:57,edit:occurrence('deleteImage',1),verify(a,b){
    const [one,two,three]=images(b);
    assert.notDeepEqual(one.rect,two.rect);
    assert.deepEqual(images(a),[one,three]);
    assert.deepEqual(one.definition,three.definition);
  }},
  {id:'004',file:'A',async edit(_,ctx){
    const {page,item}=(await rows(ctx.query)).find(o=>o.type==='image');
    return {operation:'replaceImage',pageNumber:page,imageName:item.name,resourceId:item.resourceId,...image};
  },verify(a,b,{ast}){
    const [pic]=images(a),[old]=images(b);
    assert.notEqual(pic.width,old.width);
    assert.deepEqual(pic.transform,old.transform);
    assert.deepEqual(pic.clip,old.clip);
    assert.deepEqual(a.pages[0].operations,b.pages[0].operations);
    verifyRaster(pic,ast);
  }},
  {id:'005',file:57,edit:definition,async reject(_,ctx) {
    const e=await definition(_,ctx);
    return [[{...e,expectedInstances:e.expectedInstances.slice(1)},/实例|引用|覆盖|occurrence|instance/iu]];
  },verify(a,b,{ast}){
    const all=images(a);
    assert.equal(all.length,3);
    assert.equal(new Set(all.map(i=>i.definition.objectNumber)).size,1);
    for(const [i,pic] of all.entries()){
      assert.deepEqual(pic.transform,images(b)[i].transform);
      assert.notEqual(pic.width,images(b)[i].width);
      verifyRaster(pic,ast);
    }
  }},
  {id:'006',file:57,edit:occurrence('replaceImageOccurrence',1,image),verify(a,b,{ast}){
    const [one,two,three]=images(a),prior=images(b);
    assert.deepEqual(one,prior[0]);
    assert.deepEqual(three,prior[2]);
    assert.notDeepEqual(two.definition,one.definition);
    assert.deepEqual(two.transform,prior[1].transform);
    verifyRaster(two,ast);
  }},
  {id:'009',file:'A',edit:occurrence('setImagePlacement',0,{x:43,y:167,width:230,height:60,rotation:30}),verify(a,b){
    const [v]=images(a),[u]=images(b);
    const [aa,ab,ac,ad,ax,ay]=v.transform;
    const angle=Math.atan2(ab,aa)*180/Math.PI;
    assert.ok(Math.abs(Math.abs(angle)-30)<.001);
    assert.ok(Math.hypot(aa/2+ac/2+ax-158,ab/2+ad/2+ay-197)<.001);
    assert.ok(Math.abs(Math.hypot(aa,ab)-230)<.001 && Math.abs(Math.hypot(ac,ad)-60)<.001);
    assert.deepEqual(v.definition,u.definition);
  }},
  {id:'011',file:86,async edit(_,ctx){
    const members=(await rows(ctx.query)).slice(0,2).map(({type,item})=>({type,target:item.editTarget??item.source}));
    return {operation:'transformPageObjects',pageNumber:1,members,pageTransform:[0,1,-1,0,400,0]};
  },verify(a,b){
    for(const i of [0,1]) {
      const [x0,y0,x1,y1]=b.objects[i].rect;
      assert.deepEqual(a.objects[i].rect,[400-y1,x0,400-y0,x1]);
    }
    assert.deepEqual(a.objects.slice(2),b.objects.slice(2));
  }}
];

commands('Image placements, definitions, masks and joint transforms',cases.map(c=>({capture,...c,id:'KM3-'+c.id})));
