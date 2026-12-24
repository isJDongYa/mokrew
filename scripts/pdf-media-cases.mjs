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
import { sha as digest } from './pdf-edit-cycle.mjs';

const movie='clip-70-harbor.mp4';
const measurement='arlington-authored-model-details/pdf20-model-sections-measurements-and-geo.pdf';
const models=async(_,ctx)=>{
  const {annotationIndex:objects,catalogResources:{requirements}}=await ctx.view();
  const streams=[];
  for(const note of objects){
    const playback=note.specialized?.renditions?.[0].rendition?.asset?.playback;
    if(playback)streams.push(digest(await ctx.resource(playback.resourceId)));
  }
  return {objects,requirements,streams};
};
const model=(s,index=0)=>s.objects[index].specialized;
const target=(s,index=0)=>({pageNumber:s.objects[index].pageNumber,annotationId:s.objects[index].id});
const reference=s=>model(s,3).controls.view.measurements[0];
const plates=async(_,ctx)=>{
  const plate=async(page,colorant)=>{
    const {image,screens}=await ctx.preview({view:'process-screen-proof',page,colorant});
    const data=Buffer.from(image,'base64');
    assert.ok(data.length>100);
    return {screens,hash:digest(data)};
  };
  return {cyan:await plate(1,'Cyan'),black:await plate(1,'Black'),second:await plate(2,'Cyan')};
};
const unchanged=(a,b,i=0)=>{
  assert.deepEqual(a.objects.filter((_,j)=>j!==i),b.objects.filter((_,j)=>j!==i));
  assert.deepEqual(a.pages.map(p=>p.operations),b.pages.map(p=>p.operations));
};
export const cases=[
  {id:'KM4-017',file:70,capture:models,
    edit:(_,ctx)=>({operation:'addEmbeddedMedia',pageNumber:1,mediaKind:'video',filename:movie,mimeType:'video/mp4',
      x:30,y:230,width:160,height:90,dataBase64:ctx.sample(movie).toString('base64')}),
    verify(a,b,ctx){
      assert.deepEqual(b.objects,[]);
      assert.deepEqual(a.streams,[digest(ctx.sample(movie))]);
      assert.equal(a.objects[0].subtype,'Screen');
    }},
  {id:'KM4-018',file:'arlington-classic-3d-inspection/pdf20-classic-u3d-inspection-node.pdf',capture:models,
    edit:s=>({operation:'setClassic3dNodeVisibility',...target(s),nodeName:'GaugePyramid',visible:false}),
    verify(a,b){
      unchanged(a,b);
      const old=model(b).initial.nodes[0];
      assert.equal(old.visible,true);
      assert.deepEqual(model(a).initial.nodes,[{...old,visible:false}]);
      assert.deepEqual(model(a).asset,model(b).asset);
    }},
  {id:'KM4-019',file:81,capture:models,
    edit:s=>({operation:'setClassic3dPlacement',...target(s,2),style:'Windowed'}),
    verify(a,b){
      unchanged(a,b,2);
      assert.equal(model(b,2).controls.style,'Embedded');
      assert.equal(model(a,2).controls.style,'Windowed');
      assert.deepEqual(model(a,2).asset,model(b,2).asset);
      assert.deepEqual(a.objects[2].rect,b.objects[2].rect);
    }},
  {id:'KM4-020',file:'arlington-classic-3d-animation/pdf17-classic-u3d-linear-animation.pdf',capture:models,
    edit:s=>({operation:'setModelAnimationSpeed',...target(s),speed:4}),
    verify(a,b){
      unchanged(a,b);
      assert.equal(model(b).controls.animation.speed,2);
      assert.deepEqual(model(a).controls.animation,{...model(b).controls.animation,speed:4});
      assert.deepEqual(model(a).asset,model(b).asset);
    }},
  {id:'KM4-021',file:measurement,capture:models,
    edit:s=>({operation:'setModelMeasurementCaption',...target(s,3),measurementRef:reference(s).objectRef,suffix:'revised'}),
    verify(a,b){
      // Four annotations project the same measurement through their list of views.
      const prior=reference(b);
      assert.equal(prior.suffix,'bay');
      const expected=JSON.parse(JSON.stringify(b.objects,(key,value)=>
        value?.objectRef===prior.objectRef&&value.type===prior.type?{...value,suffix:'revised'}:value));
      assert.deepEqual(a.objects,expected);
      assert.deepEqual(reference(a),{...prior,suffix:'revised'});
      assert.deepEqual(a.pages.map(p=>p.operations),b.pages.map(p=>p.operations));
    }},
  {id:'KM4-022',file:81,capture:models,
    edit:s=>({operation:'setRichMediaInitialView',...target(s),viewRef:model(s).views[1].ref}),
    verify(a,b){
      unchanged(a,b);
      assert.equal(model(a).controls.view.ref,model(b).views[1].ref);
      assert.notEqual(model(a).controls.view.ref,model(b).controls.view.ref);
      assert.deepEqual(model(a).assets,model(b).assets);
    }},
  {id:'KM4-024',file:'arlington-process-screen-state/pdf12-black-generation-undercolor-removal.pdf',capture:plates,
    edit:{operation:'setLegacyProcessCurve',pageNumber:1,resource:'Plate',curve:'blackGeneration',endpoints:[0,0]},
    verify(a,b){
      assert.notEqual(a.black.hash,b.black.hash);
      assert.deepEqual(a.cyan,b.cyan);
      assert.deepEqual(a.second,b.second);
    }},
  {id:'KM4-027',file:'arlington-process-screen-state/pdf20-halftone-origin-frozen-ctm.pdf',capture:plates,
    edit:{operation:'setProcessScreenOrigin',pageNumber:1,resource:'Phase',origin:[-1,0]},
    verify(a,b){
      assert.notEqual(a.cyan.hash,b.cyan.hash);
      assert.deepEqual(a.cyan.screens,b.cyan.screens);
      assert.deepEqual(a.second,b.second);
      assert.equal(a.cyan.hash,a.second.hash);
    }},
  {id:'KM4-028',file:measurement,capture:models,
    edit:{operation:'setRequirementPenalty',index:0,penalty:65},
    verify(a,b){
      unchanged(a,b,-1);
      assert.equal(b.requirements[0].penalty,75);
      assert.deepEqual(a.requirements,[{...b.requirements[0],penalty:65}]);
    }},
  {id:'KM4-030',file:'arlington-process-screen-proof/pdf15-type5-process-screen-proof.pdf',capture:plates,
    edit:{operation:'useDefaultProcessScreen',pageNumber:1,resource:'PressScreen',colorant:'Cyan'},
    verify(a,b){
      assert.notEqual(a.cyan.hash,b.cyan.hash);
      assert.deepEqual(a.black,b.black);
      assert.deepEqual(a.second,b.second);
      assert.deepEqual(a.cyan,a.second);
      assert.equal(a.cyan.screens[0].named,false);
      assert.equal(a.cyan.screens[0].frequency,21);
    }},
];
