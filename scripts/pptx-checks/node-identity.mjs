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
import { createHash } from 'node:crypto';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../document-check.mjs';
import { decks, session } from './support/deck.mjs';

const { read, output: folder, build } = decks('node-identity');
const { createPptxDocumentSession: open } = await session();
const { changedPptxPagesInPlace, retainPptxNodeIdentities } =
  await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/nodeIdentity.js');
const inputs = {
  P047: 'pptx-02-shapes-groups-and-layering.pptx',
  P046: 'pptx-01-operations-briefing.pptx',
  P070: 'pptx-23-picture-editing-and-shared-assets.pptx',
};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const report={build,guard:{},inputs:{},runs:[],identities:[]};
const empty=Object.freeze({slides:Object.freeze([]),shapes:Object.freeze({})});
const retired={slides:['258'],shapes:{256:['7','9'],258:['6']}};
const group={id:'3',children:[{id:'4'},{id:'5'}]};
const ole={id:'6',embeddedObject:{fallback:{id:'8'}}};
const first={id:'256',elements:[{id:'2'},group,ole]};
const last={id:'257',elements:[{id:'7'}]};
const snapshot=(slides,retiredIdentities)=>({presentation:{slides},retiredIdentities});
const tests={
  unchanged:[first,last],style:[{...first,elements:structuredClone(first.elements)},last],
  reorder:[last,first],remove:[first],insert:[first,last,{...last,id:'258'}],
  duplicateSlide:[first,{...last,id:'256'}],duplicateChild:[{...first,elements:[{id:'4'},group,ole]},last],
  changedChild:[{...first,elements:[{id:'2'},{...group,children:[{id:'9'},{id:'5'}]},ole]},last],
  changedFallback:[{...first,elements:[{id:'2'},group,{id:'6',embeddedObject:{fallback:{id:'11'}}}]},last],
  crossLayer:[{...first,elements:[group.children[0],{id:'3',children:[{id:'2'},{id:'5'}]},ole]},last],
  crossPage:[{...first,elements:[group,ole]},{...last,elements:[{id:'2'},{id:'7'}]}],
};
for(const [name,slides]of Object.entries(tests)){
  for(const old of [empty,retired])for(const current of [empty,retired]){
    const left=snapshot([first,last],old),right=snapshot(slides,current);
    const before=JSON.stringify([left,right]);
    const actual=retainPptxNodeIdentities(left,right);
    const previous=old===retired || current===retired;
    const removed = {
      duplicateSlide:['2','3','4','5','6','8'], duplicateChild:['2'], changedChild:['4'],
      changedFallback:['8'], crossPage:['2'],
    }[name] ?? [];
    const slideIds = previous && name!=='insert' ? ['258'] : [];
    if (name==='remove' || name==='duplicateSlide') slideIds.unshift('257');
    const prior = !previous ? [] : name==='duplicateSlide' ? ['9'] : name==='changedChild' ? ['7'] : ['7','9'];
    const shapeIds = [...prior,...removed].sort((a,b) => Number(a)-Number(b));
    const shapes = shapeIds.length ? {256:shapeIds} : {};
    if (name==='insert' && previous) shapes[258]=['6'];
    const expected = { slides:slideIds, shapes };
    assert.deepEqual(actual.retiredIdentities,expected,name);
    assert.equal(actual===right,JSON.stringify(expected)===JSON.stringify(current),name+' identity');
    report.identities.push({name,expected,reused:actual===right});
    assert.equal(JSON.stringify([left,right]),before);
    assert.equal(changedPptxPagesInPlace(left,right,true)!==undefined,['unchanged','style'].includes(name));
    report.guard[name]=(report.guard[name]??0)+1;
  }
}
const duplicate=snapshot([first,{id:'257',elements:[{id:'2'},{id:'2'}]}],empty);
assert.equal(changedPptxPagesInPlace(duplicate,structuredClone(duplicate),true),undefined);
const colliding=snapshot([first,first],empty);
assert.equal(changedPptxPagesInPlace(colliding,colliding),undefined);
report.guard.preexistingDuplicates=2;

const receipt=({changed,changedNodeIds,changedParts,affectedSlideIds,resourceChanges})=>({
  changed,changedNodeIds,changedParts,affectedSlideIds,resourceChanges,
});
function view(d){
  const walk=nodes=>nodes.map(x=>[x.id,x.type,x.bounds,x.resourceId,x.children&&walk(x.children)]);
  return d.ast().presentation.slides.map(s=>[s.id,s.hidden,walk(s.elements)]);
}
function scenario(key,bytes){
  const d=open(key+'.pptx',bytes);
  const rows=[];
  const apply=command=>{
    const original=d.ast();
    const dry=receipt(d.preflight(command));
    assert.strictEqual(d.ast(),original);
    const live=receipt(d.apply(command));
    assert.deepEqual(live,dry);
    const applied=d.ast();
    assert.notStrictEqual(applied,original);
    assert(d.undo());assert.strictEqual(d.ast(),original);
    assert(d.redo());assert.strictEqual(d.ast(),applied);
    rows.push({command:command.kind,...live,retired:applied.retiredIdentities});
  };
  try{
    const slides=()=>d.ast().presentation.slides;
    const slideId=slides()[0].id;
    apply({kind:'presentation.setSlideHidden',slideId,hidden:!slides()[0].hidden});
    if(key==='P047'){
      const s=slides()[2];
      const bounds=s.elements.find(e=>e.id==='8').bounds;
      apply({kind:'presentation.setShapeTransform',slideId:s.id,shapeId:'8',bounds:{...bounds,x:12700}});
      apply({kind:'presentation.moveSlide',slideId,position:1});
    }
    if(key==='P046'){
      const duplicate={kind:'presentation.duplicateShape',slideId,shapeId:'2'};
      const sourceIds=()=>slides()[0].elements.map(e=>e.id);
      const ids=sourceIds();
      apply(duplicate);
      const firstNew=sourceIds().find(id=>!ids.includes(id));assert(firstNew);
      assert(d.undo());
      apply(duplicate);
      const secondNew=sourceIds().find(id=>!ids.includes(id));assert(secondNew);assert.notEqual(secondNew,firstNew);
      assert.throws(()=>d.preflight({kind:'presentation.deleteShape',slideId,shapeId:firstNew}));
      apply({kind:'presentation.deleteShape',slideId,shapeId:secondNew});
      assert.deepEqual(sourceIds(),ids);
      for(const id of [firstNew,secondNew])assert(d.ast().retiredIdentities.shapes[slideId].includes(id));
    }
    if(key==='P070'){
      const image=d.readPreviewResource('ppt/media/image5.png');
      apply({kind:'presentation.replaceImage',slideId,shapeId:'5',mimeType:'image/png',
        dataBase64:Buffer.from(image.bytes).toString('base64')});
      assert(rows.at(-1).resourceChanges.added.length);
    }
    const output=d.save(),fresh=open(key+'.pptx',output);
    try{
      assert.deepEqual(view(fresh),view(d));
      writeFileSync(join(folder,key+'.pptx'),output);
      return {key,rows,view:sha(JSON.stringify(view(fresh)))};
    }finally{fresh.close()}
  }finally{d.close()}
}
for(const [key,file] of Object.entries(inputs)){
  const data=read(file);
  report.inputs[key]=sha(data);
  report.runs.push(scenario(key,data));
}
writeFileSync(join(folder,'identity.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.guard,report.runs.map(r=>[r.key,r.rows.length]));
