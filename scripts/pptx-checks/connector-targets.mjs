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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../document-check.mjs';
import { decks, session } from './support/deck.mjs';

const { read, output, build } = decks('connector-targets');
const { createPptxDocumentSession: open } = await session();
const { editPptxConnectorAnchors, isPptxConnectorAnchorEdit } =
  await installed('growth.document.pptx/dist/engine/pptxRuntime/editor/connectorAnchors.js');
const { freezePptxSnapshot } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/immutable.js');
const report = { build, checked:0, hits:0, guards:[] };
const fixture = name => open(name, read(name));
const slideId='256';
const shape=(id,fields={})=>({id,type:'shape',bounds:{x:15,y:-2,width:100,height:50},...fields});
const group=(id,children)=>shape(id,{type:'group',rotation:-90,flipHorizontal:true,children});
const endpoint=shapeId=>shapeId&&{shapeId,index:1};
const move=(id,bounds)=>({kind:'presentation.setShapeTransform',slideId,shapeId:id,bounds});
const links=[undefined,'2','3','4','5','6','7','8','9','missing'];
for(const start of links)for(const end of links)for(const lock of [undefined,'noMove','noResize','noRot','noChangeAspect','noEditPoints']){
  for(const duplicate of [false,true]){
    const line=shape('4',{type:'connector',locks:lock?{[lock]:true}:undefined,
      startConnection:endpoint(start),endConnection:endpoint(end)});
    const elements=[
      group('2',[shape('3'),group('5',[line,shape('6')])]),
      group('7',[shape('8',{type:'connector',startConnection:endpoint('4'),endConnection:endpoint('6')})]),
      shape('9'),...(duplicate?[shape('4'),shape('3')]:[]),
    ];
    const ast={presentation:{slides:[{id:slideId,elements}]}};
    // Parentage for this fixed drawing. The last occurrence of an ID takes
    // precedence, so duplicate nodes 3 and 4 are independent top-level shapes.
    const groups = {
      2: ['2'], 3: duplicate ? ['3'] : ['2','3'], 4: duplicate ? ['4'] : ['2','5','4'],
      5: ['2','5'], 6: ['2','5','6'], 7: ['7'], 8: ['7','8'], 9: ['9'],
    };
    for(const id of links.slice(1)){
      const crossed = (line, point) => groups[point] && groups[line].includes(id) !== groups[point].includes(id);
      const fixedLine = id === '8' || crossed('8','4') || crossed('8','6');
      const nested = !duplicate && !lock && (start || end) && (id === '4' || crossed('4',start) || crossed('4',end));
      const expected = Boolean(fixedLine || nested);
      assert.equal(isPptxConnectorAnchorEdit(ast,move(id)), expected,
        JSON.stringify({start,end,lock,id,duplicate}));
      report.checked++;
      if(expected)report.hits++;
    }
  }
}
assert.deepEqual([report.checked,report.hits],[10800,7238]);
function checkMembership(elements,target,expected) {
  const ast={presentation:{slides:[{id:slideId,elements}]}};
  const command = move(target);
  assert.equal(isPptxConnectorAnchorEdit(ast,command),expected);
  assert.equal(isPptxConnectorAnchorEdit(ast,command),expected,'repeated lookup');
}
const line=shape('4',{type:'connector',startConnection:endpoint('3')});
const shallow=Object.freeze([shape('2'),shape('3'),line]);
checkMembership(shallow,'3',true);
line.startConnection=undefined;
checkMembership(shallow,'3',false);
const clean=freezePptxSnapshot(structuredClone(shallow));
checkMembership(clean,'3',false);
const connected=freezePptxSnapshot([clean[0],clean[1],{...clean[2],startConnection:endpoint('3')}]);
checkMembership(connected,'3',true);
checkMembership(connected,'2',false);
checkMembership(connected,'3',true);
checkMembership(clean,'3',false);
const changed=freezePptxSnapshot([clean[0],shape('5'),connected[2]]);
checkMembership(changed,'3',false);
const locked=freezePptxSnapshot([clean[0],clean[1],{...connected[2],locks:{noEditPoints:true}}]);
checkMembership(locked,'3',false);
const relocated=freezePptxSnapshot([group('7',connected)]);
checkMembership(relocated,'7',false);
checkMembership(freezePptxSnapshot([group('7',connected.slice(0,2)),connected[2]]),'7',true);
report.guards.push('shallow-frozen','new-target','detached','retired-target','locked-endpoint','cross-group');
const doc=fixture('pptx-43-native-contours-and-fills.pptx');
try{
  const line=doc.ast().presentation.slides[0].elements.find(s=>s.id==='8');
  assert.equal(line.type,'connector');
  const connect={kind:'presentation.setConnectorConnections',slideId,shapeId:'8'};
  const reject=(cmd,guard)=>{
    const ast=doc.ast(),state=doc.state();
    assert.throws(()=>doc.preflight(cmd));
    assert.throws(()=>doc.apply(cmd));
    assert.strictEqual(ast,doc.ast());assert.deepEqual(state,doc.state());
    report.guards.push(guard);
  };
  assert.throws(()=>editPptxConnectorAnchors(doc.ast(),move('missing',line.bounds)),/not found/);
  report.guards.push('missing-moving-shape');
  const preset={kind:'presentation.setShapePreset',slideId,shapeId:'5',preset:'ellipse'};
  reject({...preset,shapeId:'4'},'preset-lock');
  assert(doc.preflight(preset).changed);assert(doc.apply(preset).changed);
  for(const currentDoc of [doc,open('preset.pptx',doc.serialize())]){
    try{
      const elements=currentDoc.ast().presentation.slides[0].elements;
      const changed=elements.find(s=>s.id==='8'),station=elements.find(s=>s.id==='5');
      assert.deepEqual(changed.startConnection,{shapeId:'4',index:0});
      assert.deepEqual(changed.endConnection,{shapeId:'5',index:2});
      assert.equal(changed.bounds.x+changed.bounds.width,station.bounds.x);
      assert.equal(station.geometry.preset,'ellipse');
    }finally{if(currentDoc!==doc)currentDoc.close()}
  }
  assert(doc.undo());report.guards.push('preset-reattach-reopen-undo');
  reject({...connect,startConnection:{shapeId:'missing',index:0}},'missing-target');
  reject({...connect,startConnection:{shapeId:'8',index:0}},'self');
  reject({...connect,startConnection:{shapeId:'6',index:999999}},'invalid-site');
  assert(doc.apply({kind:'presentation.setShapeLocks',slideId,shapeId:'8',locks:{noMove:true}}).changed);
  reject({...connect,startConnection:null,endConnection:null},'locked-detach');
  reject(move('8',{...line.bounds,x:line.bounds.x+12700}),'locked-move');
  assert(doc.undo());
  const detach={...connect,startConnection:null,endConnection:null};
  assert(doc.preflight(detach).changed);assert(doc.apply(detach).changed);
  const saved=doc.save(),reopened=open('no-endpoints.pptx',saved);
  writeFileSync(join(output,'no-endpoints.pptx'),saved);
  try{
    const line=reopened.ast().presentation.slides[0].elements.find(s=>s.id==='8');
    assert(!line.startConnection&&!line.endConnection);
    report.guards.push('detach-save-reopen');
  }finally{reopened.close()}
}finally{doc.close()}
const signed=fixture('pptx-39-signed-dispatch-register.pptx');
try {
  const ast=signed.ast(),state=signed.state();
  assert(ast.presentation.package.specialParts.signatures.length>0);
  const page=ast.presentation.slides[0],shape=page.elements[0];
  const attempt={...move(shape.id,{...shape.bounds,x:shape.bounds.x+12700}),slideId:page.id};
  assert.throws(()=>signed.preflight(attempt),/sign|签名/ui);
  assert.throws(()=>signed.apply(attempt),/sign|签名/ui);
  assert.strictEqual(signed.ast(),ast);assert.deepEqual(signed.state(),state);
  report.guards.push('signature-read-only');
}finally{signed.close()}
writeFileSync(join(output,'guards.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.checked,report.hits,report.guards);
