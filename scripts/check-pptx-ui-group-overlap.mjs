// Additional P047 diagnostic files, always outside the actual handoff chain.
// Derive an overlapping version from test1, or a level-order control from S2.
import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {changedParts,sha256} from './pptx-external-agent-roundtrip.mjs';

const [operation,source,folder]=process.argv.slice(2);
assert(['derive','front'].includes(operation)&&source&&folder);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE);
const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const original=readFileSync(source);
const record={source:sha256(original),tree:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),steps:[]};
const out=resolve(folder);
mkdirSync(out);
const details=session=>{
  const {slides,slideSize}=session.ast().presentation;
  const objects=slides[2].elements;
  const group=objects.find(s=>s.id==='8');
  const child=s=>({id:s.id,bounds:s.bounds,fill:s.fill.color,text:s.text});
  assert.equal(slides[2].id,'258');
  return {slideSize,outer:objects.map(s=>s.id),bounds:group.bounds,childBounds:group.childBounds,
    rotation:group.rotation,children:group.children.map(child)};
};
function produce(bytes,filename,command,expected){
  const session=open(resolve(source),bytes);
  try{
    const before=details(session),desired=structuredClone(before);
    expected(desired);
    const initial=session.ast();session.preflight(command);assert.strictEqual(initial,session.ast());
    assert(session.apply(command).changed);
    assert.deepEqual(details(session),desired);
    assert(session.undo());assert.deepEqual(details(session),before);
    assert(session.redo());assert.deepEqual(details(session),desired);
    const result=session.serialize({archiveMode:'incremental'});
    assert.deepEqual(changedParts(bytes,result),['ppt/slides/slide3.xml']);
    const dest=join(out,filename);
    writeFileSync(dest,result,{flag:'wx'});
    const cold=open(dest,readFileSync(dest));
    try{assert.deepEqual(details(cold),desired);assert.equal(cold.state().legacyFallbackCount,0)}
    finally{cold.close()}
    record.steps.push({filename,command,prior:sha256(bytes),output:sha256(result),before,after:desired});
    return result;
  }finally{session.close()}
}
if(operation==='derive'){
  assert.equal(record.source,'0c67e332f5ed34bf305363d9a7eef9c6bf6bc16ded0c76911fd72bada6d1cb7e');
  const x=3200400;
  const seed=produce(original,'s0.pptx',{kind:'presentation.setShapeTransform',slideId:'258',shapeId:'6',transformProperty:'x',value:x},group=>{
    assert.deepEqual(group.children.map(o=>o.id),['5','6']);
    assert.equal(group.children[1].bounds.x,5191125);
    group.children[1].bounds.x=x;
  });
  produce(seed,'s1.pptx',{kind:'presentation.setShapeTransform',slideId:'258',shapeId:'8',transformProperty:'rotation',value:27},
    group=>{assert.equal(group.rotation,0);group.rotation=27});
}else{
  produce(original,'front.pptx',{kind:'presentation.reorderShape',slideId:'258',shapeId:'2',position:4},group=>{
    assert.deepEqual(group.outer,['7','2','3','4','8']);group.outer=['7','3','4','8','2'];
  });
}
assert.deepEqual(readFileSync(source),original);
writeFileSync(join(out,'diagnostic.json'),JSON.stringify(record,null,2)+'\n',{flag:'wx'});
console.log(record.steps.map(s=>[s.filename,s.output]));
