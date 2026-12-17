// One P047 desktop handoff, with a private AST reference computed from the
// actual incoming file. Only the bytes saved by Electron can become s1/s2/s3.
// Args: SOURCE NEW_RUN_DIR save|copy A|B|C|read|read-before [expectedDegrees] [finalXEmu].
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {changedParts,sha256} from './pptx-external-agent-roundtrip.mjs';

const [file,folder,method,step,degrees='27',finalX]=process.argv.slice(2);
assert(file&&folder&&['save','copy'].includes(method)&&['A','B','C','read','read-before'].includes(step));
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE);
const lock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const original=readFileSync(file);
const root=resolve(folder),reference=join(root,'reference','P047');
mkdirSync(root);
mkdirSync(reference,{recursive:true});
const mode=method==='save'?'inplace':'saveAs';
const verify=step==='read'||step==='read-before';
if(step==='read-before')assert.equal(process.env.MOKREW_PPTX_GROUP_PROBE,'1');
const identity={code:'P047',fixture:'pptx-02-shapes-groups-and-layering.pptx',tree:lock,source:sha256(original)};
const data=value=>JSON.parse(JSON.stringify(value));
const inspect=session=>{
  assert.equal(session.state().legacyFallbackCount,0);
  const {slides}=session.ast().presentation;
  assert.equal(slides.length,3);
  const page=slides[2];
  assert.equal(page.id,'258');assert.equal(page.partPath,'ppt/slides/slide3.xml');
  const shape=o=>({id:o.id,type:o.type,name:o.name,text:o.text,bounds:o.bounds,childBounds:o.childBounds,
    rotation:o.rotation??0,flipH:!!o.flipHorizontal,flipV:!!o.flipVertical,children:o.children?.map(shape)});
  return data(page.elements.map(shape));
};
const get=shapes=>{
  const matches=shapes.filter(s=>s.id==='8');
  assert.equal(matches.length,1);assert.equal(matches[0].type,'group');
  return matches[0];
};
const summary=items=>{
  const {rotation,bounds,children}=get(items);
  return {rotation,bounds,children:children.map(o=>[o.id,o.text,o.bounds])};
};
const session=open(resolve(file),original);
const before=inspect(session),expected=structuredClone(before),target=get(expected);
assert.deepEqual(target.children.map(s=>s.id),step==='A'||step==='B'||step==='read-before'?['5','6']:['6','5']);
assert.equal(target.rotation,step==='A'?0:Number(degrees));
assert.deepEqual(target.children.map(s=>s.text).sort(),['Channel A','Channel B']);
const record={...identity,step,mode,before,expected,verify,baseline:summary(before),stages:[]};
try{
  if(verify){
    assert(Number.isSafeInteger(Number(finalX)));
    assert.equal(target.bounds.x,Number(finalX));
  }else{
    const command={kind:'presentation.setShapeTransform',slideId:'258',shapeId:'8'};
    if(step==='A'){
      target.rotation=27;
      Object.assign(command,{transformProperty:'rotation',value:target.rotation});
    }else if(step==='B'){
      target.children.reverse();
      Object.assign(command,{kind:'presentation.reorderShape',shapeId:'5',position:1});
    }else{
      target.bounds.x+=12*12700;
      Object.assign(command,{transformProperty:'x',value:target.bounds.x});
    }
    const initial=session.ast();
    session.preflight(command);assert.strictEqual(session.ast(),initial);
    const edit=session.apply(command);
    assert(edit.changed);assert.deepEqual(inspect(session),expected);
    assert(session.undo());assert.deepEqual(inspect(session),before);
    assert(session.redo());assert.deepEqual(inspect(session),expected);
    const bytes=session.serialize({archiveMode:'incremental'});
    const parts=changedParts(original,bytes);
    assert.deepEqual(parts,['ppt/slides/slide3.xml']);
    assert.deepEqual(parts,edit.changedParts);
    assert.deepEqual(changedParts(bytes,session.serialize({archiveMode:'full'})),[]);
    writeFileSync(join(reference,step+'.pptx'),bytes,{flag:'wx'});
    record.stages.push({step,kind:command.kind,command,from:identity.source,to:sha256(bytes),parts,observed:summary(expected)});
  }
}finally{session.close()}
const write=(name,item)=>writeFileSync(name,JSON.stringify(item,null,2)+'\n',{flag:'wx'});
write(join(reference,'report.json'),record);
execFileSync(process.execPath,[fileURLToPath(new URL('./check-desktop.mjs',import.meta.url)),tree],{
  stdio:'inherit',env:{...process.env,MOKREW_PPTX_SCENARIO_ONLY:'1',MOKREW_PPTX_SCENARIO:'handoffUiStages',
    MOKREW_HANDOFF_EXTERNAL_SOURCE:resolve(file),MOKREW_HANDOFF_UI_REFERENCE:join(root,'reference'),
    MOKREW_HANDOFF_UI_CASE:'P047',MOKREW_HANDOFF_UI_MODE:mode,MOKREW_CHECKLIST_SAVED:root,
    MOKREW_TEST_DESKTOP_TEMP_DIR:root,MOKREW_TEST_SCREENSHOTS:root}});
const resultPath=join(root,'P047',mode);
const receipt=JSON.parse(readFileSync(join(resultPath,'desktop.json'),'utf8'));
assert.equal(receipt.tree,lock);assert.equal(receipt.source,record.source);
assert.deepEqual(readFileSync(file),original);
const output=verify?original:readFileSync(join(resultPath,step+'.pptx'));
const saved=open(resolve(file),output);
try{assert.deepEqual(inspect(saved),expected);assert.equal(saved.undo(),false)}finally{saved.close()}
if(verify){
  assert.deepEqual(receipt.verification.observed,summary(expected));
}else{
  assert.equal(receipt.stages.length,1);
  assert.deepEqual(receipt.stages[0].referenceDelta,[]);
  assert.equal(receipt.stages[0].output,sha256(output));
  assert.deepEqual(receipt.stages[0].observed,summary(expected));
  writeFileSync(join(root,'s'+('ABC'.indexOf(step)+1)+'.pptx'),output,{flag:'wx'});
}
write(join(root,'result.json'),{...record,output:sha256(output),receipt});
console.log('P047',method,step,sha256(output));
