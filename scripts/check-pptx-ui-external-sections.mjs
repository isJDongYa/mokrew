// P061: one real desktop stage. Generate a read-only comparison target in a
// separate AST session. Only bytes from the opened desktop can be handed off.
// Args: incoming.pptx NEW_RUN_DIR save|copy A|B|C|read
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {changedParts,sha256} from './pptx-external-agent-roundtrip.mjs';

const [file,folder,method,step]=process.argv.slice(2);
assert(file&&folder&&['save','copy'].includes(method)&&['A','B','C','read'].includes(step));
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE);
const lock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const source=readFileSync(file);
const root=resolve(folder),reference=join(root,'reference','P061');
mkdirSync(root);mkdirSync(reference,{recursive:true});
const mode=method==='save'?'inplace':'saveAs',verify=step==='read';
const rename=(step==='A'||step==='C'?'MW':'WM')+'-061-A'+(method==='save'?'1':'2');
const inspect=doc=>{
  assert.equal(doc.state().legacyFallbackCount,0);
  const {slides,sections,customShows}=doc.ast().presentation;
  const order=slides.map(s=>s.id);
  assert.equal(order.length,6);
  assert.deepEqual(sections.flatMap(s=>s.slideIds),order);
  assert.equal(new Set(sections.map(s=>s.id)).size,3);
  assert.equal(customShows.length,1);
  assert.deepEqual(customShows[0].slideIds,['256','260','258']);
  return JSON.parse(JSON.stringify({sections,shows:customShows,order}));
};
const doc=open(resolve(file),source);
const baseline=inspect(doc),expected=structuredClone(baseline);
const roster=[['Intake',['256','257']],[step==='A'?'Calibration':rename,
  step==='C'||verify?['259','258']:['258','259']],['Review',['260','261']]];
if(verify)roster.unshift(roster.splice(1,1)[0]);
assert.deepEqual(baseline.sections.map(s=>[s.name,s.slideIds]),roster);
const record={code:'P061',fixture:'pptx-15-section-organization.pptx',tree:lock,source:sha256(source),
  step,mode,rename,verify,baseline,stages:[]};
try{
  if(!verify){
    const second=expected.sections[1],sectionId=second.id;
    const command=step==='A'?{kind:'presentation.updateSection',sectionId,name:rename}:
      step==='B'?{kind:'presentation.moveSlide',slideId:'259',position:2}:
      {kind:'presentation.moveSection',sectionId,position:0};
    if(step==='A')second.name=rename;
    if(step==='B')second.slideIds.reverse();
    if(step==='C')expected.sections.unshift(expected.sections.splice(1,1)[0]);
    expected.order=expected.sections.flatMap(s=>s.slideIds);
    const initial=doc.ast();
    doc.preflight(command);assert.strictEqual(doc.ast(),initial);
    const result=doc.apply(command);assert(result.changed);
    assert.deepEqual(inspect(doc),expected);
    assert(doc.undo());assert.deepEqual(inspect(doc),baseline);
    assert(doc.redo());assert.deepEqual(inspect(doc),expected);
    const bytes=doc.serialize({archiveMode:'incremental'});
    const parts=changedParts(source,bytes);
    assert.deepEqual(parts,['ppt/presentation.xml']);
    assert.deepEqual(result.changedParts,parts);
    assert.deepEqual(changedParts(bytes,doc.serialize({archiveMode:'full'})),[]);
    writeFileSync(join(reference,step+'.pptx'),bytes,{flag:'wx'});
    record.stages.push({step,kind:command.kind,command,from:record.source,to:sha256(bytes),parts,observed:expected});
  }
}finally{doc.close()}
const write=(path,obj)=>writeFileSync(path,JSON.stringify(obj,null,2)+'\n',{flag:'wx'});
write(join(reference,'report.json'),record);
execFileSync(process.execPath,[fileURLToPath(new URL('./check-desktop.mjs',import.meta.url)),tree],{
  stdio:'inherit',env:{...process.env,MOKREW_PPTX_SCENARIO_ONLY:'1',MOKREW_PPTX_SCENARIO:'handoffUiStages',
    MOKREW_HANDOFF_EXTERNAL_SOURCE:resolve(file),MOKREW_HANDOFF_UI_REFERENCE:join(root,'reference'),
    MOKREW_HANDOFF_UI_CASE:'P061',MOKREW_HANDOFF_UI_MODE:mode,MOKREW_CHECKLIST_SAVED:root,
    MOKREW_TEST_DESKTOP_TEMP_DIR:root,MOKREW_TEST_SCREENSHOTS:root}});
const resultPath=join(root,'P061',mode);
const receipt=JSON.parse(readFileSync(join(resultPath,'desktop.json'),'utf8'));
assert.equal(receipt.tree,lock);assert.equal(receipt.source,record.source);
assert.deepEqual(readFileSync(file),source);
const output=verify?source:readFileSync(join(resultPath,step+'.pptx'));
const saved=open(resolve(file),output);
try{assert.deepEqual(inspect(saved),expected);assert.equal(saved.undo(),false)}finally{saved.close()}
if(verify){
  assert.deepEqual(receipt.verification.observed,expected);
}else{
  const [stage]=receipt.stages;
  assert.equal(receipt.stages.length,1);assert.deepEqual(stage.referenceDelta,[]);
  assert.equal(stage.output,sha256(output));assert.deepEqual(stage.observed,expected);
  writeFileSync(join(root,'s'+('ABC'.indexOf(step)+1)+'.pptx'),output,{flag:'wx'});
}
write(join(root,'result.json'),{...record,output:sha256(output),receipt});
console.log('P061',method,step,sha256(output));
