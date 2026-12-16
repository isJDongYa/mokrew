// Measure V8 function counts for this disposable test process only. Neither
// provider methods nor compiler imports are replaced to collect the trace.
import assert from 'node:assert/strict';
import {Session} from 'node:inspector/promises';
import {createHash} from 'node:crypto';
import {copyFileSync,mkdirSync,mkdtempSync,readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {RunningTree} from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

const digest=file=>createHash('sha256').update(readFileSync(file)).digest('hex');
const root=resolve('tmp/arch07');
const ui=JSON.parse(readFileSync(join(root,'session417/files/session.json'),'utf8'));
const source=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pdf',ui.name);
assert.equal(digest(source),ui.original);
assert.equal(digest('dist/tree/tree-lock.json'),ui.build);
const area=mkdtempSync(join(root,'compile-boundary-'));
console.log(area);
const project=join(area,'workspace'),file=join(project,'R417.pdf');
mkdirSync(project);
copyFileSync(source,file);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR=project;
const counters=['parsePdfDocumentModel','parsePdfDocumentAst','compilePdfDocumentAst',
  'createPdfIncrementalUpdate','compilePdfFullCopy','rewritePdfDocument'];
const profiler=new Session();
profiler.connect();
await profiler.post('Profiler.enable');
await profiler.post('Profiler.startPreciseCoverage',{callCount:true,detailed:false});
const report={build:ui.build,original:ui.original,steps:[]};
async function checkpoint(phase,info) {
  const {result}=await profiler.post('Profiler.takePreciseCoverage');
  const calls=Object.fromEntries(counters.map(n=>[n,0]));
  for (const script of result) {
    if (!script.url.includes('/pdfRuntime/document/')) continue;
    for (const method of script.functions) {
      if (counters.includes(method.functionName)) calls[method.functionName]+=method.ranges[0].count;
    }
  }
  const step={phase,...info,calls,file:digest(file)};
  report.steps.push(step);
  writeFileSync(join(area,'report.json'),JSON.stringify(report,null,2)+'\n');
  console.log(phase,step.text,JSON.stringify(calls));
  return calls;
}
const app=new RunningTree(join(area,'state'));
try {
  const workspace=(await app.dispatch('workspace.add',{path:project})).id;
  const open=()=>app.dispatch('document.open',{workspace,path:file});
  let {id}=await open();
  const call=(name,args={})=>app.dispatch('document.'+name,{workspace,id,...args});
  const status=()=>call('status');
  const read=async expected=>{
    const input={id,pdf:{scope:'text',page:1}};
    let response=await app.dispatch('tool.invoke',{workspace,name:'document_read',input});
    if (response.detailResource) response=JSON.parse(app.resources.bytes(response.detailResource).toString());
    assert.equal(response.ok,true,response.text);
    const {content,document}=response.value ?? JSON.parse(response.text);
    const [item,control]=content.items;
    assert.equal(item.text,expected);
    assert.match(control.text,/CONTROL.*Native page text/u);
    assert.equal(document.revision,(await status()).revision);
    return {text:item.text,target:item.editTarget,revision:document.revision};
  };
  await call('mode',{edit:true});
  let active=await read('ALPHA 417');
  const loaded=await checkpoint('open',active);
  assert.ok(loaded.parsePdfDocumentModel>0);
  for (const [op,expected] of [['input-1','ALPHA 4172'],['input-2','ALPHA 41723'],
      ['input-3','ALPHA 417234'],['undo','ALPHA 41723'],['redo','ALPHA 417234']]) {
    const body=op.startsWith('input')?{command:{kind:'pdf.replaceText',pageNumber:1,
      target:active.target,text:expected}}:{direction:op};
    await call('command',{...body,revision:active.revision});
    const before=await status();
    active=await read(expected);
    assert.deepEqual(await read(expected),active);
    assert.deepEqual(await status(),before);
    const calls=await checkpoint(op,{...active,historyNode:before.historyNode,cursor:before.cursor});
    assert.ok(Object.values(calls).every(v=>v===0),op);
    assert.equal(digest(file),ui.original);
  }
  await call('save');
  assert.equal((await status()).dirty,false);
  const compiled=await checkpoint('save',{version:(await status()).version});
  assert.ok(compiled.compilePdfDocumentAst>0 && compiled.createPdfIncrementalUpdate>0);
  assert.equal(compiled.rewritePdfDocument,0);
  assert.notEqual(digest(file),ui.original);
  assert.deepEqual(readFileSync(file).subarray(0,readFileSync(source).length),readFileSync(source));
  const startxref=bytes=>{
    const match=bytes.toString('latin1').match(/startxref\s+(\d+)\s+%%EOF\s*$/u);
    assert.ok(match);
    const offset=Number(match[1]);
    assert.equal(bytes.subarray(offset,offset+4).toString(),'xref');
    return offset;
  };
  let previous=readFileSync(source);
  const versions=['ALPHA 417234','ALPHA 417235','ALPHA 417236'];
  for (const [index,text] of versions.entries()) {
    if (index>0) {
      await call('mode',{edit:true});
      const base=await read(versions[index-1]);
      await call('command',{revision:base.revision,command:{kind:'pdf.replaceText',
        pageNumber:1,target:base.target,text}});
      await call('save');
    }
    const bytes=readFileSync(file);
    assert.deepEqual(bytes.subarray(0,previous.length),previous);
    const offset=startxref(bytes);
    const trailer=bytes.toString('latin1',offset);
    const prior=Number(trailer.match(/\/Prev\s+(\d+)/u)?.[1]);
    assert.equal(prior,startxref(previous));
    const xref=trailer.match(/^xref\s+0 1\s+0000000000 65535 f\s+8 1\s+(\d{10}) 00000 n\s+trailer/u);
    assert.ok(xref);
    const objectOffset=Number(xref[1]);
    assert.ok(objectOffset>=previous.length && objectOffset<offset);
    assert.equal(bytes.toString('latin1',objectOffset,objectOffset+7),'8 0 obj');
    const version='v'+(index+1)+'.pdf';
    copyFileSync(file,join(project,version));
    await call('discard');
    ({id}=await open());
    const item=await read(text);
    assert.equal(item.target.streamObjectNumber,8);
    assert.equal(item.target.streamGenerationNumber,0);
    const reopened=await checkpoint('reopen',{...item,version,prior,offset,objectOffset});
    assert.ok(reopened.parsePdfDocumentModel>0);
    previous=bytes;
  }
  // Reopen historical copies after the newer object 8 has already been loaded.
  for (const index of [1,0,2]) {
    await call('discard');
    const version='v'+(index+1)+'.pdf';
    ({id}=await app.dispatch('document.open',{workspace,path:join(project,version)}));
    const item=await read(versions[index]);
    await checkpoint('historical',{...item,version,sha:digest(join(project,version))});
  }
  assert.equal(digest(source),ui.original);
  console.log('verified',digest(file));
} finally {
  await profiler.post('Profiler.stopPreciseCoverage');
  await profiler.post('Profiler.disable');
  profiler.disconnect();
  await app.close();
}
