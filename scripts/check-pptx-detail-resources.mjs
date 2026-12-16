// A fresh RunningTree per version. Only isolated, test-created data is touched.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync, mkdtempSync, readFileSync, unlinkSync, writeFileSync, rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {resolve, join} from 'node:path';
import {pathToFileURL} from 'node:url';

const [build,input,out,mode]=process.argv.slice(2);
const tree=resolve(build);
const reuse=mode==='reuse';
assert(reuse||mode==='fresh');
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const base=mkdtempSync(join(tmpdir(),'pptx-resource-check-')),root=join(base,'source');
mkdirSync(root);
const source=readFileSync(input),sha=b=>createHash('sha256').update(b).digest('hex');
const engine=new RunningTree(join(base,'state'));
const log={lock:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),input:sha(source),mode,checks:[],calls:[]};
try{
  const {id:workspace}=await engine.dispatch('workspace.add',{path:root});
  async function copy(name) {
    const path=join(root,name+'.pptx');writeFileSync(path,source);
    return (await engine.dispatch('document.open',{workspace,path})).id;
  }
  const id=await copy('source'),other=await copy('duplicate');
  const read=async(doc=id,session,selector={scope:'slides',limit:24})=>{
    const start=performance.now();
    const reply=await engine.dispatch('tool.invoke',{workspace,session,name:'document_read',input:{id:doc,pptx:selector}});
    const ms=performance.now()-start;
    assert(reply.ok,reply.text);assert(reply.detailResource,'should be an external result');
    const scope={workspaceId:workspace,sessionId:session??'workbench'};
    const resource=reply.detailResource,bytes=engine.resources.bytes(resource,scope);
    const parsed=JSON.parse(bytes.toString()),value=parsed.value;
    const expected=Buffer.from(JSON.stringify({ok:true,text:JSON.stringify(value),value,views:parsed.views}));
    assert.deepEqual(bytes,expected);
    const stored=engine.resources.describe(resource);
    assert.equal(sha(readFileSync(stored.path)),sha(expected));
    assert.equal(engine.resources.get(resource,scope).file,sha(expected));
    assert.equal(value.document.id,doc);assert.equal(value.document.readSource,'live');
    assert.equal(value.document.astRevision,value.content.revision);
    assert.equal(value.content.kind,'pptx.ast-selection');
    assert.equal(value.content.pptx.slides.items.length,24);
    const info={doc,ms,resource,session:scope.sessionId,digest:sha(bytes),size:bytes.length,
      revision:value.document.revision,astRevision:value.content.revision,snapshot:value.content.snapshot};
    log.calls.push(info);
    return {info,value,bytes};
  };
  const status=()=>engine.dispatch('document.status',{id});
  const initial=await status();
  const a=await read(),b=await read();
  assert.deepEqual(a.bytes,b.bytes);assert.equal(a.info.resource===b.info.resource,reuse);
  assert.deepEqual(await status(),initial);
  log.checks.push('same-request','state-unchanged');
  const short=workspaceId=>engine.dispatch('tool.invoke',{workspace:workspaceId,name:'document_read',
    input:{id,pptx:{scope:'quality',page:1,issueKind:'overflow'}}});
  if(process.argv.includes('--short')){
    const local=await short(workspace);
    assert(local.ok&&!local.detailResource);
    const parsed=JSON.parse(local.text);
    assert.equal(parsed.content.snapshot,a.info.snapshot);
    assert.equal(parsed.content.pptx.scope,'quality');
    assert.equal(JSON.stringify(local.value),local.text);
    const path=join(base,'unrelated');
    mkdirSync(path);
    const {id:foreign}=await engine.dispatch('workspace.add',{path});
    await assert.rejects(short(foreign),/工作区|会话/u);
    assert.deepEqual(await status(),initial);
    log.checks.push('authorized-inline','cross-workspace-inline-rejected');
  }
  const duplicate=await read(other);
  assert.notEqual(a.info.resource,duplicate.info.resource);
  assert.notEqual(a.info.snapshot,duplicate.info.snapshot);
  log.checks.push('same-input-different-document');
  const {id:session}=await engine.dispatch('session.new',{workspace,name:'Second consumer'});
  const another=await read(id,session),again=await read(id,session);
  assert.deepEqual(another.bytes,a.bytes);
  assert.notEqual(another.info.resource,a.info.resource);
  assert.equal(another.info.resource===again.info.resource,reuse);
  for(const args of [{sessionId:session,workspaceId:workspace},{sessionId:'workbench',workspaceId:'not-this-workspace'}]){
    assert.throws(()=>engine.resources.bytes(a.info.resource,args),/访问范围/);
  }
  log.checks.push('separate-session','cross-session-rejected','cross-workspace-rejected');
  const different=await engine.dispatch('tool.invoke',{workspace,name:'document_read',
    input:{id,pptx:{scope:'slides',snapshot:a.info.snapshot,offset:24,limit:24}}});
  assert(different.detailResource&&a.info.resource!==different.detailResource);
  log.checks.push('different-page-range');
  const first=a.value.content.pptx.slides.items[0];
  await engine.dispatch('tool.invoke',{workspace,name:'document_edit',input:{id,enterEdit:true,requestId:'hide-1',
    revision:initial.revision,command:{kind:'presentation.setSlideHidden',slideId:first.slideId,hidden:!first.hidden}}});
  const changed=await read();
  assert.notEqual(changed.info.snapshot,a.info.snapshot);assert.notEqual(changed.info.resource,a.info.resource);
  assert.equal(changed.value.content.pptx.slides.items[0].hidden,!first.hidden);
  await assert.rejects(read(id,undefined,{scope:'slides',snapshot:a.info.snapshot,limit:24}),/快照/);
  assert.deepEqual(engine.resources.bytes(a.info.resource),a.bytes);
  log.checks.push('new-revision','old-snapshot-rejected','historic-result-immutable');
  await engine.dispatch('document.command',{id,direction:'undo',revision:(await status()).revision});
  const restored=await read();
  assert.notEqual(restored.info.snapshot,a.info.snapshot);assert.notEqual(restored.info.resource,a.info.resource);
  assert.deepEqual(restored.value.content.pptx,a.value.content.pptx);
  log.checks.push('undo-with-new-snapshot');
  const file=engine.resources.describe(restored.info.resource).path;
  unlinkSync(file);
  const recreated=await read();
  assert.notEqual(recreated.info.resource,restored.info.resource);assert.deepEqual(recreated.bytes,restored.bytes);
  const {name,mime}=engine.resources.get(recreated.info.resource);
  const plain=()=>engine.resources.create(name,restored.bytes,{sessionId:'workbench',workspaceId:workspace},mime);
  assert.notEqual(plain().id,plain().id);
  log.checks.push('missing-details-regenerated','default-create-fresh');
  if(reuse){
    const corrupt=Buffer.from(restored.bytes);corrupt[0]^=1;writeFileSync(file,corrupt);
    await assert.rejects(read(),/校验失败/);
    writeFileSync(file,restored.bytes);
    log.checks.push('damaged-details-rejected');
  }
  await engine.dispatch('document.discard',{id});
  await assert.rejects(read());
  assert.equal(sha(readFileSync(input)),log.input);
  log.checks.push('closed-id-rejected','original-unchanged');
  writeFileSync(out,JSON.stringify(log,null,2)+'\n');
  console.log(mode,log.checks.length,'checks');
}finally{await engine.close();rmSync(base,{recursive:true,force:true})}
