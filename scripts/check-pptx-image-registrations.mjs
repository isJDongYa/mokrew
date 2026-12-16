// Verify authorized, pinned, native picture registrations in a disposable runtime.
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
  const invoke=(session,name,input)=>engine.dispatch('tool.invoke',{workspace,session,name,input});
  const grant=async name=>(await engine.dispatch('session.new',{workspace,name})).id;
  const a=await grant('A'),b=await grant('B');
  const id=await copy('native'),other=await copy('duplicate');
  async function locate(doc=id,shapeId='5'){
    const reply=await invoke(a,'document_read',{id:doc,pptx:{scope:'shape',page:1,shapeId}});
    assert(reply.ok);
    const {document,content}=JSON.parse(reply.text);
    assert.equal(document.id,doc);assert.equal(document.readSource,'live');
    return {doc,snapshot:content.snapshot,revision:document.revision,resource:content.pptx.shape.resourceId};
  }
  const initial=await locate(),otherRef=await locate(other);
  async function image(ref=initial,session=a) {
    const reply=await invoke(session||undefined,'document_render',{id:ref.doc,snapshot:ref.snapshot,resource:ref.resource});
    assert(reply.ok,reply.text);
    const registration=reply.resources[0],scope={workspaceId:workspace,sessionId:session||'workbench'};
    const bytes=engine.resources.bytes(registration,scope);
    const meta=engine.resources.get(registration,scope);
    assert(meta.mime.startsWith('image/'));assert.equal(sha(bytes),meta.file);assert(bytes.length);
    assert.equal(meta.sessionId,scope.sessionId);assert.equal(meta.workspaceId,workspace);
    log.calls.push({registration,session:scope.sessionId,bytes:bytes.length,sha256:meta.file,...ref});
    return registration;
  }
  const first=await image(),second=await image();
  assert.equal(first===second,reuse);
  const secondConsumer=await image(initial,b);
  assert.notEqual(secondConsumer,first);
  assert.notEqual(await image(initial,''),await image(initial,''));
  assert.notEqual(await image({...initial,snapshot:undefined}),await image({...initial,snapshot:undefined}));
  assert.notEqual(await image(otherRef),first);
  await assert.rejects(()=>image({...initial,doc:other}),/快照|版本/);
  assert.throws(()=>engine.resources.bytes(first,{workspaceId:workspace,sessionId:b}),/访问范围/);
  assert.throws(()=>engine.resources.bytes(first,{workspaceId:'not-authorized',sessionId:a}),/访问范围/);
  log.checks.push('same-authorization','other-session','implicit-workbench','no-snapshot','different-document',
    'wrong-document-snapshot-rejected','cross-session-rejected','cross-workspace-rejected');
  await engine.dispatch('session.archive.add',{id:b});
  await engine.dispatch('session.archive.delete',{id:b});
  await assert.rejects(()=>image(initial,b),/会话/);
  const renewed=await grant('B');
  assert.notEqual(renewed,b);
  const fresh=await image(initial,renewed);
  assert.notEqual(fresh,secondConsumer);
  assert.throws(()=>engine.resources.bytes(secondConsumer,{workspaceId:workspace,sessionId:renewed}),/访问范围|找不到资源/);
  log.checks.push('deleted-authorization-rejected','same-name-new-session','old-result-denied');
  const edit=await invoke(a,'document_edit',{id,revision:initial.revision,enterEdit:true,command:{
      kind:'presentation.setSlideHidden',slideId:'256',hidden:true}});
  assert(edit.ok);
  await assert.rejects(()=>image(),/快照|版本/);
  const current=await locate();
  assert.notEqual(current.snapshot,initial.snapshot);
  const after=await image(current);
  assert.notEqual(after,first);
  assert.deepEqual(engine.resources.bytes(after),engine.resources.bytes(first));
  await engine.dispatch('document.command',{id,direction:'undo',revision:current.revision});
  const restored=await locate();
  assert.notEqual(restored.snapshot,initial.snapshot);
  const later=await image(restored);
  assert.notEqual(later,after);assert.notEqual(later,first);
  log.checks.push('stale-rejected','new-revision','undo-new-snapshot');
  if(reuse){
    const filename=engine.resources.describe(later).path;
    const bytes=readFileSync(filename),corrupt=Buffer.from(bytes);corrupt[0]^=1;
    writeFileSync(filename,corrupt);
    await assert.rejects(()=>image(restored),/校验失败/);
    unlinkSync(filename);
    const repaired=await image(restored);
    assert.notEqual(repaired,later);assert.deepEqual(readFileSync(filename),bytes);
    assert.equal(await image(restored),repaired);
    // Simulate an independently collected registration in this isolated store.
    engine.resources.store.write(next=>{next.resources=next.resources.filter(r=>r.id!==repaired)});
    const replacement=await image(restored);assert.notEqual(repaired,replacement);
    assert.equal(replacement,await image(restored));
    for(let n=0;n<64;n++)assert.notEqual(await image(restored,await grant('separate-'+n)),replacement);
    const docs=engine.tree.startById('mokrew.documents');
    const cache=docs.pptxImageIds.get(docs.engines.get(id));
    assert.equal(cache.size,64);
    const resumed=await image(restored);
    assert.notEqual(resumed,replacement);assert.equal(resumed,await image(restored));assert.equal(cache.size,64);
    assert.deepEqual(engine.resources.bytes(replacement),engine.resources.bytes(resumed));
    log.checks.push('corruption-rejected','file-recreated','registration-recreated','bounded','evicted','historic-bytes');
  }
  await engine.dispatch('document.discard',{id});
  await assert.rejects(()=>image(restored));
  const reopened=await copy('native');
  assert.notEqual(reopened,id);
  assert.notEqual(await image(await locate(reopened)),first);
  assert.equal(sha(readFileSync(input)),log.input);
  log.checks.push('closed-rejected','new-document-id','original-unchanged');
  writeFileSync(out,JSON.stringify(log,null,2)+'\n');
  console.log(mode,log.checks.length,'checks');
}finally{await engine.close();rmSync(base,{recursive:true,force:true})}
