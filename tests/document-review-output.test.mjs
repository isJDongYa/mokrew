import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, mkdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

// Exercise the production workspace and provider bridge. This test controls
// review capability only. Both source and copy are real native documents.
test('an explicitly approved output is isolated from the live document and the regular save path',async t=>{
  const base=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-output-')));
  const workspacePath=join(base,'workspace');
  mkdirSync(workspacePath);
  const previous=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=workspacePath;
  const app=new RunningTree(join(base,'state'));
  t.after(async()=>{
    await app.close();
    if (previous===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(base,{recursive:true,force:true});
  });
  const workspace=(await app.dispatch('workspace.add',{path:workspacePath})).id;
  const invoke=async (name,input)=>{
    const response=await app.dispatch('tool.invoke',{name,input,workspace});
    const result=response.detailResource ? JSON.parse(app.resources.bytes(response.detailResource).toString()) : response;
    assert.equal(result.ok,true,result.text);
    return result.value;
  };
  const path=join(workspacePath,'origin.docx');
  const destination=join(workspacePath,'other.docx');
  await invoke('document_create',{path});
  const original=readFileSync(path);
  const {id}=await invoke('document_open',{path});
  const call=(op,args={})=>app.dispatch('document.'+op,{workspace,id,...args});
  const reviewLinks=()=>app.tree.seed.facts().filter(link=>link.provider==='mokrew.documents/compatibility');
  assert.deepEqual(reviewLinks(),[]);
  const provider=app.tree.startById('mokrew.document.docx');
  const driver=provider.driver;
  const prior=driver.compatibility;
  t.after(()=>{driver.compatibility=prior});
  const before=await call('mode',{edit:true});
  const edit=async(revision,text)=>{
    await call('command',{revision,command:{kind:'word.insertParagraph',text}});
    return call('status');
  };
  const first=await edit(before.revision,'expected-first');
  // Only trusted context can restrict this read. Simulate an older
  // provider first, then let the adapter expose a bounded AST projection.
  const grant={id:'scope-1',scopes:['body']};
  const context={...app.tree.startById('mokrew.documents').context({workspace},new AbortController().signal),
    documentAccess:grant};
  const prepare=input=>app.tools.prepare('document_read',input,context);
  const read=async input=>(await prepare(input)).execute();
  const projection=driver.projection;
  const scoped=driver.scopedReads;
  try {
    driver.scopedReads=undefined;
    await assert.rejects(read({id}),/授权范围/);
    await assert.rejects(read({path}),/授权范围/);
    await assert.rejects(app.tools.prepare('document_render',{id,page:1},context),/指定范围/);
    driver.scopedReads=true;
    const seen=[];
    driver.projection=(live,request,signal)=>{
      assert.deepEqual(request.access,grant);
      assert.ok(Object.isFrozen(request.access.scopes));
      seen.push(request.snapshotKey);
      return projection.call(driver,live,request,signal);
    };
    const active=await read({id}),disk=await read({path});
    assert.match(active.text,/expected-first/);
    assert.doesNotMatch(disk.text,/expected-first/);
    assert.equal(new Set(seen).size,2);
    const plan=await prepare({id});
    grant.scopes.push('comments');
    await assert.rejects(plan.execute(),/授权范围/);
    grant.scopes.pop();
    driver.projection=()=>{throw new Error('Private annotation text')};
    await assert.rejects(read({path}),err=>/授权范围/.test(err.message)&&!err.message.includes('Private'));
    driver.compatibility={version:'scope-test',review(_native,request){
      assert.deepEqual(request.access,grant);
      return {local:'allowed',recipient:'supported',environment:'test',checked:['body'],unchecked:[],issues:[]};
    }};
    assert.deepEqual(reviewLinks(),[]);
    for (const side of [{id},{path}]) {
      const check=await read({...side,review:{stage:'save'}});
      const report=JSON.parse(check.text).content;
      assert.deepEqual(report.results[0].unchecked,['restricted-scope']);
      assert.equal(report.results[0].recipient,'unknown');
      await assert.rejects(read({...side,review:{stage:'copy'}}),/授权范围/);
    }
    assert.deepEqual(await call('status'),first);
  } finally {
    driver.projection=projection;
    driver.scopedReads=scoped;
    driver.compatibility=prior;
  }
  const target={product:'test',version:'1',platform:'macos',language:'zh-CN',fonts:'device',purpose:'compatible-copy'};
  const review={stage:'copy',targets:[target]};
  const preview=(revision,dest=destination)=>call('preview',{revision,view:'document-compatibility',review,destination:dest});
  driver.compatibility=undefined;
  const legacy=(await preview(first.revision)).content;
  assert.equal(legacy.results[0].local,'unknown');
  const links=reviewLinks();
  assert.equal(links.length,1);
  assert.equal(links[0].consumer,'mokrew.documents');
  assert.deepEqual(links[0].authority.operations,['inspect','confirm']);
  assert.deepEqual(app.tree.seed.facts().filter(link=>link.consumer==='mokrew.documents/compatibility'),[]);
  assert.equal(legacy.copy,undefined);
  await assert.rejects(call('save',{copy:'unknown',path,revision:first.revision}));
  await assert.rejects(call('save',{planId:'forged',path,revision:first.revision}));
  await assert.rejects(preview(first.revision,path));
  await assert.rejects(preview(first.revision,join(workspacePath,'other.xlsx')));
  await assert.rejects(preview(first.revision,join(base,'state','protected.docx')),/运行端/);
  const approved=['preserve-content'];
  let calls=0;
  driver.compatibility={version:'test-1',targets:[{...target,purpose:'display'}],review(native,context){
    const root=native.ast();
    return {local:'allowed',recipient:'unknown',environment:'unit',checked:['document'],unchecked:[],issues:[],
      copy:{changes:approved,valid:()=>native.ast()===root,compile:()=>{
        calls++;
        return native.serialize();
      }}};
  }};
  const ask=async revision=>{
    const {content}=await preview(revision);
    assert.equal(content.targets[0].product,target.product);
    assert.equal(content.origin.revision,revision);
    assert.deepEqual(content.copy.changes,approved);
    return {path:destination,copy:'compatible-copy',planId:content.copy.planId,revision,approved};
  };
  const partial=await ask(first.revision);
  await assert.rejects(call('save',{...partial,approved:[]}));
  const expired=await ask(first.revision);
  const second=await edit(first.revision,'expected-second');
  await assert.rejects(call('save',expired));
  await assert.rejects(call('save',{...expired,revision:second.revision}));
  assert.equal(calls,0);
  assert.equal(existsSync(destination),false);
  const accepted=await ask(second.revision);
  const result=await call('save',accepted);
  assert.equal(result.path,destination);
  assert.deepEqual(readFileSync(path),original);
  const status=await call('status');
  assert.equal(status.revision,second.revision);
  assert.equal(status.dirty,true);
  assert.equal(status.historyNode,second.historyNode);
  assert.match(JSON.stringify((await invoke('document_read',{path:destination})).content),/expected-second/);
  await assert.rejects(call('save',accepted));
  const moved=join(workspacePath,'target-appeared.docx');
  const plan=(await preview(second.revision,moved)).content.copy;
  writeFileSync(moved,'other editor');
  await assert.rejects(call('save',{...accepted,path:moved,planId:plan.planId}));
  assert.equal(readFileSync(moved,'utf8'),'other editor');
  assert.equal(calls,1);
  assert.equal((await call('save',{revision:second.revision})).dirty,false);
  assert.match(JSON.stringify((await invoke('document_read',{path})).content),/expected-second/);
});
