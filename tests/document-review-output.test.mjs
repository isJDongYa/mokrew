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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, mkdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

// Exercise the production workspace and provider bridge with a real document.
test('review is read-only and obsolete output requests never fall through to a normal save',async t=>{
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
      await assert.rejects(read({...side,review:{stage:'copy'}}));
    }
    assert.deepEqual(await call('status'),first);
  } finally {
    driver.projection=projection;
    driver.scopedReads=scoped;
    driver.compatibility=prior;
  }
  const preview=(revision,extra={})=>call('preview',{revision,view:'document-compatibility',review:{stage:'save'},...extra});
  const links=reviewLinks();
  assert.equal(links.length,1);
  assert.equal(links[0].consumer,'mokrew.documents');
  assert.deepEqual(links[0].authority.operations,['inspect']);
  assert.deepEqual(app.tree.seed.facts().filter(link=>link.consumer==='mokrew.documents/compatibility'),[]);
  const report=(await preview(first.revision)).content;
  assert.ok(report.targets.length>=2);
  assert.deepEqual(report.results.map(result=>result.target),report.targets);
  assert.equal('copy' in report,false);
  const review={stage:'copy',targets:[{...report.targets[0],purpose:'compatible-copy'}]};
  await assert.rejects(preview(first.revision,{review}));
  await assert.rejects(preview(first.revision,{destination}));
  await assert.rejects(preview(first.revision,{destination:path}));
  const second=await edit(first.revision,'expected-second');
  await assert.rejects(preview(first.revision));
  const guard=join(workspacePath,'target-appeared.docx');
  writeFileSync(guard,'other editor');
  const local=app.tree.startById('mokrew.documents').context({workspace},new AbortController().signal);
  for(const invalid of [{copy:'unknown'},{copy:'compatible-copy'},{planId:'forged'},{approved:[]},
      {copy:'compatible-copy',planId:'forged',approved:['a']}]){
    await assert.rejects(async()=>app.tools.prepare('document_save',
      {id,path:destination,revision:second.revision,...invalid},local));
    for(const out of [destination,guard,path]){
      await assert.rejects(call('save',{...invalid,path:out,revision:second.revision}));
    }
  }
  assert.deepEqual(readFileSync(path),original);
  assert.equal(readFileSync(guard,'utf8'),'other editor');
  assert.equal(existsSync(destination),false);
  assert.deepEqual(await call('status'),second);
  const live=(await preview(second.revision)).content;
  assert.equal(live.origin.revision,second.revision);
  assert.equal((await call('save',{revision:second.revision})).dirty,false);
  const disk=await invoke('document_read',{path});
  assert.match(JSON.stringify(disk.content),/expected-first/);
  assert.match(JSON.stringify(disk.content),/expected-second/);
});
