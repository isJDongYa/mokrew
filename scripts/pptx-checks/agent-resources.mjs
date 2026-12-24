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
import { mkdirSync, readFileSync, unlinkSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { withAgentWorkspace } from '../document-agent-fixture.mjs';
import { derive } from '../pptx-derive-performance.mjs';
import { decks } from './support/deck.mjs';

const { read: loadFixture, build, output } = decks('agent-resources');
const sample = 'pptx-55-audio-video-captions.pptx';
const sha = data => createHash('sha256').update(data).digest('hex');
const original = loadFixture(sample);
const source = derive(100, original, new Date(2026,11,16,10,23,14));
const log = {build, input:sha(source), checks:[], calls:[]};

await withAgentWorkspace(output, async (root,engine) => {
  const {id:workspace}=await engine.dispatch('workspace.add',{path:root});
  async function copy(name) {
    const path=join(root,name+'.pptx');writeFileSync(path,source);
    return (await engine.dispatch('document.open',{workspace,path})).id;
  }
  const id=await copy('source'),other=await copy('duplicate');
  const read=async(doc=id,session,selector={scope:'slides',limit:24})=>{
    const reply=await engine.dispatch('tool.invoke',{workspace,session,name:'document_read',input:{id:doc,pptx:selector}});
    assert(reply.ok,reply.text);assert(reply.detailResource,'should be an external result');
    const scope={workspaceId:workspace,sessionId:session??'workbench'};
    const resource=reply.detailResource,bytes=engine.resources.bytes(resource,scope);
    const parsed=JSON.parse(bytes.toString()),value=parsed.value;
    const expected=Buffer.from(JSON.stringify({ok:true,text:JSON.stringify(value),value,views:parsed.views}));
    assert.ok(bytes.equals(expected),'external resource differs from the serialized result');
    const stored=engine.resources.describe(resource);
    assert.equal(sha(readFileSync(stored.path)),sha(expected));
    assert.equal(engine.resources.get(resource,scope).file,sha(expected));
    assert.equal(value.document.id,doc);assert.equal(value.document.readSource,'live');
    assert.equal(value.document.astRevision,value.content.revision);
    assert.equal(value.content.kind,'pptx.ast-selection');
    assert.equal(value.content.pptx.slides.items.length,24);
    const info={doc,resource,session:scope.sessionId,digest:sha(bytes),size:bytes.length,
      revision:value.document.revision,astRevision:value.content.revision,snapshot:value.content.snapshot};
    log.calls.push(info);
    return {info,value,bytes};
  };
  const status=()=>engine.dispatch('document.status',{id});
  const initial=await status();
  const a=await read(),b=await read();
  assert.deepEqual(a.bytes,b.bytes);assert.equal(a.info.resource,b.info.resource);
  assert.deepEqual(await status(),initial);
  log.checks.push('same-request','state-unchanged');
  const short=workspaceId=>engine.dispatch('tool.invoke',{workspace:workspaceId,name:'document_read',
    input:{id,pptx:{scope:'quality',page:1,issueKind:'overflow'}}});
  {
    const local=await short(workspace);
    assert(local.ok&&!local.detailResource);
    const parsed=JSON.parse(local.text);
    assert.equal(parsed.content.snapshot,a.info.snapshot);
    assert.equal(parsed.content.pptx.scope,'quality');
    assert.equal(JSON.stringify(local.value),local.text);
    const path=join(root,'..','unrelated');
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
  assert.equal(another.info.resource,again.info.resource);
  for(const args of [{sessionId:session,workspaceId:workspace},{sessionId:'workbench',workspaceId:'not-this-workspace'}]){
    assert.throws(()=>engine.resources.bytes(a.info.resource,args),/访问范围/);
  }
  log.checks.push('separate-session','cross-session-rejected','cross-workspace-rejected');
  const different=await engine.dispatch('tool.invoke',{workspace,name:'document_read',
    input:{id,pptx:{scope:'slides',snapshot:a.info.snapshot,offset:24,limit:24}}});
  assert(different.detailResource&&a.info.resource!==different.detailResource);
  log.checks.push('different-page-range');
  const first=a.value.content.pptx.slides.items[0];
  const edit=await engine.dispatch('tool.invoke',{workspace,name:'document_edit',input:{id,enterEdit:true,requestId:'hide-1',
    revision:initial.revision,command:{kind:'presentation.setSlideHidden',slideId:first.slideId,hidden:!first.hidden}}});
  assert.ok(edit.ok,edit.text);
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
  {
    const corrupt=Buffer.from(restored.bytes);corrupt[0]^=1;writeFileSync(file,corrupt);
    try { await assert.rejects(read(),/校验失败/); }
    finally { writeFileSync(file,restored.bytes); }
    log.checks.push('damaged-details-rejected');
  }
  await engine.dispatch('document.discard',{id});
  await assert.rejects(read(),/文档会话已关闭/u);
  for(const name of ['source','duplicate']) assert.equal(sha(readFileSync(join(root,name+'.pptx'))),log.input);
  assert.ok(loadFixture(sample).equals(original),'fixture modified');
  log.checks.push('closed-id-rejected','original-unchanged');
  assert.equal(log.checks.length,18);
  writeFileSync(join(output,'resources.json'),JSON.stringify(log,null,2)+'\n');
  console.log(log.checks.length,'resource and workspace checks');
});
