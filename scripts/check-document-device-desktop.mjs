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
// Start with a real page, retire just this provider's environment binding and
// query the same AST. Neither the host nor the format provider is replaced.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync, statSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';

const hash = data => createHash('sha256').update(data).digest('hex');
export async function checkSessionDesktop(ctx, options) {
  const {host,project,activeDocument,openOffice,resize,until,shot,tree,savedChecklistSamples:out}=ctx;
  const {name,surface,scope={},query,show,initial}=options;
  const input=join(project,name);
  const file=()=>hash(readFileSync(input));
  const report={name,original:file(),build:hash(readFileSync(join(tree,'tree-lock.json'))),events:[]};
  const record=(phase,details)=>{
    report.events.push({phase,...details});
    writeFileSync(join(out,'device.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Device',phase);
  };
  await resize(1620,970);
  await openOffice(name,surface);
  await show(initial);
  const id=await activeDocument();
  const runtime=host.runtime;
  const workspace=ctx.workspace?.id ?? (await runtime.dispatch('document.status',{id,...scope})).workspaceId;
  const status=()=>runtime.dispatch('document.status',{workspace,id,...scope});
  const {format}=await status();
  const provider='mokrew.document.'+format;
  const engine=runtime.tree.startById(provider);
  const native=engine.get(id).native;
  const ast=native.ast();
  const seed=runtime.tree.seed;
  const read=async selector=>{
    let r=await runtime.dispatch('tool.invoke',{...scope,workspace,name:'document_read',input:{id,...selector}});
    if (r.detailResource) r=JSON.parse(runtime.resources.bytes(r.detailResource));
    assert.ok(r.ok,r.text);
    return r.value ?? JSON.parse(r.text);
  };
  const state=async()=>{
    const {revision,historyNode,dirty,cursor,version,binding}=await status();
    const entry=runtime.tree.startById('mokrew.documents').store.read().documents.find(e=>e.id===id);
    return {revision,historyNode,dirty,cursor,version,binding,history:hash(JSON.stringify(entry.history)),
      disk:file(),mtime:String(statSync(input,{bigint:true}).mtimeNs)};
  };
  const before=await state();
  const first=await query(read);
  assert.equal(first.value,initial);
  assert.equal(first.reply.document.revision,before.revision);
  const bond=seed.facts().find(f=>f.consumer===provider && f.trait==='sand.canvas' && !f.revoked);
  assert.ok(bond);
  const policy=()=>engine.project(id,{view:'document-device'});
  const enabled=await policy();
  assert.equal(enabled.available,true);
  record('authorized',{format,before,value:first.value,device:enabled,bond:bond.transaction,provider:bond.provider});
  const draw=async()=>{
    const signal=new AbortController().signal;
    if(format==='docx') return engine.project(id,{view:'word-agent-ast',snapshotKey:JSON.stringify([id,before.revision]),
      selector:{scope:'page',page:1}},signal);
    if(format==='xlsx') return engine.project(id,{view:'grid',sheet:'workbook:sheet:1',rowStart:1,rowCount:2,columnStart:1,columnCount:3},signal);
    return engine.render(id,1,signal);
  };
  if(format==='docx') await until(async()=>{
    try { return !!(await draw()).word; }
    catch(e) { if(e.code==='docx-layout-unavailable') return false;throw e }
  },'DOCX live page addresses');
  const result=await draw();
  if(format==='pdf'||format==='pptx') {
    const image=Buffer.from(result.bytes);
    assert.equal(image.toString('ascii',1,4),'PNG');
    assert.ok(image.readUInt32BE(16)>0 && image.readUInt32BE(20)>0);
    writeFileSync(join(out,'page.png'),image);
    record('device-output',{sha:hash(image),width:image.readUInt32BE(16),height:image.readUInt32BE(20)});
  } else {
    const data=JSON.stringify(result);
    writeFileSync(join(out,'positions.json'),data);
    assert.match(data,/417/);
    record('device-output',{sha:hash(data),keys:Object.keys(result)});
  }
  await shot('before-device-retire');
  seed.retire(bond.transaction);
  assert.equal(seed.lookup(bond.transaction).state,'revoked');
  const disabled=await policy();
  assert.deepEqual(disabled,{...enabled,available:false});
  const denied=async()=>assert.rejects(draw(),error=>{
    record('restricted',{code:error.code,message:error.message,device:disabled});
    return error.code==='DOCUMENT_DEVICE_UNAVAILABLE' && error.capability===enabled.capability;
  });
  await denied();
  const later=await query(read);
  assert.equal(later.value,initial);
  assert.equal(later.reply.document.revision,before.revision);
  assert.equal(native.ast(),ast);
  assert.equal(engine.get(id).native,native);
  await denied();
  assert.deepEqual(await state(),before);
  assert.equal(file(),report.original);
  record('verified',{after:await state(),value:later.value,sameAst:true});
}
