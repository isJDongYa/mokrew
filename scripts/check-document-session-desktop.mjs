// Cross-entry checks for the 417 fixtures. The format adapter supplies real UI
// actions and scoped selectors. Only the agent lane dispatches document_edit.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

export async function checkSessionDesktop(ctx, options) {
  const {name,surface,show,manual,query,agent,initial,changed,scope={}}=options;
  const {resize,openOffice,reopenSavedOffice,activeDocument,host,project,savedChecklistSamples,
    tree,hit,shot,until,saveDocument}=ctx;
  const path=join(project,name);
  const digest=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
  const original=digest();
  const evidence={name,original,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),steps:[]};
  function record(step,data) {
    evidence.steps.push({step,digest:digest(),...data});
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'session.json'),JSON.stringify(evidence,null,2)+'\n');
    console.log('Session',step,data.value??'');
  }
  await resize(1620,970);
  await openOffice(name,surface);
  let id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id,...scope});
  const workspace=ctx.workspace?.id ?? (await status()).workspaceId;
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace,...scope,name,input});
    if (result.detailResource) result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok,true,result.text);
    return result.value ?? JSON.parse(result.text);
  };
  const inspect=async(step,expected,disk=false)=>{
    if (!disk) await show(expected);
    const before=await status();
    const detail=await query(selector=>invoke('document_read',{...(disk?{path}:{id}),...selector}));
    const {value,reply}=detail;
    const latest=await status();
    record(step,{value,detail,status:latest});
    assert.equal(value,expected);
    assert.equal(before.historyNode,latest.historyNode);
    assert.equal(before.revision,latest.revision);
    if (!disk) {
      assert.equal(reply.document.revision,latest.revision);
      assert.equal(reply.document.id,id);
    } else {
      assert.notEqual(reply.document?.id,id);
      const origin=reply.content.origin?.kind ?? reply.source?.kind ?? reply.document?.readSource ?? reply.document?.source;
      assert.ok(['saved','file','disk'].includes(origin),'disk provenance '+origin);
    }
    return detail;
  };
  await show(initial);
  await hit('start editing the open sample','button.document-mode[aria-label="编辑"]');
  await until(async()=> (await status()).mode==='edit','enter edit mode');
  const start=await status();
  const prior=await inspect('original',initial);
  // Observe the real binding's native transaction, retaining provider identity
  // and all production validation. The observer never applies a second edit.
  const format=start.format;
  const provider=host.runtime.tree.startById('mokrew.document.'+format);
  const trace=[];
  const observe=async (actor,invoke)=>{
    const apply=provider.apply;
    const own=Object.hasOwn(provider,'apply');
    const begin=trace.length;
    provider.apply=function(target,command,...args) {
      if (target!==id) return apply.call(this,target,command,...args);
      const native=this.get(id).native;
      const before=native.ast();
      const disk=digest();
      const result=apply.call(this,target,command,...args);
      const after=native.ast();
      trace.push({actor,command,changedRoot:before!==after,prior:before.revision,next:after.revision,
        disk,unchangedFile:disk===digest(),changed:result?.changed,impact:result?.affected});
      return result;
    };
    try {
      const output=await invoke();
      await until(async()=> (await status()).dirty && trace.length>begin,'one native '+actor+' transaction');
      const events=trace.slice(begin);
      record(actor+'-transaction',{events});
      assert.equal(events.length,1);
      assert.equal(events[0].changedRoot,true);
      assert.equal(events[0].unchangedFile,true);
      return output;
    } finally {
      if (own) provider.apply=apply;
      else delete provider.apply;
    }
  };
  await observe('ui',()=>manual(prior));
  await until(async()=> (await status()).dirty,'manual change has reached the live AST');
  const edited=await inspect('ui-live',changed);
  assert.equal((await status()).cursor,start.cursor+1);
  await inspect('disk-control',initial,true);
  assert.equal(digest(),original);
  await shot('session-manual-live');
  const history=async(undo,step)=>{
    const label=undo?'撤销':'重做';
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
    await until(async()=> (await status()).cursor===start.cursor+(undo?0:1),step+' history');
    return inspect(step,undo?initial:changed);
  };
  await history(true,'ui-undo');
  await history(false,'ui-redo');
  const target=await history(true,'undo-before-agent');
  const input={id,revision:target.reply.document.revision,requestId:'session-417',command:agent(target)};
  const receipt=await observe('agent',()=>invoke('document_edit',input));
  record('agent-commit',{input,receipt});
  const live=await inspect('agent-live',changed);
  assert.equal((await status()).cursor,start.cursor+1);
  if (options.compare) options.compare(edited,live);
  assert.equal(digest(),original);
  await shot('session-agent-live');
  await history(true,'agent-undo');
  await history(false,'agent-redo');
  await saveDocument();
  assert.notEqual(digest(),original);
  assert.equal((await status()).dirty,false);
  await reopenSavedOffice(name,surface);
  const next=await activeDocument();
  assert.notEqual(next,id);
  id=next;
  await inspect('reopen',changed);
  await shot('session-reopened');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,name));
  record('verified',{output:digest()});
}
