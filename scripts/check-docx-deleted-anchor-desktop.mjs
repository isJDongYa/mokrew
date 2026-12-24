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
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {certificate,resolveDeletion,summary,compilePair} from './check-docx-deleted-anchor.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
export {certificate};

const hash=b=>createHash('sha256').update(b).digest('hex');

export async function checkDeletedAnchor(ctx){
  const {tree,host,project,activeDocument,openOffice,resize,shot,hit,until,saveDocument,reopenSavedOffice,
    savedChecklistSamples:out}=ctx;
  const {history,status}=localDocxDriver(ctx);
  const name=certificate[0],path=join(project,name),disk=()=>hash(readFileSync(path));
  const report={name,original:disk(),build:hash(readFileSync(join(tree,'tree-lock.json'))),steps:[]};
  const record=(step,result)=>{
    report.steps.push({step,...result});
    writeFileSync(join(out,'anchor.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Deletion',step);
  };
  await resize(1560,970);
  const paper='.document-body .office-page[data-document-page]';
  await openOffice(name,paper);
  await hit('edit the review copy','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await status()).mode==='edit','editor ready');
  const id=await activeDocument(),workspace=ctx.workspace?.id??(await status()).workspaceId;
  const native=async()=>host.runtime.tree.startById('mokrew.document.docx').get(await activeDocument()).native;
  const invoke=async(name,input)=>{
    let r=await host.runtime.dispatch('tool.invoke',{workspace,name,input:{id:await activeDocument(),...input}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource));
    if(!r.ok)throw new Error(r.text);
    return r.value??JSON.parse(r.text);
  };
  const select=async id=>{
    const r=await invoke('document_read',{word:{scope:'revisions',id}});
    assert.equal(r.document.revision,(await status()).revision);
    return {id:r.content.word.item.id,revision:r.document.revision,location:r.content.word.item.locations[0],
      text:r.content.word.item.text};
  };
  const state=async()=>{
    const {revision,cursor,historyNode,dirty,savedNode}=await status();
    return {revision,cursor,historyNode,dirty,savedNode,disk:disk()};
  };
  const inspect=async(step,deleted)=>{
    const current=await native();
    const start=await state(),before=current.ast();
    const evidence=summary(current,deleted);
    let deletedText;
    if(deleted)await assert.rejects(select('30'),/失效/u);
    else deletedText=await select('30');
    const peer=await select('31');
    assert.equal(peer.location.startOffset,deleted?12:29);
    assert.equal(current.ast(),before);
    assert.deepEqual(await state(),start);
    record(step,{state:start,peer,deletedText,comments:evidence.comments});
    return deletedText;
  };
  const apply=(ref,requestId)=>invoke('document_edit',{revision:ref.revision,requestId,
    command:{...resolveDeletion,revisionId:ref.id}});
  const old=await inspect('original',false);
  const stale=async step=>{
    const original=await state(),root=(await native()).ast();
    assert.notEqual(old.revision,original.revision);
    await assert.rejects(apply(old,step),err=>{
      assert.match(err.message,/修订|过期|版本|失效|重新读取|已变更|变化|revision|stale|changed/iu);
      record(step,{original,message:err.message});
      return true;
    });
    assert.deepEqual(await state(),original);
    assert.equal((await native()).ast(),root);
  };
  await apply(old,'accept-30');
  await inspect('accepted',true);
  await stale('stale-after-accept');
  const move=async(label,cursor)=>{
    await history(label);
    await until(async()=>(await status()).cursor===cursor,'history '+label);
  };
  await move('撤销',0);
  const restored=await inspect('undo',false);
  assert.deepEqual(restored.location,old.location);
  await stale('stale-after-undo');
  await move('重做',1);
  await inspect('redo',true);
  await move('撤销',0);
  const fresh=await inspect('read-again',false);
  assert.notEqual(fresh.revision,old.revision);
  await apply(fresh,'fresh-30');
  await inspect('new-reference',true);
  const frozen=await state();
  assert.equal(frozen.disk,report.original);
  assert.equal(frozen.cursor,1);
  const pair=compilePair(await native(),out);
  assert.deepEqual(await state(),frozen);
  record('compilations',pair);
  await shot('accepted-review-copy');
  await saveDocument();
  writeFileSync(join(out,'saved.docx'),readFileSync(path));
  assert.notEqual(disk(),report.original);
  await reopenSavedOffice(name,paper);
  assert.notEqual(await activeDocument(),id);
  await inspect('reopened',true);
  assert.deepEqual(summary(await native(),true),pair.result);
  assert.equal((await status()).dirty,false);
  await shot('reopened-review-copy');
  record('verified',{saved:disk()});
}
