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
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {owner,tool,page,stage,action} from './check-pdf-core-metrics-desktop.mjs';

const file='arch07-R417-6664a25f.pdf';
export const copyOriginFixtures=[file];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export async function checkCopyOrigin(ctx){
  const {tree,project,savedChecklistSamples:out,call,activeDocument,host,openOffice,resize,hit,until,ui,
    evaluate,shot,saveDocument,reopenSavedOffice}=ctx;
  const folder=join(project,'copies'),source=join(project,file),original=readFileSync(source);
  mkdirSync(folder,{recursive:true});
  const report={file,build:hash(readFileSync(join(tree,'tree-lock.json'))),source:hash(original),steps:[]};
  const record=(label,data)=>{
    report.steps.push({label,...data});
    writeFileSync(join(out,'cleanup.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Cleanup',label);
  };
  await resize(1570,990);
  await owner(ctx);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
  await openOffice(file,page(1));
  const id=await activeDocument();
  const docs=host.runtime.tree.startById('mokrew.documents');
  const provider=host.runtime.tree.startById('mokrew.document.pdf').driver;
  const native=host.runtime.tree.startById('mokrew.document.pdf').get(id).native;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read=async()=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content;
  const inspect=async(label,text)=>{
    const {revision,cursor,historyNode,dirty}=await status(),content=await read();
    assert.equal(content.items[0].text,text);
    const data={text,revision,cursor,historyNode,dirty,astRevision:content.revision,documentId:content.documentId,
      disk:hash(readFileSync(source))};
    record(label,data);
    return data;
  };
  const change=async text=>{
    const {revision}=await status(),target=(await read()).items[0].editTarget;
    await tool(ctx,'document_edit',{id,revision,requestId:'cleanup-'+revision,command:{kind:'pdf.replaceText',pageNumber:1,target,text}});
  };
  const visible=async()=>{
    const {revision}=await read();
    await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(revision))),'refresh to selected source');
  };
  await hit('enter editing','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await status()).mode==='edit','editing enabled');
  await inspect('initial','ALPHA 417');
  await change('ALPHA 418');
  await visible();
  const frozen=await inspect('snapshot','ALPHA 418');
  assert.equal(frozen.cursor,1);
  const root=native.ast();
  const dialog='.pdf-clean-copy[open]';
  await hit('protect the document','[role=tab][aria-label="保护"]');
  await hit('choose cleanup','.document-ribbon '+action('生成清理副本'));
  await hit('strip only Title',dialog+' input[name="metadata"][value="Title"]');
  await shot('select-title-only');
  // Hold delivery of the provider result. Keep the document service, its
  // binding guard and the actual compiler unchanged throughout the edit.
  const projectOutput=provider.projection;
  const delivery=Promise.withResolvers();
  let pending;
  provider.projection=async function(key,request,...rest){
    const result=await projectOutput.call(this,key,request,...rest);
    if(key.native===native&&request.view==='clean-copy'){
      pending=result;
      await delivery.promise;
    }
    return result;
  };
  const preview=docs.preview;
  let receipt;
  docs.preview=async function(key,request,...rest){
    const result=await preview.call(this,key,request,...rest);
    if(key===id&&request.view==='clean-copy')receipt=result.pdfOutput;
    return result;
  };
  const exported=join(folder,file.replace('.pdf','-clean.pdf'));
  let live;
  try{
    await hit('generate clean copy',dialog+' '+action('下载 PDF 副本'));
    await until(()=>pending,'compiled copy before delivery',4500).catch(async err=>{
      await shot('missed-cleanup');
      console.log('active',await evaluate('document.body.innerText.slice(-390)'));
      throw err;
    });
    assert.equal(pending.coverage.verified,true);
    assert.equal(pending.origin.revision,frozen.astRevision);
    assert.equal(native.ast(),root);
    assert.equal(existsSync(exported),false);
    await change('ALPHA 419');
    live=await inspect('edit-while-publishing','ALPHA 419');
    assert.equal(live.cursor,2);
    assert.equal(live.disk,report.source);
    assert.notEqual(native.ast(),root);
    delivery.resolve();
    await until(()=>existsSync(exported),'native PDF download');
  }finally{
    delivery.resolve();
    provider.projection=projectOutput;
    docs.preview=preview;
  }
  const bytes=readFileSync(exported);
  assert.equal(hash(bytes),receipt.digest);
  assert.equal(receipt.origin.documentRevision,frozen.revision);
  assert.equal(receipt.origin.ast.revision,frozen.astRevision);
  assert.equal(receipt.origin.ast.documentId,frozen.documentId);
  assert.equal(receipt.purpose,'clean-copy');
  writeFileSync(join(out,'clean.pdf'),bytes);
  record('copy',{receipt});
  assert.deepEqual(await inspect('still-live','ALPHA 419'),live);
  await shot('source-after-download');
  const history=async(label,cursor)=>{
    await visible();
    await hit(label,'.office-quick-actions '+action(label)+':enabled');
    await until(async()=>(await status()).cursor===cursor,'history '+label);
    await visible();
  };
  await history('撤销',1);
  assert.equal((await inspect('undo','ALPHA 418')).historyNode,frozen.historyNode);
  await history('重做',2);
  assert.equal((await inspect('redo','ALPHA 419')).historyNode,live.historyNode);
  await saveDocument();
  writeFileSync(join(out,'latest.pdf'),readFileSync(source));
  await reopenSavedOffice(file,page(1));
  await inspect('reopened-source','ALPHA 419');
  await ctx.toggleMax(false);
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('refresh exports','[role=menuitem][aria-label="刷新"]');
  await hit('show exports','.file-row[aria-label="copies"]');
  await openOffice(file.replace('.pdf','-clean.pdf'),page(1));
  const copy=await inspect('reopened-copy','ALPHA 418');
  assert.equal(copy.dirty,false);
  assert.notEqual(copy.documentId,live.documentId);
  await shot('reopened-clean-copy');
}
