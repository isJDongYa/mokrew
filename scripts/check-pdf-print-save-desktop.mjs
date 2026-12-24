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
import {existsSync,mkdirSync,readFileSync,renameSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {owner,tool,page,stage,action} from './check-pdf-core-metrics-desktop.mjs';

const file='arch07-R417-6664a25f.pdf';
export const printSaveFixtures=[file];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export async function checkPrintSave(ctx){
  const {tree,project,savedChecklistSamples:out,call,activeDocument,host,openOffice,resize,hit,until,ui,
    evaluate,shot,reopenSavedOffice}=ctx;
  const folder=join(project,'pdf-print'),source=join(project,file),original=readFileSync(source);
  const printed=join(folder,file.replace('.pdf','-print.pdf'));
  mkdirSync(folder,{recursive:true});
  const report={file,build:hash(readFileSync(join(tree,'tree-lock.json'))),source:hash(original),steps:[]};
  const record=(label,data)=>{
    report.steps.push({label,...data});
    writeFileSync(join(out,'print-save.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Print',label);
  };
  await resize(1550,970);
  await owner(ctx);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
  await openOffice(file,page(1));
  const id=await activeDocument();
  const docs=host.runtime.tree.startById('mokrew.documents');
  const format=host.runtime.tree.startById('mokrew.document.pdf');
  const dialog='dialog.pdf-print-preview[open]';
  const toolbar=label=>hit(label,dialog+' .panel-toolbar '+action(label)+':enabled');
  const status=()=>host.runtime.dispatch('document.status',{id});
  const read=async()=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content;
  const snapshot=async()=>{
    const {revision,cursor,historyNode,dirty}=await status(),content=await read();
    assert.equal(docs.get(id).path,source);
    return {revision,cursor,historyNode,dirty,disk:hash(readFileSync(source)),text:content.items[0].text,
      documentId:content.documentId,astRevision:content.revision};
  };
  const preview=docs.preview,publish=format.publications.set;
  let origin,save;
  docs.preview=async function(key,request,...rest){
    const result=await preview.call(this,key,request,...rest);
    if(key===id&&request.print===true&&result.pdfOutput)origin=result.pdfOutput;
    return result;
  };
  format.publications.set=function(live,receipt){
    if(live===format.get(id))save={saveId:receipt.saveId,digest:receipt.digest,revision:live.native.ast().revision};
    return publish.call(this,live,receipt);
  };
  const show=async()=>{
    origin=undefined;
    await hit('preview actual pages','.document-reading-controls:not([hidden]) '+action('打印预览'));
    await until(()=>evaluate('Boolean('+ui(dialog+' '+action('导出打印版 PDF')+':enabled')+') && Boolean('+
      ui(dialog+' [data-pdf-print-page="1"] img')+'?.naturalWidth)'),'pages ready for printing');
    assert.equal(origin.layers,'Print');
    return origin;
  };
  const output=async label=>{
    await until(()=>existsSync(printed)&&readFileSync(printed).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),'completed PDF export',30000);
    const dest=join(out,label+'.pdf');
    renameSync(printed,dest);
    const result={digest:hash(readFileSync(dest)),length:readFileSync(dest).length,projection:origin};
    record(label,result);
    await toolbar('关闭');
    return result;
  };
  try{
    const initial=await snapshot();
    record('initial',initial);
    await show();
    await toolbar('导出打印版 PDF');
    await output('baseline');
    assert.deepEqual(await snapshot(),initial);
    await hit('enter editor','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','editing');
    const target=(await read()).items[0].editTarget;
    await tool(ctx,'document_edit',{id,revision:(await status()).revision,requestId:'print-revision',
      command:{kind:'pdf.replaceText',pageNumber:1,target,text:'ALPHA 418'}});
    const before=await snapshot();
    await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(before.astRevision))),'updated title');
    await hit('reading with unsaved text','button.document-mode[aria-label="只读"]');
    await until(async()=>(await status()).mode!=='edit','print the unsaved revision');
    const active=await snapshot();
    record('unsaved',active);
    const request=await show();
    assert.equal(request.origin.ast.revision,active.astRevision);
    assert.equal(request.origin.documentRevision,active.revision);
    assert.equal(request.origin.kind,'active');
    await shot('before-simultaneous-save');
    // Keep the real image decoder. Delay only its completion notification
    // for the print surface, after mounting and before the native encoder.
    await evaluate('(()=>{const original=HTMLImageElement.prototype.decode;const gate=Promise.withResolvers();'+
      'window.printGate={waiting:false,release:()=>{HTMLImageElement.prototype.decode=original;gate.resolve()}};'+
      'HTMLImageElement.prototype.decode=async function(){await original.call(this);if(this.closest(".pdf-print-export")){'+
      'window.printGate.waiting=true;await gate.promise}};})()');
    await toolbar('导出打印版 PDF');
    await until(()=>evaluate('window.printGate.waiting'),'actual print sheet pending');
    assert.equal(existsSync(printed),false);
    assert.equal(save,undefined);
    await host.runtime.dispatch('document.save',{id});
    const written=await snapshot();
    record('saved-while-printing',{...written,save});
    assert.equal(written.dirty,false);
    assert.equal(written.disk,save.digest);
    assert.ok(save.saveId);
    assert.equal(save.revision,active.astRevision);
    assert.equal(written.historyNode,active.historyNode);
    assert.equal(written.cursor,1);
    assert.equal(existsSync(printed),false);
    writeFileSync(join(out,'ordinary.pdf'),readFileSync(source));
    await evaluate('window.printGate.release()');
    const actual=await output('independent');
    assert.notEqual(actual.digest,save.digest);
    assert.deepEqual(await snapshot(),written);
    await hit('edit after print','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','editor active after closing print');
    for(const [label,cursor,text] of [['撤销',0,'ALPHA 417'],['重做',1,'ALPHA 418']]){
      const revision=(await snapshot()).astRevision;
      await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(revision))),
        'paper displays current revision before '+label);
      await hit(label,'.office-quick-actions '+action(label)+':enabled');
      await until(async()=>(await status()).cursor===cursor,label+' after print');
      assert.equal((await read()).items[0].text,text);
      record(label,await snapshot());
    }
    assert.equal((await status()).dirty,false);
    await reopenSavedOffice(file,page(1));
    const current=(await read()).items[0].text;
    assert.equal(current,'ALPHA 418');
    record('cold',{current,sha:hash(readFileSync(source))});
  }finally{
    await evaluate('window.printGate?.release()');
    docs.preview=preview;
    delete format.publications.set;
  }
}
