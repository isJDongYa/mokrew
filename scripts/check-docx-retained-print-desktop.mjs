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
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';
import {collectDownloads} from './check-docx-theme-print-desktop.mjs';

export const printFiles=['docx-04-multilingual-formatting.docx'];
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const paragraph='word:para:A6290301',original='Print copy 417',updated='Print copy 4172';
const surface='.document-body .office-page[data-document-page]';

export async function checkPrintLifetime(ctx){
  const {activeDocument,host,ui,evaluate,until,shot,passed,mouseClick,savedChecklistSamples:out,reopenSavedOffice}=ctx;
  const name=printFiles[0];
  const {test,d,start,capture,reopen}=sample(ctx,name,'retained-print');
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,
    '<w:body><w:p w14:paraId="A6290301"><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>'+original+'</w:t></w:r></w:p>'+
    '<w:sectPr><w:pgSz w:w="8640" w:h="5760"/><w:pgMar w:top="720" w:left="720" w:bottom="720" w:right="720"/></w:sectPr></w:body>'));
  await start();
  const inspect=async(label,text,info={})=>{
    await until(()=>evaluate(ui(surface+' p[data-paragraph="'+paragraph+'"]')+'?.textContent==='+JSON.stringify(text)),'paint '+label);
    const value=await test.read({scope:'paragraph',id:paragraph});
    assert.equal(value.text,text);
    await capture(label,{text,...info});
  };
  await inspect('initial',original);
  await test.edit({kind:'word.editTextSelection',paragraphId:paragraph,startOffset:original.length,endOffset:original.length,text:'2'});
  await inspect('edited',updated);
  await d.history('撤销');await inspect('undo',original);
  await d.history('重做');await inspect('redo',updated);
  await reopen();
  await inspect('saved',updated);
  await mouseClick('button.document-mode[aria-label="编辑"]');
  const button='.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]';
  await d.observe(button);
  const owner=host.runtime.tree.startById('mokrew.documents');
  const provider=host.runtime.tree.startById('mokrew.document.docx');
  const {rasterizer}=owner;
  const service=rasterizer();
  const id=await activeDocument(),before=await d.status(),binding=provider.get(id);
  const report={id,revision:before.revision,binding:before.binding,events:[],jobs:[]};
  const trace=label=>{
    report.events.push(label);
    test.report('print-jobs',report);
    console.log('print',label);
  };
  const gate=Promise.withResolvers();
  let request,active=0;
  const late=[];
  owner.rasterizer=()=>({
    async rasterPrintedPdf(bytes,plan,signal) {
      const job={sequence:report.jobs.length,input:sha(bytes),pages:plan.length};
      report.jobs.push(job);
      active++;
      trace('accepted-'+job.sequence);
      try {
        // Hold only the asynchronous device boundary. The real rasterizer receives its original inputs and signal.
        await gate.promise;
        assert.equal(sha(bytes),job.input);
        const images=await service.rasterPrintedPdf(bytes,plan,signal);
        job.images=images.map(p=>({label:p.label,sha:sha(Buffer.from(p.base64,'base64'))}));
        return images;
      } catch(error) {
        job.error=error.name;
        throw error;
      } finally {
        active--;
        trace('released-'+job.sequence);
      }
    },
  });
  try {
    await evaluate('('+collectDownloads.toString()+')()');
    await evaluate(`(() => {
      const original = window.fetch;
      window.fetch = function(url, options) {
        if (typeof options?.body === 'string') {
          let input;
          try { input = JSON.parse(options.body) } catch {}
          if (input?.args?.view === 'word-print-pdf') {
            const { base64, plan } = input.args;
            window.printRequest = { base64, plan };
          }
        }
        return original.call(this, url, options);
      };
      window.stopPrintCapture = () => { window.fetch = original; delete window.printRequest; delete window.stopPrintCapture; };
    })()`);
    try {
      await mouseClick(button);
      const print='dialog.word-print-preview[open] [data-word-print-export-pdf]:enabled';
      await d.observe(print);
      await shot('retained-print-preview');
      await mouseClick(print);
      await until(()=>evaluate('typeof window.docxThemePdf==="string"'),'capture the actual print PDF');
      const pdf=Buffer.from(await evaluate('window.docxThemePdf'),'base64');
      assert.equal(pdf.subarray(0,5).toString(),'%PDF-');
      request=await evaluate('window.printRequest');
      assert.equal(request.plan.length,1);
      report.pdf=sha(pdf);report.plan=request.plan;
      writeFileSync(join(out,'printed.pdf'),pdf);
      trace('printed');
    } finally { await evaluate('window.stopPrintCapture();window.docxFinishTheme()'); }
    if(await evaluate('Boolean(document.querySelector("dialog.word-print-preview[open]"))')){
      await mouseClick('dialog.word-print-preview[open] button[aria-label="关闭"]');
    }
    const args={id,revision:before.revision,view:'word-print-images',...request};
    const cancel=new AbortController();
    const finished=host.runtime.dispatch('document.preview',args);
    await until(()=>active===1,'accept first print');
    const cancelled=host.runtime.dispatch('document.preview',args,cancel.signal).then(()=>assert.fail('cancelled print returned output'),error=>error);
    await until(()=>active===2,'accept second print');
    assert.equal(provider.get(id),binding);
    await reopenSavedOffice(name,surface);
    const current=await d.status();
    assert.notEqual(current.id,id);
    assert.throws(()=>provider.get(id));
    assert.ok(!owner.engines.has(id));
    assert.equal(owner.sessions.generation(id),undefined);
    assert.equal(active,2);
    report.reopened=current.id;
    trace('released-last-view');
    const originalGet=provider.get;
    provider.get=function(key,...args){
      if(key===id)late.push('get');
      return originalGet.call(this,key,...args);
    };
    try {
      cancel.abort();
      trace('cancel');
      gate.resolve();
      const [result,aborted]=await Promise.all([finished,cancelled]);
      assert.equal(aborted.name,'AbortError');
      assert.equal(report.jobs[1].error,'AbortError');
      assert.equal(result.document.id,id);
      assert.equal(result.document.revision,before.revision);
      const [image]=result.content.images;
      assert.equal(result.content.images.length,1);
      const bytes=Buffer.from(image.base64,'base64');
      assert.equal(bytes.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
      assert.equal(sha(bytes),report.jobs[0].images[0].sha);
      writeFileSync(join(out,'printed.png'),bytes);
      assert.equal(active,0);
      assert.deepEqual(late,[]);
      assert.equal((await d.status()).revision,current.revision);
      assert.equal(owner.sessions.generation(id),undefined);
      report.retained=active;report.late=late;
      trace('verified');
    } finally {provider.get=originalGet;}
    await inspect('cold',updated,{released:id,opened:current.id});
    await shot('retained-print-reopened');
    passed('DOCX-07-SV-07');
  } finally {gate.resolve();owner.rasterizer=rasterizer;}
}
