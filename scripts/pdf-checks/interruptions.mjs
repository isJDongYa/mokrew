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
import { installed, packageFile } from '../document-check.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdirSync,rmSync,writeFileSync,readdirSync,mkdtempSync,readFileSync,renameSync,existsSync} from 'node:fs';
import {join} from 'node:path';
import {spawn,execFileSync} from 'node:child_process';
import {out,engine,parse,read,compile,sha,save,sample,setup} from './support/runtime.mjs';

const helper=process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
const vector='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const font='pdf-60-native-cid-vertical-and-cff-fonts.pdf';
const image='pdf-57-canal-shared-image-occurrences.pdf';
const {createPdfPreviewDocumentSourceFromAst:view}=await engine('pdfEngine');
const {applyPdfDocumentAstMutation:patch}=await engine('document/pdfDocumentAst');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {pdfFastWebCopy}=await installed('growth.document.pdf/dist/fast-web-copy.js');

const text=(a)=>read(a,{scope:'text',page:1}).items[0];
function replace(a,word) {
  return {operation:'replaceText',pageNumber:1,text:word,target:text(a).editTarget};
}
function nextDocument(label) {
  const doc=open(vector,sample(vector));
  const base=doc.ast();
  doc.apply(replace(base,'OK'));
  doc.undo();
  assert.equal(doc.ast(),base);
  doc.redo();
  const path=join(out,'recovered-'+label+'.pdf');
  writeFileSync(path,doc.serialize());
  doc.close();
  const reopened=open(vector,readFileSync(path));
  assert.equal(text(reopened.ast()).text,'OK');
  execFileSync(helper,['--check',path]);
  reopened.close();
  return sha(readFileSync(path));
}

test('PDF-K-219 isolated font, image, decoded memory and cancellation failures do not poison active or subsequent revisions',async()=>{
  const report=[];
  for(const [file,stage,number,id,method] of [
    [font,'font',20,'pdf-font:18:0:Type1C','readFontResourceBuffer'],
    [image,'image',7,'pdf-image:7:0:1:Shared','readImageResourceBuffer'],
  ]) {
    const bytes=sample(file),base=parse(bytes),original=view(file,base);
    const entry=base.model.objects.get(number+' 0').value;
    const ref={kind:'ref',objectNumber:number,generationNumber:0};
    const partial=patch(base,{objects:[{ref,value:{...entry,data:entry.data.subarray(0,2)}}]});
    const bad=compile(partial),path=join(out,stage+'-truncated.pdf');
    writeFileSync(path,bad);
    const isolated=parse(readFileSync(path)),fault=view(file,isolated);
    const expected=await original[method](id);
    for(const attempt of [1,2]){
      await assert.rejects(fault[method](id),e=>{
        const item={file,stage:e.stage,resourceId:e.resourceId,code:e.code,recovery:e.recovery,message:e.message,
          attempt,bytes:sha(bad),object:number};
        assert.deepEqual([item.stage,item.resourceId,item.code,item.recovery],[stage,id,'PDF_RESOURCE_DECODE','retry-resource']);
        report.push(item);return true;
      });
      assert.equal(fault.resourceUsage()[stage+'s'].entries,0);
    }
    if(stage==='font')assert.ok((await fault.readFontResourceBuffer('pdf-font:15:0:OpenType')).buffer.length>10);
    assert.deepEqual(compile(isolated),bad);
    assert.deepEqual(compile(base),bytes);
    original.clearResources();
    assert.equal(sha((await original[method](id)).buffer),sha(expected.buffer));
    report.at(-1).next=nextDocument(stage);
  }
  const hybrid='pdf-37-hybrid-reference-and-filter-pipeline.pdf';
  const stream=sample(hybrid);
  for(const point of ['budget','cancel']){
    const abort=new AbortController();
    let calls=0;
    const options=point==='budget'?{parseLimits:{decodedBytes:50}}:{signal:{throwIfAborted(){
      if(++calls>=8)abort.abort();
      abort.signal.throwIfAborted();
    }}};
    assert.throws(()=>parse(stream,options),e=>{
      assert.equal(e.code,point==='budget'?'PDF_PARSE_LIMIT':'PDF_PARSE_CANCELLED');
      assert.ok(e.stage && e.at);
      report.push({file:hybrid,point,code:e.code,stage:e.stage,at:e.at,metric:e.metric,limit:e.limit,used:e.count});
      return true;
    });
    assert.deepEqual(compile(parse(stream)),stream);
    report.at(-1).next=nextDocument(point);
  }
  save('resources',report);
});

test('PDF-K-219 terminated helper emits no partial file, failed work can be retried from the same committed AST',async()=>{
  const source=sample(vector),doc=open(vector,source),base=doc.ast();
  doc.apply(replace(base,'NEW'));
  const active=doc.ast(),bytes=doc.serialize(),signal=new AbortController().signal;
  const root=mkdtempSync(join(out,'helper-'));
  const files={mkdirSync,rmSync,atomicWrite:(file,raw)=>writeFileSync(file,raw,{flag:'wx'})};
  let jobs=0,child;
  const programs={resolveProgram:async()=>({path:helper,version:'12.4.2',source:'runtime'}),
    track:()=>{jobs++;return ()=>jobs--;}};
  const interrupted=pdfFastWebCopy(files,(_command,_args,options)=>{
    child=spawn(process.execPath,['-e',"process.stdout.write('%PDF-1.7\\n',()=>process.kill(process.pid,'SIGTERM'));"],options);
    return child;
  },programs,root);
  let diagnostic;
  await assert.rejects(interrupted.copy(active,signal),error=>{
    const {code,stage,helper,exitCode,termination,recovery,message}=error;
    diagnostic={code,stage,helper,exitCode,termination,recovery,message,pid:child.pid};
    return code==='PDF_HELPER_FAILED' && recovery==='retry-copy' && termination==='SIGTERM' && stage==='check-linearization';
  });
  assert.deepEqual(readdirSync(root),[]);
  assert.equal(jobs,0);
  assert.equal(doc.ast(),active);
  assert.deepEqual(doc.serialize(),bytes);
  const output=await pdfFastWebCopy(files,spawn,programs,root).copy(active,signal);
  const linearized=Buffer.from(output.base64,'base64');
  const path=join(out,'retry-web.pdf');
  writeFileSync(path,linearized);
  execFileSync(helper,['--check-linearization',path]);
  assert.equal(text(parse(readFileSync(path))).text,'NEW');
  assert.equal(doc.ast(),active);
  assert.deepEqual(doc.serialize(),bytes);
  assert.equal(jobs,0);
  assert.deepEqual(readdirSync(root),[]);
  rmSync(root,{recursive:true});
  doc.undo();
  assert.equal(doc.ast(),base);
  doc.redo();
  assert.deepEqual(doc.serialize(),bytes);
  doc.close();
  save('helper',{vector,original:sha(source),active:sha(bytes),diagnostic,retried:sha(linearized),next:nextDocument('helper')});
});

test('PDF-K-219 a missing path cannot turn an in-memory edit into an unsolicited new file',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(vector);
  const version=await ctx.send('document.status',{id});
  const lines=async()=>ctx.query(id,'text',{page:1});
  const target=(await lines()).items[0].editTarget;
  await ctx.tool('document_edit',{id,revision:version.revision,edit:{operation:'replaceText',pageNumber:1,target,text:'OK'}});
  const edited=await ctx.send('document.status',{id});
  const prior=await lines();
  renameSync(path,path+'.moved');
  let message;
  try{
    await assert.rejects(ctx.send('document.save',{id}),e=>{message=e.message;return Boolean(message);});
    assert.equal(existsSync(path),false);
    assert.deepEqual(readFileSync(path+'.moved'),sample(vector));
  } finally {renameSync(path+'.moved',path);}
  assert.deepEqual((await lines()).items,prior.items);
  assert.equal((await ctx.send('document.status',{id})).revision,edited.revision);
  await ctx.send('document.save',{id});
  const saved=readFileSync(path);
  await ctx.send('document.discard',{id});
  assert.equal(text(parse(saved)).text,'OK');
  writeFileSync(join(out,'restored.pdf'),saved);
  save('absent',{vector,message,revision:edited.revision,output:sha(saved),next:nextDocument('absent')});
}));
