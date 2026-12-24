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
import {test} from 'node:test';
import {buildId} from '../document-check.mjs';
import {desktopOutputs} from './support/desktop-outputs.mjs';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {engine,compile,parse,read,out,save,sample,sha,setup} from './support/runtime.mjs';

test("Page extraction and presentation copies compile independent snapshots from the current AST", async () => {
  const {selectPdfCopyPages:select}=await engine('editing/pdfPageCopy');
  const {applyPdfDocumentAstMutation:mutate}=await engine('document/pdfDocumentAst');
  const {previewPdfDocumentAstCommand:preview}=await engine('editing/pdfDocumentSession');
  const prepared=readFileSync(join(desktopOutputs('organizedCopy'),'prepared.pdf'));
  const source=parse(prepared);
  const list=ast=>read(ast,{scope:'overview'}).pages.map(p=>p.label);
  const build=buildId();
  const audit={build,prepared:sha(prepared),blocked:[],copies:[]};
  for(const pages of [[3,1],[3],[1,3],[3,2,1]]){
    const copy=select(source,pages);
    const bytes=compile(copy,{mode:'full',preservePageTree:false});
    const cold=parse(bytes);
    assert.deepEqual(cold.model.objectReferences.unresolved,[]);
    assert.deepEqual(list(cold),pages.map(n=>'SHEET-'+(6+n)));
    assert.deepEqual(list(source),['SHEET-7','SHEET-8','SHEET-9']);
    const fields=read(cold,{scope:'fields'}).items.map(f=>[f.name,f.widgets[0].pageNumber]).sort();
    const expected=[['Kept',pages.indexOf(3)+1]];
    if(pages.includes(2))expected.push(['Removed',pages.indexOf(2)+1]);
    assert.deepEqual(fields,expected);
    assert.equal(read(cold,{scope:'outline'}).items[0].pageNumber,pages.indexOf(3)+1);
    const name='pages-'+pages.join('-')+'.pdf';
    writeFileSync(join(out,name),bytes);
    audit.copies.push({pages,name,fields,digest:sha(bytes)});
  }
  function deny(label,ast,perform,reason){
    const before=sha(compile(ast));
    assert.throws(perform,error=>{
      audit.blocked.push({label,reason:error.message});
      return reason.test(error.message);
    });
    assert.equal(sha(compile(ast)),before);
  }
  deny('omit-bookmark-target',source,()=>select(source,[1,2]),/引用|referenced/);
  deny('repeated-page',source,()=>select(source,[1,1]),/duplicate/);
  deny('in-place-delete',source,()=>preview(source,{kind:'pdf.deletePage',pageNumber:2}),/引用|referenced/);
  const [first,second]=source.model.getPages();
  const [square,widget]=second.dict.entries.Annots;
  for(const ref of [square,widget]){
    const shared=mutate(source,{objects:[{ref:first.pageRef,value:{kind:'dict',
      entries:{...first.dict.entries,Annots:[...first.dict.entries.Annots,ref]}}}]});
    deny('shared-'+ref.objectNumber,shared,()=>select(shared,[1,3]),/共享/);
    const anchored=mutate(source,{objects:[{ref:source.model.trailer.entries.Root,value:{kind:'dict',
      entries:{...source.model.catalog.entries,CustomReference:ref}}}]});
    deny('reachable-'+ref.objectNumber,anchored,()=>select(anchored,[1,3]),/仍被引用|引用/);
  }
  assert.deepEqual(compile(source),prepared);
  await setup(async ctx=>{
    const name='arch07-R417-6664a25f.pdf',bytes=sample(name);
    const provider=ctx.runtime.tree.startById('mokrew.document.pdf'),id='copy-input';
    await provider.open({name,bytes,id,history:[],cursor:0,cleanCursor:0});
    try{
      const native=provider.get(id).native;
      const first=ast=>read(ast,{scope:'text',page:1}).items[0];
      const change=text=>provider.apply(id,{kind:'pdf.replaceText',pageNumber:1,target:first(native.ast()).editTarget,text});
      const request={view:'clean-copy',metadataKeys:['Title'],scopes:[],attachmentIds:[],xmp:false};
      change('ALPHA 418');
      const frozen=native.ast();
      const pending=provider.project(id,request);
      // Do not yield to any continuation of the projection before committing.
      change('ALPHA 419');
      const active=native.ast();
      assert.ok(active!==frozen&&first(active).text==='ALPHA 419');
      const result=await pending;
      assert.equal(native.ast(),active);
      const copy=Buffer.from(result.base64,'base64');
      assert.equal(result.origin.revision,frozen.revision);
      assert.equal(result.digest,sha(copy));
      assert.equal(first(parse(copy)).text,'ALPHA 418');
      writeFileSync(join(out,'before-resume.pdf'),copy);
      const cancel=new AbortController();
      const cancelled=provider.project(id,request,cancel.signal);
      cancel.abort();
      await assert.rejects(cancelled,{name:'AbortError'});
      assert.equal(native.ast(),active);
      assert.equal(native.cursor,2);
      assert.equal(first(frozen).text,'ALPHA 418');
      assert.deepEqual(bytes,sample(name));
      audit.concurrent={frozen:frozen.revision,active:active.revision,delivered:result.origin,
        digest:result.digest,unchangedSource:sha(bytes),cancelled:true};
    }finally{provider.close(id)}
  });
  save('branches',audit);
});
