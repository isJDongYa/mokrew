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
import {certification} from './support/certification.mjs';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {writeFileSync,readFileSync} from 'node:fs';
import {out,sample,sha,save,engine,read,parse,compile,setup} from './support/runtime.mjs';
import {environmentBonds} from './support/raster.mjs';

test("The proposed writer matches the bytes of saved, flattened and redacted copies", async () => {
  const {createPdf2DocumentSession:open,openPdf2CertifiedAnnotationSession:certified}=await engine('editing/pdfDocumentSession');
  const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
  const {inspectPdfSignatures:inspect}=await engine('document/pdfSignatureInspection');
  const {createBlankPdfAst}=await engine('../../blank-pdf');
  const build=buildId();
  const choices=[];
  const list=ast=>read(ast,{scope:'text',page:1,lastPage:1},{environmentBonds}).items;

  function preview(ast,purpose,chosen,rejected){
    const pick=plan(ast,undefined,purpose);
    assert.equal(pick.strategy,chosen);
    assert.ok(pick.canCompile);
    const candidates=['incremental','full'].map(mode=>({mode,...plan(ast,mode,purpose)}));
    const other=candidates.find(c=>c.mode!==chosen);
    if(rejected){
      assert.ok(!other.canCompile);
      assert.ok(other.blockers.some(b=>b.code===rejected));
      assert.throws(()=>compile(ast,{mode:other.mode,...(purpose==='remove-content'?{filter:()=>assert.fail('premature filter')}:{})}),
        {code:rejected});
    } else assert.equal(other.canCompile,true);
    return {pick,candidates};
  }
  function output(name,source,decision,bytes){
    const path=join(out,name+'.pdf');
    writeFileSync(path,bytes);
    const stored=readFileSync(path),cold=parse(stored);
    const prefix=source.length>0&&stored.subarray(0,source.length).equals(source);
    const previous=cold.model.xref.revisions[1]?.startOffset;
    assert.equal(prefix,decision.pick.preservePrefix);
    assert.ok(!stored.equals(source));
    assert.deepEqual(cold.model.objectReferences.unresolved,[]);
    if(prefix){
      assert.ok(previous>0);
      assert.equal(previous,decision.pick.previousXref);
      assert.equal(cold.model.xref.revisions.length,parse(source).model.xref.revisions.length+1);
    }else{
      assert.equal(cold.model.xref.revisions.length,1);
      assert.equal(previous,undefined);
    }
    const actual=prefix?'incremental':'full';
    assert.equal(actual,decision.pick.strategy);
    choices.push({name,source:sha(source),actual,previous,bytes:stored.length,output:sha(stored),...decision});
    return cold;
  }
  {
    const name='arch07-R417-6664a25f.pdf',input=sample(name),doc=open(name,input,{environmentBonds});
    const old=doc.ast(),target=list(old)[0].editTarget;
    assert.equal(list(old)[0].text,'ALPHA 417');
    doc.apply({operation:'replaceText',pageNumber:1,target,text:'ALPHA 418'});
    const decision=preview(doc.ast(),'save','incremental');
    assert.equal(list(old)[0].text,'ALPHA 417');
    doc.undo();assert.equal(list(doc.ast())[0].text,'ALPHA 417');
    doc.redo();assert.equal(list(doc.ast())[0].text,'ALPHA 418');
    const final=preview(doc.ast(),'save','incremental');
    assert.deepEqual(final.pick.objects.map(v=>v.key),decision.pick.objects.map(v=>v.key));
    const cold=output('edit',input,final,doc.save());
    assert.equal(list(cold)[0].text,'ALPHA 418');
    assert.deepEqual(sample(name),input);
    doc.close();
  }
  {
    const blank=createBlankPdfAst();
    const decision=preview(blank,'save','full','missing-prefix');
    const cold=output('initial',Buffer.alloc(0),decision,compile(blank));
    assert.equal(cold.model.getPages().length,1);
  }
  {
    const {name,bytes,trust:permission}=certification('annotation');
    const doc=await certified(name,bytes,permission);
    const [before]=(await inspect(doc.ast().model,permission)).entries;
    assert.deepEqual([before.permission,before.integrity,before.trust,before.revision],[3,'valid','trusted',1]);
    doc.apply({operation:'addInkAnnotation',pageNumber:1,inkList:[[89,213,123,234,180,211]],width:2,
      color:[.7,.2,.2],text:'Append check'});
    const decision=preview(doc.ast(),'save','incremental','signature');
    const cold=output('certified',bytes,decision,doc.save());
    const [after]=(await inspect(cold.model,permission)).entries;
    assert.deepEqual([after.integrity,after.trust,after.laterRevisions,after.changeScope.status],
      ['valid','trusted',1,'permitted-annotations']);
    choices.at(-1).coverage={range:after.byteRange,pages:after.changeScope.pages,permission:after.permission,
      revision:after.revision,trust:after.trust,integrity:after.integrity,scope:after.changeScope.status};
    assert.deepEqual(sample(name),bytes);
    doc.close();
  }
  await setup(async ctx=>{
    const name='pdf-ui-ligature-native-hit-20261210.pdf',bytes=sample(name);
    const {id,path}=await ctx.open(name);
    const status=()=>ctx.send('document.status',{id});
    const view=async(view,markIds)=>(await ctx.send('document.preview',{id,view,markIds})).content;
    await ctx.send('document.pdfEdit',{id,revision:(await status()).revision,edit:{
      operation:'addRedactAnnotation',pageNumber:1,x:40,y:112,width:32,height:61,text:'Remove mark'}});
    const ast=()=>ctx.runtime.tree.startById('mokrew.document.pdf').get(id).native.ast();
    const before=await status(),root=ast();
    const decision=preview(root,'remove-content','full','prefix-retained');
    const ids=(await view('text-redaction-options')).marks.map(m=>m.id);
    assert.equal(ids.length,1);
    const plan=await view('redaction-plan',ids);
    const {digest,base64,stage,coverage}=await view('content-redacted-copy',ids);
    assert.equal(stage,'compiled-and-reopened');
    assert.deepEqual(coverage,plan.coverage);
    const cold=output('removed',bytes,decision,Buffer.from(base64,'base64'));
    assert.equal(choices.at(-1).output,digest);
    const source=list(root);
    assert.equal(source[1].text,'fi');
    const pos=rows=>rows.map(t=>[t.text,t.x,t.y]);
    assert.deepEqual(pos(list(cold)),pos([source[0],source[2]]));
    assert.equal(ast(),root);
    assert.deepEqual(await status(),before);
    assert.deepEqual(readFileSync(path),bytes);
  });
  save('decisions',{build,choices});
});
