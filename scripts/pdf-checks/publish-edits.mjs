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
import { spawnSync } from 'node:child_process';
import { readFileSync, writeFileSync, mkdirSync, readdirSync, statSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { installed } from '../document-check.mjs';
import { engine, out, sample, sha, save, parse, read, compile } from './support/runtime.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
const {atomicWrite}=await installed('storage/dist/index.js');
const long='pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf';
const files=[
  ['pdf-01-operations-report.pdf','Operations report'],
  ['pdf-21-scan-adjustments-and-export.pdf','Native manifest SCAN21 / intake sheet'],
  [long,'Parcel 0001'],
];
const text=(ast,page)=>read(ast,{scope:'text',page});

test('First 144 dpi render and text edit agree across processes and repeated opens',()=>{
  const data=[];
  const script=fileURLToPath(new URL('./support/first-paint.mjs',import.meta.url));
  for(const [index,[name,expected]] of files.entries()){
    const source=sha(sample(name));
    const results=[],errors=[];
    for(let i=0;i<5;i++) {
      const dest=join(out,'open-'+index+'-'+i);
      const child=spawnSync(process.execPath,[script,name,expected],{
        timeout:60000,encoding:'utf8',env:{...process.env,MOKREW_CHECKLIST_SAVED:dest},
      });
      if(child.status!==0){
        errors.push({status:child.status,signal:child.signal,reason:child.stderr.slice(0,560)});
        continue;
      }
      const pair=JSON.parse(child.stdout.trim().split('\n').at(-1));
      assert.equal(pair.cold.sha,source);
      if(results.length)assert.deepEqual(pair,results[0]);
      results.push(pair);
    }
    data.push({name,results,errors});
    save('first-page',data);
    assert.equal(sha(sample(name)),source);
  }
  assert.deepEqual(data.flatMap(item=>item.errors),[]);
});

function publish(label,pages,mode) {
  const path=join(out,label);
  mkdirSync(path,{recursive:true});
  const dest=join(path,'document.pdf');
  const bytes=sample(long);
  const doc=open(long,bytes);
  const targets=pages.map(pageNumber=>({operation:'replaceText',pageNumber,
    target:text(doc.ast(),pageNumber).items[0].editTarget,text:'Parcel '+(pageNumber+5000)}));
  const original=doc.ast();
  const edit=doc.apply(targets.length===1?targets[0]:{operation:'batch',edits:targets});
  assert.ok(edit.changed);
  const ast=doc.ast();
  assert.notEqual(ast.model,original.model);
  assert.equal(ast.model.objects,original.model.objects);
  assert.equal(ast.model.objectReferences,original.model.objectReferences);
  assert.equal(ast.pages,original.pages);
  assert.throws(()=>ast.model.objects.clear(),/read-only/);
  assert.equal(ast.contentStreams.size,pages.length);
  assert.equal(original.contentStreams.size,0);
  assert.notEqual(text(original,pages[0]).items[0].text,targets[0].text);
  const target=plan(ast,mode);
  assert.ok(target.canCompile);
  const encoded=compile(ast,{mode});
  if (mode==='incremental') assert.ok(encoded.subarray(0,bytes.length).equals(bytes));
  else assert.equal(target.preservePrefix,false);
  let tempBytes=0;
  const inspect=()=>{
    const files=readdirSync(path).filter(file=>file.endsWith('.tmp'));
    assert.equal(files.length,1);
    tempBytes=statSync(join(path,files[0])).size;
    assert.equal(tempBytes,encoded.length);
  };
  writeFileSync(dest,bytes);
  const stop=new AbortController();
  assert.throws(()=>atomicWrite(dest,encoded,0o600,()=>{
    inspect();
    stop.abort();
    stop.signal.throwIfAborted();
  }),{name:'AbortError'});
  assert.deepEqual(readdirSync(path),['document.pdf']);
  assert.deepEqual(readFileSync(dest),bytes);
  atomicWrite(dest,encoded,0o600,inspect);
  assert.deepEqual(readdirSync(path),['document.pdf']);
  const back=readFileSync(dest);
  assert.deepEqual(back,encoded);
  const a=parse(back,{repairPageTree:false});
  assert.equal(a.pages.length,1000);
  assert.equal(a.model.objectReferences.unresolved.length,0);
  assert.equal(a.model.xref.revisions.length,mode==='incremental'?2:1);
  for(const target of targets) assert.equal(text(a,target.pageNumber).items[0].text,target.text);
  for(const page of [1,500,1000]) assert.equal(text(a,page).items[0].text,'Parcel '+String(page).padStart(4,'0'));
  doc.undo();
  assert.equal(text(doc.ast(),pages[0]).items[0].text,'Parcel '+String(pages[0]).padStart(4,'0'));
  doc.redo();
  assert.equal(text(doc.ast(),pages[0]).items[0].text,targets[0].text);
  doc.close();
  assert.equal(sha(sample(long)),sha(bytes));
  return {pages:a.pages.length,edited:pages.length,objects:a.objectNodes.size,
    planned:target.objects.length,read:bytes.length,written:encoded.length,readBack:back.length,
    stagedAtCancel:tempBytes,sha:sha(back)};
}

test('Single edit, batch and rewrite survive cancelled publish, retry and reopen',()=>{
  const twenty=Array.from({length:20},(_,i)=>25+i*50);
  const report=[];
  for(const [name,pages,mode] of [['one',[731],'incremental'],['many',twenty,'incremental'],['rewrite',twenty,'full']]){
    const samples=[];
    for(let n=1;n<=5;n++)samples.push(publish(name,pages,mode));
    report.push({name,pages,mode,samples});
    save('published-edits',report);
  }
});
