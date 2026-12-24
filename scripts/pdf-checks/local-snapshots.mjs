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
import test from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {copyFileSync,existsSync,mkdirSync,readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { verifier, out, sample, save, setup, sha } from './support/runtime.mjs';
import {fixture} from './support/commands.mjs';

function independent(path){
  return JSON.parse(execFileSync(verifier,['-c',`
from pathlib import Path
import sys,json
f=Path(sys.argv[1])
if f.suffix=='.docx':
 from docx import Document
 d=Document(f)
 print(json.dumps([p.text for p in d.paragraphs]))
else:
 from pptx import Presentation
 d=Presentation(f)
 print(json.dumps([' '.join(s.text for s in slide.shapes if s.has_text_frame) for slide in d.slides]))
`,path],{encoding:'utf8'}));
}
const command=(revision,path,pages=[1])=>{
  const format=path.split('.').pop();
  return {path,pages,format,revision,copy:'pdf-office-conversion',pdfLayout:format==='pptx'?'editable':'flow'};
};
const retained=(path,name)=>{
  copyFileSync(path,join(out,name));
  return sha(readFileSync(path));
};

test('PDF-K-LOCAL-004 retain the selected unsaved tree when the user edits during export',()=>setup(async ctx=>{
  const name=fixture('A'),source=sha(sample(name));
  let {id,path}=await ctx.open(name);
  const rows=async()=>(await ctx.query(id,'text',{page:1})).items;
  const status=()=>ctx.send('document.status',{id});
  const change=async (old,text)=>{
    const {editTarget}= (await rows()).find(r=>r.text===old);
    await ctx.send('document.pdfEdit',{id,revision:(await status()).revision,edit:{operation:'replaceText',pageNumber:1,target:editTarget,text}});
  };
  const missing=join(ctx.project,'late.docx');
  const result=join(ctx.project,'captured.docx');
  await change('BOLD ','RED ');
  const first=await status();
  const before=await ctx.query(id,'text',{page:1});
  const service=ctx.runtime.tree.startById('mokrew.documents');
  const convert=service.convertPdfOffice;
  let second;
  service.convertPdfOffice=async function(entry,reader,...args){
    assert.equal(reader.origin.ast.revision,before.revision);
    assert.equal(reader.origin.ast.documentId,before.documentId);
    await change('RED ','SEA ');
    second=await status();
    return convert.call(this,entry,reader,...args);
  };
  let receipt;
  try { receipt=await ctx.send('document.save',{id,...command(first.revision,result)}) }
  finally { service.convertPdfOffice=convert }
  assert.equal(first.dirty,true);
  assert.equal(second.dirty,true);
  assert.equal(second.cursor,first.cursor+1);
  assert.deepEqual(await status(),second);
  assert.deepEqual(receipt.pdfOutput.pages,[1]);
  assert.equal(receipt.pdfOutput.id,id);
  assert.equal(receipt.pdfOutput.path,result);
  assert.equal(receipt.pdfOutput.origin.documentRevision,first.revision);
  const independentRead=independent(result);
  const text=independentRead.join(' ');
  assert.match(text,/RED/u);assert.doesNotMatch(text,/SEA|BOLD/u);
  assert.ok((await rows()).some(r=>r.text==='SEA '));
  assert.equal(sha(readFileSync(path)),source);
  await assert.rejects(ctx.send('document.save',{id,...command(first.revision,missing)}),/已修改|已更改|版本/u);
  await assert.rejects(ctx.send('document.preview',{id,view:'pdf-output-origin',captureOffice:true}),/仅供/);
  assert.ok(!existsSync(missing));
  for (const [direction,word] of [['undo','RED '],['undo','BOLD '],['redo','RED '],['redo','SEA ']]) {
    await ctx.send('document.command',{id,direction});
    assert.ok((await rows()).some(r=>r.text===word));
  }
  const docx=retained(result,'selected.docx');
  await ctx.send('document.save',{id,revision:(await status()).revision});
  await ctx.send('document.discard',{id});
  id=(await ctx.send('document.open',{path,editor:true})).id;
  assert.ok((await rows()).some(r=>r.text==='SEA '));
  assert.equal(sha(readFileSync(result)),docx);
  save('K-LOCAL-004',{name,source,docx,origin:receipt.pdfOutput.origin,selectedRevision:first.revision,currentRevision:second.revision,
    dirty:second.dirty,independentRead,reopened:retained(path,'current.pdf')});
}));

test('PDF-K-LOCAL-005 distinct same-name sources can fill different page and format plans',()=>setup(async ctx=>{
  const names=[fixture(88),fixture(82)];
  const jobs=[];
  for(const [index,folder] of ['east','west'].entries()) {
    const dir=join(ctx.project,folder);
    mkdirSync(dir);
    const path=join(dir,'chart.pdf');
    writeFileSync(path,sample(names[index]));
    const {id}=await ctx.send('document.open',{path,editor:true});
    const {revision}=await ctx.send('document.status',{id});
    const choice=command(revision,join(dir,index?'result.pptx':'result.docx'),[index+1]);
    assert.equal((await ctx.send('document.save',{id,...choice,inspect:true})).version,undefined);
    jobs.push({id,path,choice});
  }
  assert.notEqual(jobs[0].id,jobs[1].id);
  const outputs=await Promise.all(jobs.map(({id,choice})=>ctx.send('document.save',{id,...choice})));
  const reports=[];
  for(const [i,{id,path,choice}] of jobs.entries()){
    const {pdfOutput:proof}=outputs[i];
    assert.equal(proof.origin.documentRevision,choice.revision);
    assert.deepEqual([proof.id,proof.pages,proof.format,proof.path],[id,choice.pages,choice.format,choice.path]);
    const content=independent(choice.path);
    if(i)assert.deepEqual(content.map(s=>s.trim()),['Harbor south landscape']);
    else {
      assert.equal(content[0],'Harbor operations');
      assert.doesNotMatch(content.join(' '),/Harbor south/);
    }
    const source=sha(sample(names[i]));
    assert.equal(sha(readFileSync(path)),source);
    reports.push({id,name:names[i],source,origin:proof.origin,pages:proof.pages,format:proof.format,folder:i?'west':'east',
      digest:retained(choice.path,'K-LOCAL-005.'+proof.format),content});
  }
  assert.notEqual(reports[0].origin.ast.documentId,reports[1].origin.ast.documentId);
  save('K-LOCAL-005',reports);
}));

test('PDF-K-LOCAL-006 cancel between fsync and publication without losing an earlier success',()=>setup(async ctx=>{
  const service=ctx.runtime.tree.startById('mokrew.documents'),files=service.files;
  const name=fixture(88),source=sha(sample(name)),{id,path}=await ctx.open(name);
  const state=()=>ctx.send('document.status',{id});
  const first=(await ctx.query(id,'text',{page:1})).items[0];
  await ctx.send('document.pdfEdit',{id,revision:(await state()).revision,edit:{operation:'replaceText',pageNumber:1,
    text:'Harbor inspection',target:first.editTarget}});
  const before=await state();
  const ok=join(ctx.project,'completed.docx');
  const pending=join(ctx.project,'pending.docx');
  await ctx.send('document.save',{id,...command(before.revision,ok)});
  const list=()=>readdirSync(ctx.project).sort();
  const filesBefore=list();
  const abort=new AbortController();
  let staged;
  service.files=Object.create(files,{atomicWriteNew:{value(target,bytes,mode,guard){
    if(target!==pending) return files.atomicWriteNew(target,bytes,mode,guard);
    return files.atomicWriteNew(target,bytes,mode,temp=>{
      staged=sha(readFileSync(temp));assert.equal(staged,sha(bytes));
      assert.equal(existsSync(pending),false);
      abort.abort();
      guard?.(temp);
    });
  }}});
  try {
    await assert.rejects(service.savePdfConversion(id,pending,{...command(before.revision,pending,[2]),workspace:ctx.workspace},abort.signal),{name:'AbortError'});
  } finally {service.files=files}
  assert.ok(staged);
  assert.deepEqual(list(),filesBefore);
  assert.deepEqual(await state(),before);
  const content=independent(ok);
  assert.equal(content[0],'Harbor inspection');
  assert.equal(sha(readFileSync(path)),source);
  for(const [direction,expected] of [['undo','Harbor operations'],['redo','Harbor inspection']]){
    await ctx.send('document.command',{id,direction});
    assert.equal((await ctx.query(id,'text',{page:1})).items[0].text,expected);
  }
  save('K-LOCAL-006',{name,source,staged,completed:retained(ok,'K-LOCAL-006.docx'),remaining:list(),content,dirty:before.dirty,cursor:before.cursor});
}));
