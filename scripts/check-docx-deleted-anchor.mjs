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
import { installed, buildId } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {unzipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {capture,independent} from './check-docx-compile-inputs.mjs';

export const certificate=['docx-85-tidal-archive-certificate.docx'];
export const resolveDeletion={kind:'word.resolveRevision',resolution:'accept',revisionId:'30'};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const rev=id=>({scope:'revisions',id});
export function summary(s,accepted){
  const list=scope=>s.read({scope,limit:100}).word.items;
  const fields=list('fields'),revisions=list('revisions'),comments=list('comments');
  const {blocks}=s.ast().word;
  const breaks=blocks.flatMap(p=>(p.runs??[]).flatMap((r,index)=>r.break?[{paragraph:p.id,index,...r.break}]:[]));
  assert.deepEqual(fields.map(x=>x.result),['Tidal ledger 1986','West channel reading','3)']);
  assert.deepEqual(breaks,[{paragraph:'word:para:E000000A',index:1,kind:'page',source:'br'}]);
  assert.deepEqual(comments.map(x=>[x.id,x.startParagraphId,x.startOffset,x.endOffset,x.referenceOffset]),
    [['8','word:para:E0000001',77,100,100]]);
  assert.deepEqual(revisions.map(x=>[x.id,x.type,x.locations[0].startOffset,x.locations[0].endOffset]),
    accepted?[['31','insert',12,28]]:[['30','delete',12,29],['31','insert',29,45]]);
  if(accepted)assert.throws(()=>s.read(rev('30')),/失效/u);
  else assert.equal(s.read(rev('30')).word.item.text,'Northern register');
  assert.equal(s.read(rev('31')).word.item.text,'Western register');
  return {fields,revisions,comments,breaks,paragraphs:blocks.map(p=>[p.id,p.text])};
}
export function compilePair(s,dir){
  const result=summary(s,true),snapshot=capture(s);
  const {bytes,...checks}=independent(snapshot);
  const outputs={};
  // Small Node buffers may occupy disjoint slices of the same pool.
  const a=bytes.incremental,b=bytes.full;
  const ranges=Object.values(bytes).map(data=>[data.byteOffset,data.byteOffset+data.byteLength]);
  const pooled=a.buffer===b.buffer;
  if(pooled)assert.ok(ranges[0][1]<=ranges[1][0]||ranges[1][1]<=ranges[0][0]);
  checks.storage={pooled,ranges};
  for(const [mode,data] of Object.entries(bytes)){
    const file=mode+'.docx';
    writeFileSync(join(dir,file),data);
    const stored=readFileSync(join(dir,file)),cold=open(file,stored);
    try{
      const readback=summary(cold,true);
      assert.deepEqual(readback,result);
      const parts=unzipSync(stored);
      const xml=Buffer.from(parts['word/document.xml']).toString('utf8');
      assert.ok(!xml.includes('Northern register')&&xml.includes('Western register'));
      const entries=Object.fromEntries(Object.keys(parts).sort().map(key=>[key,hash(parts[key])]));
      outputs[mode]={file,sha:hash(stored),readback,entries};
      assert.ok(cold.apply({kind:'word.insertParagraph',text:mode+' isolated'}).changed);
      assert.equal(cold.ast().word.blocks.at(-1).text,mode+' isolated');
      assert.ok(cold.undo());
      assert.deepEqual(summary(cold,true),result);
      assert.ok(cold.redo());
      const continued=cold.save();
      const reopened=open(file,continued);
      try{assert.equal(reopened.ast().word.blocks.at(-1).text,mode+' isolated')}finally{reopened.close()}
      writeFileSync(join(dir,'edited-'+file),continued);
      assert.equal(s.ast(),snapshot.ast);
      assert.deepEqual(summary(s,true),result);
    }finally{cold.close()}
  }
  const other=hash(bytes.full);
  bytes.incremental.fill(0);
  assert.equal(hash(bytes.full),other);
  checks.storage.fullAfterErasingIncremental=hash(bytes.full);
  bytes.full.fill(0);
  for(const {file,sha} of Object.values(outputs))assert.equal(hash(readFileSync(join(dir,file))),sha);
  assert.deepEqual(summary(s,true),result);
  return {revision:snapshot.revision,result,checks,outputs};
}
if(process.argv[1] && import.meta.url===pathToFileURL(resolve(process.argv[1])).href){
  const root=process.argv[2]??process.env.MOKREW_TEST1_DIR,dir=process.argv[3];
  mkdirSync(dir,{recursive:true});
  const name=certificate[0],path=join(root,'__echoink_document_fixtures__','docx',name);
  const bytes=readFileSync(path),s=open(name,bytes);
  try{
    const original=summary(s,false);
    assert.ok(s.apply(resolveDeletion).changed);
    const changed=summary(s,true),ast=s.ast();
    assert.throws(()=>s.apply(resolveDeletion),/not found/u);
    assert.equal(s.ast(),ast);
    assert.ok(s.undo());
    assert.deepEqual(summary(s,false),original);
    assert.ok(s.redo());
    assert.deepEqual(summary(s,true),changed);
    const result=compilePair(s,dir);
    assert.equal(hash(readFileSync(path)),hash(bytes));
    writeFileSync(join(dir,'pair.json'),JSON.stringify({name,original,hash:hash(bytes),
      build:buildId(),...result},null,2)+'\n');
    console.log('Verified deletion and four independent compilations');
  }finally{s.close()}
}
