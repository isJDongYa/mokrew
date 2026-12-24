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
import { installed, treeLock } from './document-check.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {createHash}from 'node:crypto';
import {join,resolve}from 'node:path';
import assert from 'node:assert/strict';
import {strFromU8,unzipSync}from 'fflate';

export const relayFiles=['arch07-relay-c25dbe66d90a.docx'];
export const left='word:para:27000105',control='word:para:E1000000',anchor='RelaySelection';
export const original='Before dispatch, use the blue relay card and read back the signed waybill at the service desk before starting the test.';
const cut=30;
export const split=right=>({kind:'word.splitAtSelection',paragraphId:left,startOffset:cut,endOffset:cut,newParagraphId:right});
export const joinBack=right=>({kind:'word.joinParagraphs',paragraphId:left,nextParagraphId:right});
const sha=b=>createHash('sha256').update(b).digest('hex');
export function checkSpan(mark,right,a,b){
  const relocate=i=>right&&i>=cut?[right,i-cut]:[left,i];
  assert.deepEqual([mark.startParagraphId,mark.startOffset,mark.endParagraphId,mark.endOffset],[...relocate(a),...relocate(b)]);
}
export const comments=[['42',25,73],['43',25,73],['44',25,73],['14',55,93],['18',55,93]];
export function inspect(book,right){
  const word=book.ast().word;
  const at=id=>word.blocks.find(p=>p.id===id);
  const current=at(left),duplicate=at(control);
  assert.equal(duplicate.text,original);
  assert.equal(current.text,right?original.slice(0,cut):original);
  const sequence=word.blocks.slice(word.blocks.indexOf(current),word.blocks.indexOf(duplicate)+1);
  assert.deepEqual(sequence.map(p=>p.id),right?[left,right,control]:[left,control]);
  if(right)assert.equal(at(right).text,original.slice(cut));
  const mark=book.read({scope:'bookmarks'}).word.items.find(v=>v.name===anchor);
  checkSpan(mark,right,25,73);
  const spans=comments.map(([id,a,b])=>{
    const comment=book.read({scope:'comments',id}).word.comment;
    checkSpan(comment,right,a,b);
    assert.equal(comment.referenceParagraphId,right||left);
    assert.equal(comment.referenceOffset,right?b-cut:b);
    assert.ok(comment.durableId);
    return {id,author:comment.author,durable:comment.durableId,source:original.slice(a,b),
      range:[comment.startParagraphId,comment.startOffset,comment.endParagraphId,comment.endOffset]};
  });
  const characters=sequence.slice(0,-1).flatMap(p=>p.runs.flatMap(r=>[...r.text].map(c=>[c,r.bold===true,r.italic===true,r.fontFamily,r.fontSize])));
  assert.equal(characters.map(c=>c[0]).join(''),original);
  assert.ok(characters.slice(25,40).every(c=>c[1]));
  assert.ok(characters.slice(55,73).every(c=>c[2]));
  const end=sequence.at(-2);
  return {mark,spans,ids:sequence.map(p=>p.id),characterStyles:sha(JSON.stringify(characters)),tail:end.runs.at(-1),
    paragraph:end.directParagraphFormat,duplicate:sha(JSON.stringify(duplicate.runs))};
}
export function checkOutputs(folder){
  const out=resolve(folder),name=relayFiles[0],root=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','docx');
  mkdirSync(out,{recursive:true});
  const input=readFileSync(join(root,name));
  const report={name,original:sha(input),build:sha(readFileSync(treeLock)),steps:[]};
  const right='word:para:7B000017';
  const test=(src,label,prior,next,command)=>{
    const s=open(name,src),before=inspect(s,prior);
    s.apply(command);
    const after=inspect(s,next);
    assert.ok(s.undo());assert.deepEqual(inspect(s,prior),before);
    assert.ok(s.redo());assert.deepEqual(inspect(s,next),after);
    const path=join(out,label+'.docx');
    writeFileSync(path,s.serialize());s.close();
    const saved=readFileSync(path),fresh=open(name,saved);
    const cold=inspect(fresh,next);fresh.close();
    assert.deepEqual(after,cold);
    for(const key of ['characterStyles','tail','paragraph','duplicate'])assert.deepEqual(after[key],before[key],key);
    assert.deepEqual(after.spans.map(x=>x.durable),before.spans.map(x=>x.durable));
    const old=unzipSync(src),data=unzipSync(saved);
    assert.deepEqual(Object.keys(data).sort(),Object.keys(old).sort());
    for(const key of Object.keys(old))if(key!=='word/document.xml')assert.deepEqual(data[key],old[key],key);
    const xml=strFromU8(data['word/document.xml']);
    assert.equal(xml.includes('w14:paraId="7B000017"'),!!next);
    const bookmark=xml.match(/<w:bookmarkStart\b[^>]*w:name="RelaySelection"[^>]*\/>/gu);
    assert.equal(bookmark?.length,1);
    report.steps.push({label,before,after,cold,output:sha(saved)});
    return saved;
  };
  const separated=test(input,'split',null,right,split(right));
  test(separated,'merged',right,null,joinBack(right));
  assert.equal(sha(readFileSync(join(root,name))),report.original);
  writeFileSync(join(out,'relay.json'),JSON.stringify(report,null,2)+'\n');
  console.log('Verified cross-paragraph bookmark, five comments, formatted tail and repeated text in a second paragraph.');
}
if(import.meta.main)checkOutputs(process.argv[2]);
