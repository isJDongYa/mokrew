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
import { documentCheck, installed, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {createHash} from 'node:crypto';
import {unzipSync,strFromU8} from 'fflate';

const checkFiles = documentCheck('docx', 'tracked-anchors');
// UI-T247. Native companion to the ribbon regression. D012 has a comment
// wrapping 周五下午 (7..11) in the paragraph edited with track changes on.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const root=checkFiles.root;
const name='docx-05-tracked-changes-comments.docx',input=join(root,'__echoink_document_fixtures__','docx',name);
const out=checkFiles.output,bytes=readFileSync(input);
const sha=data=>createHash('sha256').update(data).digest('hex');
const report={tree:buildId(),source:sha(bytes),cases:[]};

after(()=>{
  assert.equal(sha(readFileSync(input)),report.source);
  writeFileSync(join(out,'anchors.json'),JSON.stringify(report,null,2)+'\n');
});
const author='Local QA';
const command=(s,c)=>{
  const before=s.ast();
  const receipt=s.apply(c);assert.equal(receipt.changed,true);
  const after=s.ast();assert.ok(s.undo());assert.strictEqual(s.ast(),before);
  assert.ok(s.redo());assert.strictEqual(s.ast(),after);
};
for(const [tag,update,offset] of [
  ['delete-after',t=>[{text:t.replace('运维组','')}],7],
  ['replace-after',t=>[{text:t.replace('运维组','检视团队')}],7],
  ['insert-before',t=>[{text:'前文'+t}],9],
  ['format-after',t=>[{text:t.slice(0,15)},{text:t.slice(15),bold:true}],7],
  ['delete-across',t=>[{text:t.slice(0,4)+t.slice(14)}],7],
])test('tracked reference '+tag,async()=>{
  const s=open(name,bytes),initial=s.ast().word,paragraph=initial.blocks[3],text=paragraph.text;
  const verify=(current,start)=>{
    const word=current.ast().word;
    const p=word.blocks[3];
    const [comment]=word.comments;
    assert.deepEqual([comment.startOffset,comment.endOffset,comment.referenceOffset],[start,start+4,start+4]);
    assert.equal(comment.startParagraphId,p.id);assert.equal(comment.endParagraphId,p.id);
    assert.equal(comment.referenceParagraphId,p.id);assert.equal(p.text.slice(start,start+4),'周五下午');
    assert.equal(comment.text,initial.comments[0].text);
    assert.equal(new Set(word.revisions.map(r=>r.id)).size,word.revisions.length);
    const changes=word.revisions.filter(r=>r.paragraphId===p.id);
    assert.ok(changes.every(r=>r.author===author));
    return {span:[start,start+4],text:p.text,changes:changes.map(({id,type,text})=>({id,type,text}))};
  };
  verify(s,7);
  command(s,{kind:'word.setTrackChanges',enabled:true});
  command(s,{kind:'word.setParagraph',paragraphId:paragraph.id,runs:update(text),revisionAuthor:author,revisionDate:'2026-12-16T08:30:00Z'});
  const state=verify(s,offset);
  assert.ok(state.changes.length>0);
  if(tag==='delete-across')assert.equal(state.changes.filter(c=>c.type==='delete').length,3);
  const file=tag+'.docx',saved=s.save();s.close();
  writeFileSync(join(out,file),saved);
  const data=readFileSync(join(out,file));
  const xml=strFromU8(unzipSync(data)['word/document.xml']);
  for(const element of ['commentRangeStart','commentRangeEnd','commentReference'])assert.equal(xml.split('<w:'+element+' ').length,2);
  const cold=open(file,data);assert.deepEqual(verify(cold,offset),state);
  const schema=await cold.validateSchema(undefined,'word/document.xml');
  assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
  cold.close();
  report.cases.push({tag,output:sha(data),...state});
});
