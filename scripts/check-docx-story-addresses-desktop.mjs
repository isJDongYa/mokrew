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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {unzipSync} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

export const storyAddressFiles=['docx-01-operations-handbook.docx'];

export async function checkStoryAddresses(ctx){
  const {project,tree,evaluate,savedChecklistSamples,until,shot,passed}=ctx;
  const [name]=storyAddressFiles,file=join(project,name),copy=assertTestCopy(project,name);
  const d=localDocxDriver(ctx),test=probe(ctx,name),same='北岸 值班',replacement='南区 复核';
  const report={name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),source:copy.hash,events:[]};
  const source=open(name,readFileSync(file));
  const {word}=source.ast();
  const row=word.blocks.find(b=>b.type==='table').rows.find(r=>r.cells[0].blocks[0].text==='NB-001');
  const cell=row.cells[1].blocks[0];
  assert.equal(cell.text,'北岸');
  source.apply({kind:'document.batch',commands:[
    {kind:'word.editTextSelection',paragraphId:cell.id,startOffset:0,endOffset:cell.text.length,text:same},
    {kind:'word.setHeaderFooter',sectionId:word.sections[0].id,story:'header',type:'default',text:same,pageNumber:'page',alignment:'left'},
    {kind:'word.insertTextBox',name:'Dispatch',text:same,width:166,height:54},
  ]});
  const {drawingId}=source.ast().word.blocks.find(b=>b.drawingKind==='text-box');
  source.apply({kind:'word.setImageProperties',drawingId,placement:'floating',horizontalOffset:95,verticalOffset:105});
  const bytes=source.save(),initial=unzipSync(bytes);
  writeFileSync(file,bytes);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'input-'+name),bytes);
  report.input=copy.check();
  await test.open();
  const find=query=>test.read({scope:'search',storyId:'*',query,limit:50});
  const initialHits=(await find(same)).items;
  assert.equal(initialHits.length,3);
  const items=[initialHits.find(i=>i.cellId),initialHits.find(i=>i.storyKind==='header'),initialHits.find(i=>i.storyKind==='text-box')];
  assert.equal(new Set(items.map(i=>i.storyId)).size,3);
  report.initial=items;
  const take=async(label,changed)=>{
    const expected=changed?replacement:same;
    await until(()=>evaluate(`Array.from(document.querySelectorAll('.document-body .word-text-box-paragraph'),p=>p.textContent).includes('${expected}')`),'paint '+label);
    const pages=await test.pages('story-'+label);
    const reads=await Promise.all(items.map(i=>test.read({scope:'paragraph',storyId:i.storyId,id:i.paragraphId})));
    const texts=reads.map((p,i)=>p.text.slice(items[i].startOffset,items[i].endOffset));
    const fields=(await test.read({scope:'fields'})).items;
    const stories=(await test.read({scope:'stories'})).items;
    const targets=stories.find(s=>s.id===items[2].storyId);
    const ref=targets.frames.find(r=>r.drawingId===drawingId);
    const matches=(await find(same)).items;
    const fresh=(await find(replacement)).items;
    const {cursor,revision,dirty}=await d.status();
    const value={label,cursor,revision,dirty,fields,texts,ref,matches,fresh,disk:copy.check(),
      objects:pages.flatMap(p=>p.metrics.objects),pages:pages.map(p=>[p.physical,p.label,p.items.at(-1)?.paragraphId])};
    report.events.push(value);test.report('story-addresses',report);
    assert.deepEqual(texts,[same,same,expected]);
    assert.equal(reads[0].cellId,items[0].cellId);
    assert.deepEqual(matches.map(i=>i.storyId).sort(),items.slice(0,changed?2:3).map(i=>i.storyId).sort());
    assert.deepEqual(fresh.map(i=>i.storyId),changed?[items[2].storyId]:[]);
    assert.deepEqual(fields.map(f=>[f.instruction,f.sourcePartPath]),[['SEQ Figure','word/document.xml'],['PAGE',items[1].partPath],['PAGE','word/footer1.xml']]);
    assert.deepEqual(fields,report.events[0].fields);
    assert.ok(value.objects.some(o=>o.id===drawingId&&o.anchorParagraph===ref.paragraphId));
    assert.deepEqual(value.ref,report.events[0].ref);
    return value;
  };
  const base=await take('base',false);
  const {startOffset,endOffset}=items[2];
  await test.edit({kind:'word.editTextBoxParagraph',drawingId:base.ref.drawingId,paragraphIndex:0,startOffset,endOffset,text:replacement});
  const changed=await take('edit',true);
  assert.equal(changed.cursor,base.cursor+1);
  await evaluate('document.querySelector(".word-text-box-paragraph").scrollIntoView({block:"center"})');
  await shot('targeted-floating-story');
  await d.history('撤销');await take('undo',false);
  await d.history('重做');await take('redo',true);
  await test.reopen();
  const cold=await take('cold',true);
  assert.equal(cold.dirty,false);
  assert.deepEqual(cold.pages,changed.pages);
  assert.deepEqual(cold.objects,changed.objects);
  const result=unzipSync(readFileSync(file));
  report.parts=Object.keys(result).filter(k=>!Buffer.from(result[k]).equals(initial[k]));
  assert.deepEqual(report.parts,['word/document.xml']);
  await shot('header-unchanged-after-reopen');
  test.report('story-addresses',report);
  passed('DOCX-07-AD-03');
}
