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
import { installed } from '../document-check.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { engine, setup, save, sha, sample, out, parse, read } from './support/runtime.mjs';
const {pdfTextMarkupQuad} = await installed('growth.document.pdf/dist/ui/pdf-text-markup.js');
const {describePdfDate}=await engine('syntax/pdfDate');
const {createPdf2DocumentSession:openSession}=await engine('editing/pdfDocumentSession');
const file='pdf-18-annotation-review-and-measurement.pdf';
const timestamp="D:20261215170325+08'00'";
const instant=Date.parse('2026-12-15T09:03:25Z');

test('PDF-K00-013/014 the same four glyphs and explicit offset survive the real edit and publication',()=>setup(async({send,open,query,tool})=>{
  const {id,path}=await open(file);
  const status=()=>send('document.status',{id});
  const notes=async key=>(await query(key,'annotations',{page:1})).items.map(row=>row.annotation);
  const page=async extra=>(await send('document.preview',{id,view:'workbench',page:1,...extra})).content.pages[0].textItems
    .find(item=>item.text==='Record the gate identifier');
  const text=async key=>(await query(key,'text',{page:1})).items.map(row=>row.text);
  const original=await text(id),initial=await status(),existing=await notes(id);
  const reading=await page({}),editing=await page({textHitGeometry:true});
  const start=reading.text.indexOf('gate'),end=start+4;
  const quad=item=>pdfTextMarkupQuad(item,start,end,'annotation')?.flatMap(p=>[p.x,p.y]);
  assert.deepEqual(reading.markupBounds,[800,-250]);
  const normal=pdfTextMarkupQuad(reading,start,end);
  assert.equal(normal[2].y,588.6);
  const rotated=pdfTextMarkupQuad({...reading,transform:[0,1,-1,0]},start,end,'annotation');
  assert.equal(rotated[2].x,reading.x+3);
  assert.equal(rotated[0].y,rotated[2].y);
  assert.deepEqual(quad({...reading,markupBounds:[Infinity,-9000]}),normal.flatMap(p=>[p.x,p.y]));
  assert.deepEqual(reading.advances,editing.advances);
  assert.equal(reading.advances.length,reading.text.length);
  const quads=quad(reading);
  assert.deepEqual(quads,quad(editing));
  assert.equal(quad({...reading,advances:undefined}),undefined);
  const edges=[reading.x];
  for(const [glyph,width] of reading.advances) {
    assert.equal(glyph.length,1);
    edges.push(edges.at(-1)+width);
  }
  assert.ok(Math.abs(quads[0]-edges[start])<.001 && Math.abs(quads[2]-edges[end])<.001);
  assert.deepEqual(quads.map(v=>Number(v.toFixed(3))),[114.028,600.6,137.38,600.6,114.028,588,137.38,588]);
  assert.equal(existing.length,2);
  assert.ok(existing.every(item=>item.reviewDate.state==='missing' && item.createdAt===undefined && item.modifiedAt===undefined));
  const edit={operation:'addCaretAnnotation',pageNumber:1,x:quads[6]-6,y:quads[7]-6,width:12,height:10,
    symbol:'None',text:'dock',color:[.85,.2,.15],replacementQuads:quads,createdAt:timestamp};
  for(const raw of ["D:20261301170325+08'00'",'D:20260101170000','D:20260229120000Z','D:20260101180000+0800']){
    await assert.rejects(send('document.pdfEdit',{id,revision:initial.revision,edit:{...edit,createdAt:raw}}),/时间/);
    assert.deepEqual(await status(),initial);
  }
  await tool('document_edit',{id,revision:initial.revision,edit});
  async function verify(key){
    const entries=await notes(key);
    assert.deepEqual(await text(key),original);
    const caret=entries.find(note=>note.intent==='Replace'),strike=entries.find(note=>note.intent==='StrikeOutTextEdit');
    assert.equal(caret.contents,'dock');
    assert.equal(strike.inReplyToRef,caret.ref);assert.equal(strike.replyType,'Group');
    assert.deepEqual(strike.quadPoints.map(x=>Number(x.toFixed(3))),quads.map(x=>Number(x.toFixed(3))));
    for(const item of [caret,strike]){
      assert.equal(item.createdAt,timestamp);assert.equal(item.modifiedAt,timestamp);
      assert.equal(item.reviewDate.epochMs,instant);assert.equal(item.reviewDate.offsetMinutes,480);
    }
    assert.equal(entries.filter(item=>item.reviewDate.state==='missing').length,2);
    return {caret,strike};
  }
  const committed=await verify(id);
  await send('document.command',{id,direction:'undo'});
  assert.deepEqual(await notes(id),existing);
  await send('document.command',{id,direction:'redo'});
  await verify(id);
  await send('document.save',{id});
  await send('document.discard',{id});
  const bytes=readFileSync(path);
  const actual=parse(bytes,{repairPageTree:false});
  assert.equal(actual.pageTreeRepairs.length,0);
  const reopened=await send('document.open',{path,editor:true});
  await send('document.mode',{id:reopened.id,edit:true});
  const fresh=await verify(reopened.id);
  await send('document.pdfEdit',{id:reopened.id,revision:(await send('document.status',{id:reopened.id})).revision,
    edit:{operation:'addReplyAnnotation',pageNumber:1,parentAnnotationId:fresh.caret.id,text:'Local reply',
      x:170,y:580,width:20,height:20,replyType:'R',authorName:'Local test'}});
  const reply=(await notes(reopened.id)).find(r=>r.contents==='Local reply');
  assert.equal(reply.inReplyToRef,fresh.caret.ref);assert.match(reply.modifiedAt,/^D:\d{14}\+00'00'$/u);
  assert.equal(reply.createdAt,reply.modifiedAt);
  await send('document.command',{id:reopened.id,direction:'undo'});
  await verify(reopened.id);
  assert.deepEqual(readFileSync(path),bytes);
  writeFileSync(join(out,'gate-time.pdf'),bytes);
  save('gate-time',{file,source:sha(sample(file)),original,advances:reading.advances,edges,start,end,quads,committed,fresh,reply,saved:sha(bytes),instant});
}));

test('review clock replay preserves the actual edit instant or absence across different clocks',()=>{
  const baseline=sample(file);
  const first=openSession(file,baseline,{clock:{now:()=>new Date(instant)}});
  const create={operation:'addCaretAnnotation',pageNumber:1,x:45,y:77,width:10,height:12,symbol:'None',text:'proof'};
  const note=session=>read(session.ast(),{scope:'annotations',page:1}).items.map(item=>item.annotation).find(n=>n.contents==='proof');
  const {replayCommand}=first.apply(create);
  assert.equal(note(first).reviewDate.epochMs,instant);
  assert.equal(note(first).createdAt,"D:20261215090325+00'00'");
  const explicit=openSession(file,baseline);
  explicit.apply({...create,createdAt:'D:20261215090325Z'});
  assert.deepEqual(note(explicit),note(first));
  const oldZ=openSession(file,baseline);
  oldZ.replay({...replayCommand,createdAt:'D:20261215090325Z',modifiedAt:'D:20261215090325Z'});
  assert.equal(note(oldZ).createdAt,'D:20261215090325Z');
  assert.equal(note(oldZ).reviewDate.epochMs,instant);
  oldZ.apply({...create,text:'other',x:91,createdAt:'D:20261215090325Z'});
  assert.equal(note(oldZ).modifiedAt,'D:20261215090325Z');
  writeFileSync(join(out,'utc-replay.pdf'),oldZ.serialize());
  const other=openSession(file,baseline,{clock:{now:()=>{throw new Error('clock must not be read on replay')}}});
  other.replay(replayCommand);
  assert.deepEqual(note(other),note(first));
  const old=openSession(file,baseline);
  const {replayCommand:undated}=old.apply(create);
  const legacy=openSession(file,baseline,{clock:{now:()=>new Date(instant)}});
  legacy.replay(undated);
  assert.equal(note(legacy).reviewDate.state,'missing');
  assert.equal(describePdfDate("D:20261215010325-08'00'").epochMs,instant);
  assert.equal(describePdfDate('D:20261215090325Z').epochMs,instant);
  assert.deepEqual(describePdfDate('D:202612'),{state:'valid',precision:'month',display:'2026-12'});
  assert.equal(describePdfDate('D:202613').state,'invalid');
  assert.equal(describePdfDate('D:20261215090325').epochMs,undefined);
  save('replay-clock',{created:note(first),replayed:note(other),unknown:note(legacy)});
});
