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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { engine, read, parse, compile, save as write, sample as get, sha as hash } from './support/runtime.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {createPdfPreviewDocumentSourceFromAst:reader}=await engine('pdfEngine');
const {evictPdfContentCache:clear,pdfContentCacheUsage:usage}=await engine('document/pdfDocumentContentAst');
const MiB=1024**2;
test('PDF-K-001/002/009/110/213 evict and rebuild derived content while history and native operation identities remain intact',()=>{
  const name='pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf';
  const source=get(name),session=open(name,source);
  const text=(a,page)=>read(a,{scope:'text',page}).items[0];
  const original=session.ast(),first=text(original,1);
  const s=read(original,{scope:'search',query:'Parcel 1000'});
  assert.equal(s.visited.length,1000);
  assert.equal(s.items[0].page,1000);
  const peak=usage(original.model);
  assert.ok(peak.evicted>=872 && peak.entries<=128 && peak.estimatedBytes<=32*MiB);
  assert.deepEqual(text(original,1),first);
  session.apply({operation:'replaceText',pageNumber:1,target:first.editTarget,text:'Parcel 7001'});
  const edited=session.ast();
  const expected=text(edited,1);
  const saved=compile(edited);
  clear(edited.model);
  const empty=usage(edited.model);
  assert.equal(empty.editedStreams,1);
  assert.equal(empty.entries,0);
  assert.deepEqual(compile(edited),saved);
  assert.equal(text(edited,1).text,'Parcel 7001');
  assert.equal(text(original,1).text,'Parcel 0001');
  session.undo();
  clear(original.model);
  assert.deepEqual(text(session.ast(),1),first);
  session.redo();
  clear(edited.model);
  assert.deepEqual(text(session.ast(),1),expected);
  assert.equal(text(parse(saved),1).text,'Parcel 7001');
  assert.deepEqual(source,get(name));
  session.close();
  assert.equal(session.history.length,0);
  assert.equal(session.ast(),undefined);
  write('eviction',{name,source:hash(source),output:hash(saved),peak,empty});
});

test('PDF-K-213 active resources, detached queries and undo checkpoints have separate lifetimes',async()=>{
  const fontCase='pdf-60-native-cid-vertical-and-cff-fonts.pdf',fontId='pdf-font:15:0:OpenType';
  const fontBytes=get(fontCase),fontView=reader(fontCase,parse(fontBytes));
  const pending=fontView.readFontResourceBuffer(fontId);
  assert.equal(pending,fontView.readFontResourceBuffer(fontId));
  fontView.clearResources();
  const retained=await pending;
  assert.equal(fontView.resourceUsage().fonts.bytes,0);
  const first=await fontView.readFontResourceBuffer(fontId);
  const loaded=fontView.resourceUsage();
  assert.ok(loaded.fonts.bytes>0);
  assert.equal(loaded.fonts.bytes,first.buffer.length);
  assert.equal(loaded.fonts.entries,1);
  assert.deepEqual(first.buffer,retained.buffer);
  assert.ok(loaded.fonts.bytes<=32*MiB && loaded.fonts.maxEntries===32);
  fontView.clearResources();
  const name='pdf-50-canal-native-links-bookmarks-and-text.pdf',session=open(name,get(name));
  const query=()=>read(session.ast(),{scope:'text',page:1});
  const one=query(),initial=session.resourceUsage();
  assert.equal(initial.queries.lastBytes,Buffer.byteLength(JSON.stringify(one)));
  assert.equal(initial.queries.retainedBytes,0);
  const original=one.items[0].text;
  one.items[0].text='Detached only';
  assert.equal(query().items[0].text,original);
  session.releaseDerivedResources();
  assert.equal(session.resourceUsage().decoded.entries,0);
  assert.equal(query().items[0].text,original);
  const edit=text=>session.apply({operation:'replaceText',pageNumber:1,target:query().items[0].editTarget,text});
  edit('A');query();
  edit('B');query();
  const saved=session.serialize(),both=session.resourceUsage();
  assert.equal(both.history.entries,2);
  assert.ok(both.history.replayBytes>0 && both.history.editedStreams>0 && both.queries.completed>0);
  session.releaseDerivedResources();
  session.undo();
  assert.equal(query().items[0].text,'A');
  assert.equal(session.resourceUsage().history.redo,1);
  session.redo();
  assert.equal(query().items[0].text,'B');
  assert.deepEqual(session.serialize(),saved);
  session.undo();
  edit('C');
  const branch=session.resourceUsage();
  assert.equal(branch.history.redo,0);
  assert.equal(branch.history.entries,2);
  assert.equal(session.redo(),false);
  assert.equal(query().items[0].text,'C');
  const caller=session.ast();
  session.close();
  const empty=session.resourceUsage();
  assert.equal(empty.history.entries+empty.history.replayBytes+empty.history.checkpoints+empty.queries.lastBytes+
    empty.ocr.entries+empty.decoded.entries+empty.sourceBytes+fontView.resourceUsage().fonts.entries,0);
  assert.equal(read(caller,{scope:'text',page:1}).items[0].text,'C');
  assert.equal(hash(retained.buffer),hash(first.buffer));
  write('ownership',{name,fontCase,resource:hash(first.buffer),loaded,initial,both,branch,empty});
});
