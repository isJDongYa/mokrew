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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { decks, session } from './support/deck.mjs';

const { build, output, read:sample } = decks('layout-cache');
const { createPptxDocumentSession:open } = await session();
const file = 'pptx-45-native-text-flow-and-fit.pptx';
const input = sample(file);
const record = {build, file, actions:[]};

function test(limit){
  const doc=open(file,input,{pageCacheBytes:limit});
  const stats=()=>doc.pageCacheStats();
  const read=(args={},extra={})=>doc.preview({view:'pptx-agent-ast',...extra,selector:{scope:'layout',page:1,...args}});
  const label=(action,p)=>record.actions.push({action,limit,...stats(),...(p?{layout:p.pptx.layoutHash,revision:p.revision}:{})});
  try{
    const first=read({shapeId:'4'}),copy=structuredClone(first);
    first.pptx.boxes.items.length=0;
    const second=read({shapeId:'4'});
    assert.deepEqual(second,copy);
    assert(second.pptx.boxes.items.length>0);
    if(limit<4096){assert.equal(stats().count,0);label('bypass-size',second);return}
    assert.equal(stats().layoutHits,1);assert.equal(stats().layoutMisses,1);
    label('independent-replies',second);
    const all=read({limit:100}),state=stats();
    assert(all.pptx.boxes.total>second.pptx.boxes.total);
    assert.equal(state.layoutMisses,2);
    assert.deepEqual(all,read({limit:100,noCache:true}));
    assert.deepEqual(stats(),state);
    label('same-as-uncached',all);
    assert.throws(()=>read({limit:0}));
    assert.throws(()=>read({offset:1}));
    const pages=read({offset:1,limit:2,snapshot:first.snapshot});
    assert.equal(pages.pptx.boxes.offset,1);
    const controller=new AbortController();
    controller.abort();assert.throws(()=>read({limit:100},{signal:controller.signal}),{name:'AbortError'});
    label('validated-pagination-and-abort');
    const saved=read({compareSaved:true,limit:100});
    assert(saved.pptx.baseline);
    const latest=stats();read({compareSaved:true,limit:100});
    assert.deepEqual(stats(),latest);
    label('saved-compare-bypassed');
    doc.apply({kind:'presentation.setTextBoxProperties',slideId:'256',shapeId:'4',properties:{leftInset:48}});
    assert.throws(()=>read({snapshot:first.snapshot}),/快照/);
    const live=read({shapeId:'4'});assert.notEqual(live.snapshot,first.snapshot);
    assert.notEqual(live.pptx.layoutHash,first.pptx.layoutHash);
    assert.equal(stats().layoutMisses,latest.layoutMisses+1);
    label('updated-margins',live);
    assert(doc.undo());const undo=read({shapeId:'4'});
    assert.notEqual(undo.snapshot,first.snapshot);assert.deepEqual(undo.pptx,copy.pptx);
    assert(doc.redo());const redo=read({shapeId:'4'});assert.deepEqual(redo.pptx,live.pptx);
    assert.equal(stats().layoutMisses,latest.layoutMisses+3);
    label('undo-redo',redo);
    for(let i=1;i<=80;i++){
      const cached=read({shapeId:'4',detail:true,characterLimit:i});
      assert.deepEqual(cached,read({shapeId:'4',detail:true,characterLimit:i,noCache:true}));
      assert(stats().bytes<=limit&&stats().count<=128);
    }
    assert(stats().evictions>0);
    label('bounded-and-evicted');
    doc.clearPageCache({fonts:true});assert.equal(stats().bytes,0);
    const after=read({shapeId:'4'});
    assert.deepEqual(after,redo);label('cleared-and-refilled',after);
  }finally{
    doc.close();
    assert.equal(stats().bytes,0);assert.equal(stats().count,0);
    label('closed');
  }
}
for(const limit of [0,256,512*1024])test(limit);

// Both the first and the repeated response must match an independent layout.
const doc = open(file, input);
try {
  doc.apply({kind:'presentation.setTextBoxProperties',slideId:'256',shapeId:'4',properties:{leftInset:48}});
  const query = noCache => doc.preview({view:'pptx-agent-ast', selector:{scope:'layout', page:1, shapeId:'4', ...(noCache ? {noCache:true} : {})}});
  const oracle = query(true);
  assert.deepEqual(doc.preview({view:'pptx-agent-ast',
    selector:{scope:'layout', page:1, shapeId:'4', noCache:false}}), oracle);
  for (const noCache of [true, false, true]) {
    doc.clearPageCache();
    assert.deepEqual(query(noCache), oracle);
    assert.deepEqual(query(noCache), oracle);
    assert.equal(doc.pageCacheStats().count, noCache ? 0 : 1);
  }
} finally { doc.close() }
writeFileSync(join(output, 'layout.json'), JSON.stringify(record, null, 2) + '\n');
console.log('layout-cache', record.actions.length, 'observations');
