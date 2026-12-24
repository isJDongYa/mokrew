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
// Compare the live Agent view and native timeline with a read-only saved control.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { installed } from './document-check.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { referenceCases } from './pptx-handoff-references.mjs';
import { decks, session } from './pptx-checks/support/deck.mjs';

assert.ok(process.argv[2],'Pass the directory containing the P095 timing control');
const control=join(resolve(process.argv[2]),'P095.pptx');
const { read, output, build }=decks('timing-branches');
const { createPptxDocumentSession }=await session();
const { pptxSlideSchedule }=await installed('pptx-shared/dist/pptx-timeline.js');
const timedSource=referenceCases.P095;
const original=read(timedSource);
const report={build,source:sha256(original)};
const doc = createPptxDocumentSession(timedSource,original);
const slide = doc.ast().presentation.slides[4];
const color = slide.animations.find(a=>a.id==='19');
const variant = patch => ({...color,...patch});
const schedule = (effects, enabled=true) => pptxSlideSchedule({...slide,animations:effects},enabled);
const project = (session,offset,limit,snapshot) => session.preview({view:'pptx-agent-ast',
  selector:{scope:'timing',page:5,detail:true,offset,limit,snapshot}});

try {
  await test('P095 single-item Agent windows keep native click branches',()=>{
    assert.equal(color.timingOnly,true);
    assert.equal(color.color,undefined);
    const all = project(doc,0,100);
    const items = all.pptx.schedule.items;
    assert.deepEqual(items.map(row=>[row.branch,row.playback,row.timingOnly,row.enabled,row.start,row.end]),[
      ['click:1','direct',undefined,true,0,400],
      ['click:2','unavailable',true,true,0,400],
      ['click:3','direct',undefined,true,0,400],
    ]);
    assert.deepEqual(items,pptxSlideSchedule(slide));
    report.schedule=items;
    for (const [i,row] of items.entries()) {
      const one = project(doc,i,1,all.snapshot).pptx;
      assert.equal(one.schedule.total,3);
      assert.deepEqual(one.schedule.items,[row]);
      assert.deepEqual(one.playbackEffects.items,[all.pptx.playbackEffects.items[i]]);
      assert.equal(one.playbackEffects.items[0].timingOnly,row.timingOnly);
    }
    assert.equal(pptxSlideSchedule(slide,false).some(row=>row.enabled),false);
  });
  await test('missing values alone cannot imply a timing-only effect',()=>{
    const [skip] = schedule([variant({timingOnly:undefined})]);
    assert.equal(skip.enabled,false);
    assert.equal(skip.warning,'unavailable-effect');
    assert.equal(skip.timingOnly,undefined);
    const [explicit] = schedule([variant({color:'#354061'})]);
    assert.equal(explicit.playback,'direct');
    assert.equal(explicit.enabled,true);
    assert.equal(explicit.timingOnly,undefined);
    const [fallback] = schedule([variant({preset:'absent',presetClass:'entr',timingOnly:undefined})]);
    assert.equal(fallback.playback,'appear-fallback');
    assert.equal(fallback.enabled,true);
  });
  await test('diagnostics and indefinite predecessors survive timing-only intervals',()=>{
    const [missing,paragraph,loop,next] = schedule([
      variant({targetShapeId:'absent'}),variant({paragraphStart:999}),
      variant({repeatCount:'indefinite'}),variant({trigger:'afterPrevious'}),
    ]);
    assert.deepEqual([missing,paragraph,loop,next].map(item=>[item.enabled,item.warning]),[
      [false,'missing-target'],[false,'missing-paragraph'],[true,'unbounded-repeat'],[false,'unbounded-predecessor'],
    ]);
    assert.equal(loop.end,null);
    assert.equal(next.start,null);
    report.warnings=[missing,paragraph,loop,next].map(row=>row.warning);
  });
  await test('P095 static saved control contains no synthesized click or playback effect',()=>{
    const bytes=readFileSync(control);
    report.control=sha256(bytes);
    assert.equal(report.control,'f1daf27fe7a5999f370373a246b2cdc1b7d828e81ad8fccbf6b13d64dbf2082b');
    const saved=createPptxDocumentSession('P095.pptx',bytes);
    try {
      const {timing,schedule,animations,playbackEffects}=project(saved,0,100).pptx;
      assert.equal(timing.total,1);
      report.controlCounts=[timing,schedule,animations,playbackEffects].map(list=>list.total);
      for (const list of [schedule,animations,playbackEffects]) assert.equal(list.total,0);
    } finally { saved.close(); }
    assert.deepEqual(read(timedSource),original);
    assert.deepEqual(readFileSync(control),bytes);
    writeFileSync(join(output,'timing.json'),JSON.stringify(report,null,2));
  });
} finally { doc.close(); }
