// Compare the Agent timing projection with the scheduler on the same immutable
// slide. The second input must be the genuine 12.1.30324 no-edit P095 control.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { resolve,join } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { timedSource } from './pptx-external-timed-handoff.mjs';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { pptxSlideSchedule } = await load('document/dist/drawing/pptx-timeline.js');
const fixture = join(process.argv[2],timedSource);
const control = process.argv[3];
const original = readFileSync(fixture);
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
  });
  await test('P095 External control contains no synthesized click or playback effect',()=>{
    const bytes=readFileSync(control);
    assert.equal(createHash('sha256').update(bytes).digest('hex'),'f1daf27fe7a5999f370373a246b2cdc1b7d828e81ad8fccbf6b13d64dbf2082b');
    const saved=createPptxDocumentSession('P095.pptx',bytes);
    try {
      const {timing,schedule,animations,playbackEffects}=project(saved,0,100).pptx;
      assert.equal(timing.total,1);
      for (const list of [schedule,animations,playbackEffects]) assert.equal(list.total,0);
    } finally { saved.close(); }
    assert.deepEqual(readFileSync(fixture),original);
  });
} finally { doc.close(); }
