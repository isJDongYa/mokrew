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
import {readFileSync} from 'node:fs';

export async function checkContinuity(b){
  const {initial,page,shapeId,fieldText,go,enter,select,type,commit,canvas,status,frameReady,quick,
    until,frames,click,save,evaluate,ui,ast,verifyDisk,reopen,run,path,sha}=b;
  const title=deck=>fieldText(deck.slides[page-1].elements.find(o=>o.id===shapeId));
  const original=title(initial),later='试A '+original,final='试B '+later;
  const thumb=n=>'.office-nav [data-slide-number="'+n+'"] .slide-surface';
  const observe=async(n,state)=>{
    await frameReady(n,state.revision);
    const id=initial.slides[n-1].id;
    await until(()=>evaluate(`${ui(thumb(n))}?.dataset.documentRevision===${JSON.stringify(String(state.revision))}`),'paint thumbnail at saved revision');
    return evaluate(`(()=>{
      const areas=[${ui(canvas(n))},${ui(thumb(n))}];
      return areas.map(el=>[el.dataset.slideId,Number(el.dataset.documentRevision),Number(el.dataset.astRevision)]);
    })()`).then(revisions=>{
      assert.deepEqual(revisions,Array(2).fill([id,state.revision,state.astRevision]));return revisions;
    });
  };
  const mutate=async(label,text)=>{
    await enter('f2');await select(0);await type(label);await commit(label,text);
    const edited=await status();
    const view=await observe(page,edited);
    await until(()=>evaluate('!document.querySelector(".office-nav [data-thumbnail-status=loading]")'),'pending previews drained');
    await frames();
    await evaluate(`window.__handoffPaint = [${ui(canvas(page))},${ui(thumb(page))}];true`);
    await save('button');
    const saved=await status();
    assert.equal(saved.dirty,false);assert.equal(saved.cleanCursor,edited.cursor);
    assert.equal(saved.astRevision,edited.astRevision);
    assert.equal(saved.version,sha(readFileSync(path)));
    const scene=await observe(page,saved);
    const reused=await evaluate(`(()=>{
      const [surface,paper]=window.__handoffPaint;delete window.__handoffPaint;
      return [surface===${ui(canvas(page))},paper===${ui(thumb(page))}];
    })()`);
    assert.deepEqual(reused,[true,true]);
    await verifyDisk(text);
    return {edited:view,saved:scene,reused,version:saved.version};
  };
  if(page!==1)await go(page);
  run.first=await mutate('试A ',later);
  const n=initial.slides.length;
  await go(n);
  run.last=await observe(n,await status());
  await go(page);
  run.back=await observe(page,await status());
  run.second=await mutate('试B ',final);
  for(const [label,expected,dirty] of [['撤销',later,true],['重做',final,false]]){
    const before=await status();
    await click(quick(label));
    const state=await until(async()=>{const s=await status();return s.revision>before.revision&&s},'history after retained save');
    assert.equal(state.dirty,dirty);assert.equal(title(await ast()),expected);
    await observe(page,state);
    assert.equal(sha(readFileSync(path)),run.second.version);
  }
  await reopen(final);
  run.checks.push('same AST and mounted canvas, fresh thumbnail and page assets, history after two saves');
}
