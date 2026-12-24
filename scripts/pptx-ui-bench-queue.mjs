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
// Correctness only. Delay the first outbound save without altering its reply.
import assert from 'node:assert/strict';
import {readFileSync,existsSync} from 'node:fs';
import {join} from 'node:path';

export async function saveQueue(b){
  const {context:{host,openOffice,toggleMax,project},name,names,id,run,scenario,initial,fieldText,shapeId,
    frames,enter,select,type,commit,save,verifyDisk,reopen,path,sha,readInput,evaluate,present,
    editor,until,click,shown,keypress,status,readOnly,canvas,dirty}=b;
  run.diagnostic=true;
  run.artificialBarrier='First document.save request held, excluded from timing statistics';
  const tab=file=>'.tab button.title[aria-label="'+file+'"]';
  const other=names.P052;
  const title=d=>fieldText(d.slides[0].elements.find(s=>s.id===shapeId));
  let expected=title(initial);
  const draft=async marker=>{
    await enter('f2');await select(0);await type(marker);expected=marker+expected;
    assert.equal(await readInput(),expected);
  };
  if(['queueSwitch','queueClose','queueDelayedClose'].includes(scenario))await toggleMax(false);
  if(scenario==='queueSwitch'){
    await openOffice(other,canvas(1));run.otherId=await id();await toggleMax(false);
    await click(tab(name));await shown(readOnly);
    await until(async()=>await id()===run.documentId,'original active');
    run.neighbor=sha(readFileSync(join(project,other)));
  }
  await draft('a');await commit('A',expected);
  const first=await status();
  if(scenario==='queueDelayedClose'||scenario==='queueDelayedAs'){
    run.artificialBarrier='A second participant edits the same AST during a real modal interaction';
    const dialog='.editor-close-dialog[open]',picker='dialog.path-picker[open]';
    const target='pptx-bench-version-lock.pptx';
    if(scenario==='queueDelayedClose'){
      await click(tab(name)+' ~ .tab-close');await shown(dialog);
    }else{
      await click('.document-ribbon:not([hidden]) .office-file-menu');
      await click('[role=menuitem][aria-label="另存为"]');
      const input=picker+' .path-picker-details input[type=text]';
      await shown(input);await b.context.valueOf(input,target);
    }
    const updated=await host.runtime.dispatch('document.command',{id:run.documentId,revision:first.revision,
      command:{kind:'presentation.replaceText',slideId:initial.slides[0].id,search:expected,replacement:'z'+expected}});
    run.intervening={from:first.revision,to:updated.revision};
    assert.ok(updated.revision>first.revision);
    expected='z'+expected;
    if(scenario==='queueDelayedClose'){
      await click(dialog+' button[aria-label="保存并关闭"]');
      await until(()=>evaluate('document.querySelector("#notice")?.textContent?.includes("重新读取")'),'close rejected',6000);
    }else{
      await click(picker+' .path-picker-accept:not(:disabled)');
      await until(()=>evaluate(b.ui(picker+' .path-picker-error')+'?.textContent?.includes("重新读取")'),'Save As rejected',6000);
      await keypress('Escape',27);
    }
    assert.equal(sha(readFileSync(path)),run.source);assert.equal(await id(),run.documentId);
    assert.equal(existsSync(join(project,target)),false);assert.equal((await status()).dirty,true);
    assert.equal(title(await b.ast()),expected);
    await b.frameReady(1,updated.revision);
    if(scenario==='queueDelayedClose')await toggleMax(true);
    await save('button');await verifyDisk(expected);await reopen(expected);
    run.checks.push('obsolete modal confirmation rejected, fresh revision saved and reopened');
    return;
  }
  await assert.rejects(host.runtime.dispatch('document.save',{id:run.documentId,revision:run.initialRevision}),/当前文档版本已变化|重新读取/u);
  assert.equal(sha(readFileSync(path)),run.source);assert.equal((await status()).revision,first.revision);
  run.checks.push('stale revision rejected before first write');
  await evaluate(`(()=>{
    const send=window.fetch;
    const state=window.__saveQueue={requests:[],restore:()=>window.fetch=send};
    window.fetch=async function(url,init){
      const data=url==='/api/action'&&typeof init?.body==='string'&&JSON.parse(init.body);
      if(data?.action!=='document.save')return send.call(this,url,init);
      const entry={id:data.args.id,revision:data.args.revision};
      state.requests.push(entry);
      if(state.requests.length===1)await new Promise(resolve=>state.release=resolve);
      const result=await send.call(this,url,init);
      entry.status=result.status;
      return result;
    };
  })()`);
  const shortcut=()=>keypress('s',83,4,'KeyS');
  const requests=()=>evaluate('window.__saveQueue.requests');
  const release=()=>evaluate('window.__saveQueue.release?.()');
  try{
    await shortcut();
    await until(()=>evaluate('!!window.__saveQueue.release'),'hold first save',4000);
    await shortcut();await frames();
    assert.deepEqual(await requests(),[{id:run.documentId,revision:first.revision}]);
    run.checks.push('same revision coalesced');
    if(scenario==='queueNotes'){
      const notes='.office-notes:not([hidden]) textarea[aria-label="讲者备注"]';
      await shown(notes);
      await evaluate(b.ui(notes)+'.focus();'+b.ui(notes)+'.setSelectionRange(0,0)');
      const original=await evaluate(b.ui(notes)+'.value');
      await b.inputText('N');await shortcut();
      await evaluate(b.ui(notes)+'.focus();'+b.ui(notes)+'.setSelectionRange(0,0)');
      await b.inputText('V');await shortcut();await frames();
      run.note='VN'+original;
      assert.equal(await evaluate(b.ui(notes)+'.value'),run.note);
      await release();
      await until(async()=>{const r=await requests();return r.length>=2&&r.every(q=>q.status===200)&&!(await status()).dirty&&!await present(dirty)},'note saves',15000);
      run.serialized=await requests();
      const stored=await verifyDisk(expected),cold=await reopen(expected);
      for(const d of [stored,cold])assert.equal(d.slides[0].notes.text,run.note);
      run.checks.push('two note commits during a pending save survive reload');
      return;
    }
    if(scenario==='queueIdle')await enter('f2');
    else await draft('b');
    if(scenario==='queueDraft'||scenario==='queueIdle'){
      await release();
      await until(()=>evaluate('!document.querySelector(".slide-activity-status:not([hidden])")'),'first save settled',6000);
      assert.ok(await present(editor));assert.equal(await readInput(),expected);
      if(scenario==='queueIdle'){
        assert.equal(await present(dirty),false,'clean save must clear the marker even when focus returned to the box');
        await select(0);await type('b');expected='b'+expected;
      }else{
        assert.ok(await present(dirty));
      }
      assert.equal(title(await verifyDisk()),expected.slice(1));
      await save('shortcut');
      run.checks.push('first save preserved a new unsaved editor and keystroke');
    }else{
      await shortcut();await frames();
      assert.equal((await requests()).length,1);assert.ok(await present(dirty));
      if(scenario==='queueSwitch')await click(tab(other));
      if(scenario==='queueClose')await click(tab(name)+' ~ .tab-close');
      if(scenario==='queueLatest'){
        // A still-committing text box is intentionally locked. A third
        // request can target an independent native text box on this page.
        const neighbor=b.shape(1,'3');
        await evaluate(b.ui(neighbor)+'.focus({preventScroll:true})');
        await keypress('F2',113);await shown(neighbor+' '+editor);
        await select(0);await type('c');await shortcut();
      }
      await release();
    }
    const n=scenario==='queueLatest'?3:2;
    await until(async()=>{const r=await requests();return r.length===n&&r.every(v=>v.status===200)},'all writes',12000);
    run.serialized=await requests();
    assert.ok(run.serialized.every((entry,i,arr)=>entry.id===run.documentId&&(!i||entry.revision>arr[i-1].revision)));
    run.checks.push('distinct revisions written in sequence to original identity');
    if(scenario==='queueSwitch'){
      await until(async()=>await id()===run.otherId,'other active',5000);
      assert.equal(sha(readFileSync(join(project,other))),run.neighbor);
      assert.equal((await status()).dirty,false);
      await click(tab(name));await until(async()=>await id()===run.documentId,'switch back');
      await toggleMax(true);
    }
    if(scenario==='queueClose'){
      await until(async()=>!await present(tab(name)),'close after save queue',5000);
      assert.equal(await present('.editor-close-dialog[open]'),false);await openOffice(name,canvas(1));
    }
    await until(async()=>!(await status()).dirty&&!await present(dirty),'all writes clean',5000);
    const stored=await verifyDisk(expected),cold=await reopen(expected);
    if(scenario==='queueLatest'){
      const caption=deck=>fieldText(deck.slides[0].elements.find(s=>s.id==='3'));
      assert.equal(caption(stored),'c'+caption(initial));assert.equal(caption(cold),caption(stored));
    }
  }finally{
    run.attempted=await requests();await release();await evaluate('window.__saveQueue.restore()');
  }
}
