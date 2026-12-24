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
import {chooseTextTool} from './pptx-selected-text-controls.mjs';
import assert from 'node:assert/strict';
import {readFileSync as read,writeFileSync as write,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {commitSlideText,selectSlideText} from './check-pptx-text-input.mjs';
const setting=process.env.MOKREW_PPTX_417_EDIT;
const fit=setting?.startsWith('fit-');
const trial=fit?setting.slice(4):setting;
const name=trial==='conflict'?'arch07-ambiguous-8b58813103a8.pptx':'arch07-P417-8c10f25f.pptx';
export const markerFixtures=[name];
const sha=b=>createHash('sha256').update(b).digest('hex');
export async function checkMarker(ctx){
  const {openOffice,activeDocument,until,ui,evaluate,call,resize,host,project,tree,shot,savedChecklistSamples,hit,saveDocument,reopenSavedOffice}=ctx;
  const surface='.slide-surface[data-document-page="1"]:not([hidden])';
  const shape=surface+' [data-slide-shape="2"]';
  const title=ui(surface+' [data-slide-text-object="slide:2"]');
  const editor=ui(shape+' [data-slide-inline-editor]');
  const path=join(project,name),digest=()=>sha(read(path));
  const run={trial,fit,name,original:digest(),build:sha(read(join(tree,'tree-lock.json'))),events:[]};
  await resize(1620,970);
  await openOffice(name,surface);
  let id=await activeDocument();
  const provider=host.runtime.tree.startById('mokrew.document.pptx');
  const session=()=>provider.get(id).native;
  const status=()=>host.runtime.dispatch('document.status',{id});
  const snapshot=async(step,expected)=>{
    await until(()=>evaluate(title+'?.textContent.trim()==='+JSON.stringify(expected)),'marker '+step);
    const {revision,cursor,dirty,historyNode,astRevision}=await status();
    const ast=session().ast(),[first,second]=ast.presentation.slides;
    const marker=first.elements.find(c=>c.id==='2');
    assert.equal(marker.text,expected);
    assert.equal(second.elements.find(c=>c.id==='2').text,'CONTROL 417');
    const rect=await evaluate('(()=>{const n='+title+',s='+ui(surface)+';const r=n.getBoundingClientRect(),p=s.getBoundingClientRect();'+
        'return {x:r.x-p.x,y:r.y-p.y,width:r.width,height:r.height,page:[p.width,p.height],inline:!!'+editor+'}})()');
    const event={step,revision,astRevision,cursor,dirty,historyNode,digest:digest(),bounds:marker.bounds,rect,text:marker.text};
    run.events.push(event);
    console.log(step,cursor,JSON.stringify(marker.bounds),expected);
    write(join(savedChecklistSamples,'marker.json'),JSON.stringify(run,null,2));return event;
  };
  const before=await snapshot('open','ALPHA 417');
  const root=session().ast();
  if(trial==='conflict'){
    const input={id,revision:before.revision,requestId:'ambiguous-test',command:{kind:'presentation.setShapeTransform',
      slideId:'256',shapeId:'2',bounds:{...before.bounds,x:1234567}}};
    const st=await status();
    if(st.mode!=='edit'&&await evaluate('!!'+ui('button.document-mode[aria-label="编辑"]:enabled')))
      await hit('try entering editing','button.document-mode[aria-label="编辑"]:enabled');
    const mode=await status();
    const response=await host.runtime.dispatch('tool.invoke',{workspace:ctx.workspace.id,name:'document_edit',input:{...input,revision:mode.revision}})
      .catch(error=>({ok:false,text:error.message}));
    assert.match(response.text,/只读|重复对象 ID 2/u);
    assert.equal(response.ok,false);run.rejected={input,diagnostic:response.text};
    console.log('rejection',response.text.slice(0,143));
    const current=await snapshot('rejected','ALPHA 417');
    assert.equal(current.cursor,before.cursor);assert.equal(current.historyNode,before.historyNode);
    assert.equal(current.dirty,false);
    await shot('ambiguous-rejected');
  }else if(trial!=='open'){
    await hit('edit title','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui(shape)+')'),'mounted title shape');
    if(fit){
      await ctx.mouseClick(shape);
      await hit('home tools','.document-ribbon [role=tab][aria-label="开始"]');
      await chooseTextTool(ctx,'编辑后核对框尺寸');
    }
    await evaluate(ui(shape)+'.focus({preventScroll:true})');
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
    await until(()=>evaluate('document.activeElement==='+editor),'inline title editor');
    await evaluate(selectSlideText(editor,9));
    const focused=await snapshot('focus','ALPHA 417');
    assert.equal(focused.rect.inline,true);
    assert.deepEqual(focused.bounds,before.bounds);assert.equal(focused.cursor,before.cursor);assert.equal(session().ast(),root);
    if(trial!=='focus'){
      await call('Input.insertText',{text:'2'});
      await until(()=>evaluate(editor+'?.textContent.trim()==="ALPHA 4172"'),'input visible before commit');
      assert.equal(session().ast(),root);
      await commitSlideText(ctx);
      if(fit){
        const prompt='dialog.slide-text-fit-dialog[open]';
        await until(()=>evaluate('Boolean('+ui(prompt)+')'),'review measured size');
        run.message=await evaluate(ui(prompt)+'.innerText');
        assert.equal(session().ast(),root);
        assert.equal((await status()).cursor,before.cursor);
        assert.equal(digest(),before.digest);
        await shot('proposed-frame');
        await hit('commit frame and text',prompt+' button[aria-label="调整并提交"]');
      }
      await until(async()=>(await status()).cursor===before.cursor+1,'one new history item');
      const changed=await snapshot('input','ALPHA 4172');
      if(fit){
        assert.ok(changed.bounds.width<before.bounds.width && changed.bounds.height<before.bounds.height);
        assert.equal(changed.bounds.x,before.bounds.x);
        assert.equal(changed.bounds.y,before.bounds.y);
        assert.match(run.message,/25.40 × 2.54.*→/u);
      }
      assert.equal(changed.digest,before.digest);
      assert.equal(changed.dirty,true);
      if(trial==='undo'){
        await hit('undo title input','.office-quick-actions button[aria-label="撤销"]:enabled');
        await until(async()=>(await status()).cursor===before.cursor,'initial cursor');
        const undo=await snapshot('undo','ALPHA 417');
        assert.deepEqual(undo.bounds,before.bounds);
        assert.equal(undo.dirty,false);
        if(fit){
          await hit('redo frame and text','.office-quick-actions button[aria-label="重做"]:enabled');
          await until(async()=>(await status()).cursor===before.cursor+1,'restored transaction');
          const restored=await snapshot('redo','ALPHA 4172');
          assert.deepEqual(restored.bounds,changed.bounds);
          await saveDocument();
          copyFileSync(path,join(savedChecklistSamples,name));
          await reopenSavedOffice(name,surface);
          const old=id;id=await activeDocument();assert.notEqual(id,old);
          const cold=await snapshot('reopen','ALPHA 4172');
          assert.deepEqual(cold.bounds,changed.bounds);
        }
      }else{
        await saveDocument();
        copyFileSync(path,join(savedChecklistSamples,name));
        await reopenSavedOffice(name,surface);
        const old=id;id=await activeDocument();assert.notEqual(id,old);
        const cold=await snapshot('reopen','ALPHA 4172');
        assert.deepEqual(cold.bounds,changed.bounds);assert.notEqual(cold.digest,run.original);
      }
      await shot('marker-'+trial);
      return;
    }
  }
  assert.equal(session().ast(),root);assert.equal(digest(),run.original);
  await shot('marker-'+trial);
}
