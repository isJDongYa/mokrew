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
import { copyFileSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { selectSlideText,commitSlideText } from './check-pptx-text-input.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { oleFile,olePhase,expectedOle,inspectOle,checkOleParts } from './pptx-external-ole-handoff.mjs';

const page=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
export async function checkOleHandoff(ctx,getPath,saveAndReopen){
  const { activeDocument,call,evaluate,host,hit,mouseClick,openOffice,resize,savedChecklistSamples,shot,
    ui,until,valueOf,waitForForm }=ctx;
  const original=readFileSync(getPath());
  const states=[];
  const dispatch=async (op,params={})=>host.runtime.dispatch('document.'+op,{id:await activeDocument(),...params});
  const read=async selector=>(await dispatch('preview',{view:'pptx-agent-ast',selector})).content.pptx;
  const observe=async (label,changed,cursor)=>{
    const {revision}=await until(async()=>{
      const status=await dispatch('status');
      return status.cursor===cursor && status;
    },'P098 undo position for '+label);
    const state=await inspectOle(read,changed);
    states.push({label,revision,cursor,...state});
    return state;
  };
  const navigate=async n=>{
    await hit('show slide '+n,'.office-nav [data-slide-number="'+n+'"]');
    await until(()=>evaluate('Boolean('+ui(page(n))+')'),'paint OLE slide '+n);
  };
  const edit=async ()=>{
    await hit('enter edit mode','.document-mode[aria-label="编辑"]');
    await navigate(1);
  };
  await resize(1780,1060);
  await openOffice(oleFile,page(1));
  await edit();
  const input=await observe('before',false,0);
  if(olePhase==='B'){
    await navigate(2);
    await hit('open the Home tab','.document-ribbon:not([hidden]) [data-office-tab="home"]');
    const shape=page(2)+' [data-slide-shape="3"]';
    const editor=shape+' [data-slide-inline-editor]';
    await delay(300);
    await mouseClick(shape+' [data-slide-text-offset="0"]');
    if(!await evaluate('Boolean('+ui(editor)+')')){
      for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
    }
    await until(()=>evaluate('Boolean('+ui(editor)+')'),'edit existing caption outside OLE');
    await evaluate(selectSlideText(ui(editor),0,input.text.length));
    assert.equal(await evaluate('getSelection().toString()'),input.text);
    await call('Input.insertText',{text:expectedOle(true).text});
    await commitSlideText(ctx);
  }else if(olePhase!=='verify'){
    const frame=page(1)+' [data-slide-shape="4"]';
    await mouseClick(frame);
    await hit('select frame tools','.document-ribbon:not([hidden]) [data-office-tab="shape"]');
    await hit('open native frame position','.document-ribbon:not([hidden]) button[aria-label="位置与尺寸"]:not(:disabled)');
    const property=olePhase==='A'?'x':'y';
    const value=expectedOle(true).position[property]/914400;
    await valueOf('.form-popover input[aria-label="'+property.toUpperCase()+'（英寸）"]',String(value));
    await hit('move without opening the object','.form-popover button[type=submit]');
    await waitForForm();
  }
  if(olePhase!=='verify'){
    await observe('live',true,1);
    for(const [name,changed,cursor] of [['撤销',false,0],['重做',true,1]]){
      await hit(name,'.office-quick-actions button[aria-label="'+name+'"]:not(:disabled)');
      await observe(name,changed,cursor);
    }
    assert.deepEqual(readFileSync(getPath()),original);
    await saveAndReopen({sha256:sha256(original)});
    await edit();
  }
  const state=await observe('reopened',true,0);
  await shot('p098-'+olePhase+'-embedded');
  await navigate(2);
  await shot('p098-'+olePhase+'-caption');
  const final=readFileSync(getPath());
  const result=checkOleParts(original,final,state);
  if(process.env.MOKREW_PPTX_EXTERNAL_SOURCE)assert.deepEqual(readFileSync(process.env.MOKREW_PPTX_EXTERNAL_SOURCE),original);
  if(savedChecklistSamples){
    copyFileSync(getPath(),join(savedChecklistSamples,'handoff.pptx'));
    writeFileSync(join(savedChecklistSamples,'handoff.json'),JSON.stringify({
      input:sha256(original),output:sha256(final),olePhase,states,result,saveAs:process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS==='1',
    },null,2)+'\n');
  }
  ctx.passed('PPTX External P098 native frame position and offline link previews');
}
