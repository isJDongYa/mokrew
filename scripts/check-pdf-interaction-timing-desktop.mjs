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
import { readFileSync, writeFileSync } from 'node:fs';
import { release } from 'node:os';
import { join } from 'node:path';
import { setTimeout } from 'node:timers/promises';

const fixture='pdf-01-operations-report.pdf';
export const pdfInteractionTimingFixtures=[fixture];

export async function checkPdfInteractionTimingDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  resize,savedChecklistSamples,shot,ui,until}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const block=stage+' .pdf-text-block-transform';
  const input=stage+' .pdf-inline-text-input';
  const history=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const escape=async()=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  };
  const mouse=(type,point,clickCount=1)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',
    buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:clickCount});
  const point=expression=>until(()=>evaluate('(() => {const node='+expression+';if(!node)return;'
    +'const b=node.getBoundingClientRect(),x=b.left+Math.min(b.width/2,22),y=b.top+b.height*.57;'
    +'return node.contains(document.elementFromPoint(x,y)) && {x,y};})()'),'find the exact visible PDF glyph or control');
  const heading='[...document.querySelectorAll('+JSON.stringify(stage+' [data-pdf-inline-text-target]')+')]'
    +'.find(node=>node.textContent==="Operations report")';
  const handle=block+' [data-pdf-text-block-handle="move"]';
  const original=readFileSync(join(project,fixture));
  await call('Page.bringToFront');
  await resize(1540,1020);
  await openOffice(fixture,canvas);
  await hit('fit the native witness page','button[aria-label="适应整页"]');
  await hit('show the editable native PDF targets','button.document-mode[aria-label="编辑"]');
  await hit('open the PDF content tools','[role=tab][aria-label="编辑"]');
  const before=await history();
  await evaluate(`(() => {
    const metrics={selection:[],typing:[],dragFrames:[],dragEvents:0,drafts:[],stage:${ui(stage)}};
    let sample, beforePaint, frame, last;
    const fetch=window.fetch;
    window.fetch=async (url,options)=>{
      if (!String(url).endsWith('/api/action') || typeof options?.body!=='string'
        || JSON.parse(options.body)?.args?.view!=='inline-text-draft') return fetch(url,options);
      const record={start:performance.now(),input:sample?.start};
      metrics.drafts.push(record);
      try {
        const result=await fetch(url,options);
        record.status=result.status;
        return result;
      } finally { record.response=performance.now(); }
    };
    const listener=event=>{
      if (sample && !sample.start && event.isTrusted) sample.start=performance.now();
    };
    const observer=new MutationObserver(()=>{
      if (!sample?.start || beforePaint) return;
      const node=metrics.stage.querySelector(sample.selector);
      if (!node || node===sample.before) return;
      const current=sample;
      beforePaint=requestAnimationFrame(()=>{
        beforePaint=undefined;
        metrics[current.kind].push(performance.now()-current.start);
        if (current.kind==='typing') {
          const record=metrics.drafts.find(item=>item.input===current.start);
          if (record) record.paint=performance.now();
        }
        if (sample===current) sample=undefined;
      });
    });
    observer.observe(metrics.stage,{subtree:true,childList:true});
    metrics.stage.addEventListener('pointerup',listener,true);
    metrics.stage.addEventListener('input',listener,true);
    const movement=event=>{ if (frame!==undefined && event.buttons&1) metrics.dragEvents++; };
    document.addEventListener('pointermove',movement,true);
    const tick=now=>{
      if (last!==undefined) metrics.dragFrames.push(now-last);
      last=now;
      frame=requestAnimationFrame(tick);
    };
    window.pdfInteractionTiming={
      metrics,
      arm(kind,selector){sample={kind,selector,before:metrics.stage.querySelector(selector)};},
      drag(){frame=requestAnimationFrame(tick);},
      stop(){cancelAnimationFrame(frame);frame=undefined;},
      exit(){observer.disconnect();document.removeEventListener('pointermove',movement,true);
        metrics.stage.removeEventListener('pointerup',listener,true);metrics.stage.removeEventListener('input',listener,true);
        window.fetch=fetch;}
    };
  })()`);
  const found=await point(heading);
  const bounds=await evaluate(ui(stage)+'.getBoundingClientRect().toJSON()');
  for (let index=0;index<12;index++) {
    const empty={x:bounds.left+bounds.width*.76,y:bounds.top+bounds.height*.5};
    await mouse('mousePressed',empty); await mouse('mouseReleased',empty);
    await until(()=>evaluate('!'+ui(block)),'clear the preceding text selection');
    await evaluate(`window.pdfInteractionTiming.arm('selection','.pdf-text-block-transform')`);
    await mouse('mousePressed',found); await mouse('mouseReleased',found);
    await until(()=>evaluate('window.pdfInteractionTiming.metrics.selection.length==='+(index+1)),'record the next painted text selection');
  }
  const from=await point(ui(handle));
  await mouse('mousePressed',from);
  await evaluate('window.pdfInteractionTiming.drag()');
  const start=Date.now();
  while (Date.now()-start<5000) {
    const progress=(Date.now()-start)/1000;
    await mouse('mouseMoved',{x:from.x+8+Math.sin(progress*2)*55,y:from.y+10+Math.cos(progress*2)*18});
    await setTimeout(8);
  }
  await evaluate('window.pdfInteractionTiming.stop()');
  await shot('pdf-timing-five-second-native-drag');
  await escape();
  await mouse('mouseReleased',from);
  await until(()=>evaluate('!'+ui(block+'[data-pdf-text-block-dragging]')),'cancel the gesture with no surviving drag frame');
  assert.equal(await history(),before);
  for (const click of [1,2]) { await mouse('mousePressed',found,click); await mouse('mouseReleased',found,click); }
  await until(()=>evaluate('document.activeElement==='+ui(input)),'activate the native typing measurement');
  await evaluate(ui(input)+'.setSelectionRange('+ui(input)+'.value.length,'+ui(input)+'.value.length)');
  for (let index=0;index<12;index++) {
    await evaluate(`window.pdfInteractionTiming.arm('typing','canvas.pdf-inline-page-preview')`);
    await call('Input.insertText',{text:(index%3===0?' ':'a')});
    await until(()=>evaluate('window.pdfInteractionTiming.metrics.typing.length==='+(index+1)),'record the next visible native draft raster');
  }
  await escape();
  assert.equal(await history(),before);
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  const environment=await evaluate(`({theme:document.documentElement.dataset.theme,language:document.documentElement.lang,
    width:innerWidth,height:innerHeight,devicePixelRatio,visibility:document.visibilityState,windowFocused:document.hasFocus(),
    zoom:${ui('.pdf-zoom-status')}.textContent})`);
  const values=await evaluate(`(() => {const timing=window.pdfInteractionTiming;timing.exit();
    const {selection,typing,dragFrames,dragEvents,drafts}=timing.metrics;delete window.pdfInteractionTiming;
    return {selection,typing,dragFrames,dragEvents,drafts};})()`);
  const p95=values=>Number([...values].sort((a,b)=>a-b)[Math.ceil(values.length*.95)-1].toFixed(2));
  assert.ok(values.dragFrames.length>50 && values.dragEvents>50);
  const report={fixture,osRelease:release(),environment,...values,
    p95:{selection:p95(values.selection),typing:p95(values.typing),dragFrameInterval:p95(values.dragFrames)}};
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pdf-interaction-timing.json'),JSON.stringify(report,null,2)+'\n');
  console.log('Measured PDF selection, actual native typing preview and drag frame intervals in milliseconds.', JSON.stringify(report.p95));
}
