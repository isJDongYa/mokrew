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
import { benchTab, hash, prepare, press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {action,stage,page,reader} from './check-pdf-core-metrics-desktop.mjs';
import {exposePdfRibbonCommand as expose,historyStep,key,gesture} from './check-pdf-local-desktop.mjs';

export const fixtures=['pdf-18-annotation-review-and-measurement.pdf'];
const card='.pdf-review-row',search='.pdf-review-list input[aria-label="搜索批注"]';
const pin=card+'[aria-label="Check gate clearance"]';
const mark=stage(1)+' .pdf-selected-annotation';
async function review(ctx,compact,hidden){
  const {ui,evaluate,until,call,hit}=ctx;
  const {query,record,path,persist,source,status}=await prepare(ctx,compact,fixtures[0]);
  const annotations=async()=>(await query('annotations',{lastPage:2})).items.map(x=>x.annotation);
  const before=await annotations();assert.equal(before.length,4);
  const command=async label=>{
    await press(ctx,await expose(ctx,label));
    if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  };
  const inspect=async()=>{
    await benchTab(ctx,'批注');
    if(compact && await evaluate('!!'+ui('.office-nav')+'?.offsetWidth'))
      await press(ctx,'.office-nav '+action('关闭窗格'));
    await command('批注列表');
    await until(()=>evaluate('!!'+ui(pin)+'?.offsetWidth'),'comment card');
  };
  await inspect();
  if(hidden){
    await press(ctx,pin);
    await until(()=>evaluate('!!'+ui(mark)),'select old paper annotation');
    const at=async()=>until(()=>evaluate(`(()=>{
      const r=${ui(stage(1)+' .pdf-surface')}.getBoundingClientRect(),x=r.left+r.width*505/612,y=r.top+r.height*(1-624/792);
      return document.elementFromPoint(x,y)?.closest('.pdf-stage')?.dataset.page==='1'?{x,y}:null;
    })()`),'visible annotation center');
    await record('before-hiding',await at());
    const toggle=async value=>{
      await command(value?'隐藏批注':'显示批注');
      await until(()=>evaluate('!!'+ui('[data-pdf-review-hidden="'+value+'"]')),'visibility '+value);
      await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
    };
    await toggle(true);const p=await at();
    await gesture(ctx,p);
    assert.equal(await evaluate('!!'+ui(mark)),false);
    await record('hidden-old-pin',p);
    await press(ctx,search);
    await call('Input.insertText',{text:'gate clearance'});
    await until(()=>evaluate('!!'+ui(pin)+'?.offsetWidth && document.querySelectorAll(".pdf-review-row").length===1'),'search while hidden');
    assert.equal(await evaluate('!!'+ui(mark)),false);
    await record('hidden-matched');
    await press(ctx,'.pdf-review-list '+action('清除批注筛选'));
    await toggle(false);await gesture(ctx,await at());
    await until(()=>evaluate('!!'+ui(mark)+' && !!'+ui(pin+'[aria-current="true"]')),'restore old hit');
    await record('restored-pin',await at());
    assert.deepEqual(await annotations(),before);
    assert.equal(hash(readFileSync(path)),source);
    assert.equal((await status()).cursor,0);
    return;
  }
  const phrases=['Confirm the outbound label','Record the gate identifier'];
  const quote=phrases.join(' ');
  const mouse=async(type,p)=>call('Input.dispatchMouseEvent',{type,...p,buttons:type==='mouseReleased'?0:1,button:'left',clickCount:1});
  const glyph=async(idx)=>until(()=>evaluate(`(()=>{
    const needle=${JSON.stringify(phrases[idx])};
    const span=[...document.querySelectorAll(${JSON.stringify(stage(1)+' .pdf-text span')})].find(s=>s.textContent===needle);
    if(!span?.firstChild)return;
    const range=document.createRange(),i=${idx} ? needle.length-1 : 0;
    range.setStart(span.firstChild,i);range.setEnd(span.firstChild,i+1);
    const b=range.getBoundingClientRect(),x=b.left+b.width*${idx ? .85 : .15},y=b.top+b.height/2;
    return document.elementFromPoint(x,y)===span?{x,y}:null;
  })()`),'reach first and last visible letters');
  await record('before-quote');
  await command('高亮');
  const start=await glyph(0),end=await glyph(1);
  await mouse('mousePressed',start);await mouse('mouseMoved',end);
  const boxes=await until(()=>evaluate(`(()=>{
    const marks=[...document.querySelectorAll('.pdf-text-markup-preview polygon')];
    return marks.length===2 && marks.map(n=>n.getBoundingClientRect().toJSON());
  })()`),'exactly two preview quads');
  assert.ok(boxes[0].bottom<boxes[1].top);
  await record('quote-pending',end,{start,boxes});
  await mouse('mouseReleased',end);
  const excerpt=card+'[data-excerpt='+JSON.stringify(quote)+']';
  const verify=async()=>{
    const added=(await annotations()).filter(a=>a.subtype==='Highlight');
    assert.equal(added.length,1);
    const points=added[0].quadPoints;
    assert.equal(points.length,16);
    assert.ok(Math.min(...points.slice(0,8).filter((_,i)=>i%2))>Math.max(...points.slice(8).filter((_,i)=>i%2)));
    await until(()=>evaluate('!!'+ui(excerpt)+'?.offsetWidth && '+ui(excerpt)+'?.textContent.includes('+JSON.stringify(quote)+')'),'display both extracted lines on card');
    return points;
  };
  await until(async()=> (await status()).cursor===1,'commit exactly one native annotation');
  const points=await verify();
  await record('committed-quote',end,{quote,points});
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await annotations(),before);
  await historyStep(ctx,'重做',1);assert.deepEqual(await verify(),points);
  await persist('review-quoted');
  await hit('edit reopened document','button.document-mode[aria-label="编辑"]');
  await inspect();assert.deepEqual(await verify(),points);
  await record('reopened-quote',undefined,{quote,points});
}
export const quoteWide=ctx=>review(ctx,false,false);
export const quoteCompact=ctx=>review(ctx,true,false);
export const hiddenWide=ctx=>review(ctx,false,true);
export const hiddenCompact=ctx=>review(ctx,true,true);
