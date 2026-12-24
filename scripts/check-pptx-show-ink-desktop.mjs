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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { unzipSync } from 'fflate';

const file='pptx-69-image-only-shoreline-report.pptx';
export const pptxShowInkFixtures=[file];
const ribbon='.document-ribbon:not([hidden])';
const show='.office-slideshow[open]';
const stage=show+' .office-slideshow-stage';
const surface=stage+' .slide-surface';
const page='.document-body .slide-surface[data-document-page="1"]';
const menu=show+' .office-show-menu';
const layer=surface+' .office-slide-ink-layer';
const marker=surface+' .office-slide-focus-marker:not([hidden])';
const control=(scope,label)=>scope+' button[aria-label="'+label+'"]:not(:disabled)';

export async function checkPptxShowInkDesktop(context) {
  const {activeDocument,openOffice,reopenSavedOffice,saveDocument,project,call,evaluate,mouseClick,mousePoint,ui,until,resize,
    shot,passed,host,savedChecklistSamples}=context;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const deck=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation;
  const inkCount=async()=>(await deck()).slides.map(s=>s.elements.filter(item=>item.type==='ink').length);
  const key=async(key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const escape=()=>key('Escape',27);
  const move=(x,y)=>call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y});
  const press=(type,pt,button='left')=>call('Input.dispatchMouseEvent',{type,...pt,button,buttons:type==='mouseReleased'?0:button==='left'?1:2,clickCount:1});
  const click=async selector=>{
    await until(()=>evaluate('Boolean('+ui(selector)+')'),'show '+selector);
    if (selector.startsWith(menu)) {
      await evaluate(ui(selector)+'.scrollIntoView({block:"nearest"})');
      await until(()=>evaluate(`(() => { const b=${ui(selector)},r=b.getBoundingClientRect();
        return b.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)); })()`),'menu item is reachable '+selector);
    }
    await mouseClick(selector);
  };
  const open=async (...names)=>{
    const pt=await mousePoint(stage);
    await press('mousePressed',pt,'right');await press('mouseReleased',pt,'right');
    for(const name of names) await click(control(menu,name));
  };
  const pen=(...commands)=>open('墨迹画笔',...commands);
  const focus=(...commands)=>open('演示焦点',...commands);
  const screen=name=>open('屏幕',name);
  const view=()=>evaluate(ui(surface)+'.getBoundingClientRect().toJSON()');
  const marks=()=>evaluate(`[...${ui(layer)}.children].map(p=>({width:+p.getAttribute('stroke-width'),
    point:p.getAttribute('points'),alpha:+getComputedStyle(p).opacity,color:p.getAttribute('stroke'),visible:getComputedStyle(p).visibility}))`);
  const size=async count=>until(async()=>{const values=await marks();return values.length===count && values},'visible marks '+count);
  const select=async n=>{
    await key(n===1?'ArrowLeft':'ArrowRight',n===1?37:39);
    await until(()=>evaluate(ui(stage)+'.dataset.slideId=== "'+(255+n)+'"'),'select page '+n);
  };
  const coords=(r,x,y)=>({x:r.x+x*r.width,y:r.y+y*r.height});
  const draw=async(y,cancel=false)=>{
    const r=await view();
    await press('mousePressed',coords(r,.12,y));
    await press('mouseMoved',coords(r,.24,y+.02));
    await press('mouseMoved',coords(r,.45,y));
    if(cancel) {
      const pending=await until(()=>evaluate(ui(layer+' [data-live-ink]')+'?.getAttribute("points")?.split(" ").length===5'),'see live rectangle');
      assert.equal(pending,true);
      await escape();
      assert.equal(await evaluate('Boolean('+ui(layer+' [data-live-ink]')+')'),false);
    }
    await press('mouseReleased',coords(r,.68,y+.03));
  };
  await resize(1600,980);
  await openOffice(file,page);
  await click('.document-mode[aria-label="编辑"]');
  await click(ribbon+' [role=tab][aria-label="放映"]');
  const initial=await status();
  await click(control(ribbon,'从头放映'));
  const picture=surface+' [data-presentation-shape="5"] img.preview-image';
  await until(()=>evaluate(ui(picture)+'?.naturalWidth===920'),'decode 920 px slide image');
  const point=await mousePoint(picture);
  await press('mousePressed',point,'right');await press('mouseReleased',point,'right');
  await click(control(menu,'图片预览'));
  const preview=await until(()=>evaluate(`(() => {
    const screen=${ui(show+' .office-show-card img')}, picture=${ui(picture)};
    return screen?.naturalWidth>0 && screen.currentSrc===picture.currentSrc &&
      {width:screen.naturalWidth,height:screen.naturalHeight,alt:screen.alt};
  })()`),'render the exact image under the pointer');
  await escape();
  assert.equal(await evaluate('document.activeElement==='+ui(stage)),true);
  await pen('圆珠笔');
  await draw(.15);
  const first=await size(1);
  assert.equal(first[0].width,2.5);
  const path=first[0].point.split(' ').map(pair=>pair.split(',').map(Number));
  assert.ok(path.length>=4 && path[0][0]<path.at(-1)[0]);
  const viewBox=await evaluate(ui(layer)+'.viewBox.baseVal.width');
  assert.ok(Math.abs(path.at(-1)[0]/viewBox-.68)<.003);
  await pen('墨迹颜色','蓝色');
  await pen('水彩笔');
  await draw(.3);
  await draw(.3);
  const middle=await size(3);
  assert.deepEqual(middle[0],first[0]);
  assert.deepEqual(middle[1],middle[2]);
  assert.deepEqual([middle[1].alpha,middle[1].width,middle[1].color],[.6,6,'#1264DC']);
  await pen('墨迹颜色','黄色');
  await pen('荧光笔');
  await draw(.44);
  const high=await size(4);
  assert.deepEqual([high[3].alpha,high[3].width,high[3].color],[.38,14,'#FFDD14']);
  assert.deepEqual(high.slice(0,3),middle);
  await pen('绘制形状','矩形');
  await draw(.59,true);
  assert.deepEqual(await marks(),high);
  for (const [name,y,n] of [['直线',.54,2],['矩形',.64,5],['椭圆',.75,97]]) {
    await pen('绘制形状',name);
    await draw(y);
    assert.equal((await marks()).at(-1).point.split(' ').length,n);
  }
  const before=await size(7);
  await shot('pptx-show-menu-ink-and-outlines');
  await pen('橡皮擦');
  const target=coords(await view(),.24,.32);
  await press('mousePressed',target);await press('mouseReleased',target);
  const erased=await size(6);
  assert.deepEqual(erased,[...before.slice(0,2),...before.slice(3)]);
  await click(control(show,'撤销墨迹'));
  assert.deepEqual(await size(7),before);
  await click(control(show,'重做墨迹'));
  assert.deepEqual(await size(6),erased);
  await screen('隐藏放映墨迹');
  assert.ok((await marks()).every(m=>m.visible==='hidden'));
  await screen('恢复放映墨迹');
  assert.deepEqual(await marks(),erased);
  await pen('箭头');
  assert.equal(await evaluate(ui(control(show,'放映墨迹笔'))+'.getAttribute("aria-pressed")'),'false');
  await select(2);
  await pen('圆珠笔');await draw(.25);await draw(.32);
  await size(2);
  await pen('擦除全部墨迹');
  await size(0);
  await click(control(show,'撤销墨迹'));await size(2);
  await click(control(show,'重做墨迹'));await size(0);
  await select(1);
  assert.deepEqual(await marks(),erased);
  await pen('箭头');
  const cursor=()=>evaluate('getComputedStyle('+ui(surface)+').cursor');
  await pen('箭头选项','始终隐藏');
  assert.equal(await cursor(),'none');
  await pen('箭头选项','始终可见');
  assert.notEqual(await cursor(),'none');
  await pen('箭头选项','自动隐藏');
  await move(point.x,point.y);
  await delay(2350);
  assert.equal(await cursor(),'none');
  await move(point.x+10,point.y);
  assert.notEqual(await cursor(),'none');
  await pen('箭头选项','始终可见');
  const lenses=[];
  for(const type of ['激光笔','聚光灯','放大镜']) {
    await focus(type);
    if(type==='激光笔') await focus('激光笔颜色','绿色');
    else if(type==='聚光灯') {await focus('遮罩','85%');await focus('聚光灯尺寸','320 px')}
    else {await focus('放大倍数','3×');await focus('放大镜尺寸','160 px')}
    const track=async (x,y)=>{
      const pt=coords(await view(),x,y);
      await move(pt.x,pt.y);
      const sample=await until(()=>evaluate(`(() => {
        const marker=${ui(marker)};if(!marker)return;
        const r=marker.getBoundingClientRect(),s=getComputedStyle(marker);
        if(Math.abs(r.left+r.width/2-${pt.x})>1.5 || Math.abs(r.top+r.height/2-${pt.y})>1.5)return;
        const copy=marker.firstElementChild;
        const zoomed=copy?.getBoundingClientRect(), source=marker.parentElement.getBoundingClientRect();
        const lens=copy?{scaleX:zoomed.width/source.width,scaleY:zoomed.height/source.height,
          centerX:(r.x+r.width/2-zoomed.x)/zoomed.width,centerY:(r.y+r.height/2-zoomed.y)/zoomed.height,
          clipped:s.overflow,inert:copy.inert,containsPlayer:!!copy.querySelector('video,audio'),
          page:marker.closest('[data-slide-id]')?.dataset.slideId}:undefined;
        return {x:r.left,y:r.top,width:r.width,color:s.backgroundColor,mask:s.boxShadow,lens,
          clip:getComputedStyle(marker.closest('.office-slideshow-viewport')).overflow};
      })()`),'follow the pointer '+type);
      assert.equal(sample.clip,'hidden');
      if(type==='激光笔') assert.equal(sample.color,'rgb(28, 165, 107)');
      else if(type==='聚光灯') {assert.equal(sample.width,320);assert.match(sample.mask,/0\.85/u)}
      else {
        assert.equal(sample.width,160);
        const {scaleX,scaleY,centerX,centerY,clipped,inert,containsPlayer}=sample.lens;
        assert.ok(Math.abs(scaleX-3)<.002 && Math.abs(scaleY-3)<.002,JSON.stringify(sample));
        assert.ok(Math.abs(centerX-x)<.003 && Math.abs(centerY-y)<.003,JSON.stringify({sample,x,y}));
        assert.equal(clipped,'hidden');
        assert.equal(inert,true);
        assert.equal(containsPlayer,false);
        if(x<.01) assert.ok(sample.x<sample.width/2);
      }
      lenses.push({type,sample});
    };
    await track(.45,.55);await track(.002,.003);
    await select(2);await track(.84,.31);
    await escape();
    assert.equal(await evaluate('Boolean('+ui(marker)+')'),false);
    assert.equal(await evaluate('Boolean('+ui(show+' .office-show-lens-copy')+')'),false);
    await select(1);
  }
  assert.deepEqual(await marks(),erased);
  assert.equal((await status()).revision,initial.revision);
  await open('结束放映');
  await until(()=>evaluate('Boolean('+ui(control(show,'保留墨迹'))+')'),'offer to save ink');
  await escape();
  assert.deepEqual(await marks(),erased);
  assert.equal((await status()).revision,initial.revision);
  await open('结束放映');
  await click(control(show,'保留墨迹'));
  await until(()=>evaluate('!'+ui(show)),'exit the show');
  const focusAfter=await evaluate('document.activeElement?.getAttribute("aria-label")');
  assert.equal(focusAfter,'从头放映');
  await until(async()=>(await inkCount())[0]===6,'commit all six marks');
  assert.deepEqual((await inkCount()).slice(0,2),[6,0]);
  assert.equal((await status()).cursor,initial.cursor+1);
  await click(control('.office-quick-actions','撤销'));
  await until(async()=>(await inkCount())[0]===0,'undo all six marks at once');
  await click(control('.office-quick-actions','重做'));
  await until(async()=>(await inkCount())[0]===6,'redo all six marks at once');
  await saveDocument();
  await reopenSavedOffice(file,page);
  assert.deepEqual((await inkCount()).slice(0,2),[6,0]);
  const retained=await evaluate(`[...${ui(page)}.querySelectorAll('.office-slide-ink polyline')].map(n=>({
    width:+n.getAttribute('stroke-width'),color:n.getAttribute('stroke'),alpha:+getComputedStyle(n).opacity}))`);
  assert.equal(retained.length,6);
  for(const [i,saved] of retained.entries()) {
    assert.ok(Math.abs(saved.width-erased[i].width)<.001);
    assert.equal(saved.alpha,erased[i].alpha);
    assert.equal(saved.color,erased[i].color);
  }
  const bytes=readFileSync(join(project,file)), pkg=unzipSync(bytes);
  const traces=Object.keys(pkg).filter(name=>name.startsWith('ppt/ink/') && name.endsWith('.xml'));
  assert.equal(traces.length,6);
  for (const transparency of [40,62]) assert.equal(traces.filter(name=>Buffer.from(pkg[name]).toString().includes('name="transparency" value="'+transparency+'"')).length,1);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'show-ink.json'),JSON.stringify({file,preview,first,middle,high,before,erased,lenses,retained,traces,focusAfter},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'show-ink.pptx'),bytes);
  }
  passed('U-H23','U-H24','U-H25','U-H26','U-H27','U-H28','U-H29','U-H30','U-H31','U-H32','U-H33','U-H34','U-H42','U-H46','U-H49');
}
