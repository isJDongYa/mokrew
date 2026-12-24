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
import { tableDriver } from './check-pptx-table-menu-desktop.mjs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

export const carouselFixtures=['pptx-23-picture-editing-and-shared-assets.pptx'];
const paper='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const shape=id=>paper+' [data-slide-shape="'+id+'"]';
const dialog='dialog[aria-label="多图轮播"][open] ';
const stage=dialog+'.pptx-carousel-stage';
const button=name=>'button[aria-label="'+name+'"]';
const select=(group,option)=>dialog+'[aria-label="'+group+'"] button[value="'+option+'"]';

export async function checkPptxPictureCarouselDesktop(context) {
  const {hit,mouseClick,evaluate,ui,shot,until}=context;
  const describe=items=>items.filter(el=>el.type==='image').map(el=>({
    id:el.id,source:el.resourceId,crop:el.crop,rotation:el.rotation,bounds:el.bounds,
  }));
  const {deck}=pptxGuideDesktopDriver(context);
  const {tab,tool,wait,commit,finish,nextFrame,status,current,cancel}=await tableDriver(context,
    'pictureCarousel',carouselFixtures[0],1,describe);
  const measure=[];
  const old=await status(),original=await current();
  const screenshot=async name=>shot('pptx-pictureCarousel-'+name);
  const preview=async name=>mouseClick(dialog+button(name));
  const choose=async(group,value)=>{
    const option=select(group,value);
    await evaluate(ui(option)+'.scrollIntoView({block:"nearest"})');
    await mouseClick(option);
    assert.equal(await evaluate(ui(option)+'.getAttribute("aria-pressed")'),'true');
  };
  const open=async()=>{
    await tab('图片工具');
    await tool('多图轮播');
    await wait(stage,'open carousel');
  };
  const animations=async()=>evaluate('Array.from('+ui(stage)+'.children,e=>e.getAnimations().map(a=>a.playState))');
  await hit('select rotated cropped picture',shape(5));
  await open();
  await choose('样式','alternate');
  await screenshot('alternate');
  await choose('分类','row');
  await choose('样式','arc');
  await screenshot('arc');
  await choose('样式','center');
  const layout=await evaluate('Array.from('+ui(stage)+'.children,e=>e.getBoundingClientRect().toJSON())');
  assert.equal(layout.length,3);
  assert.ok(layout[0].x<layout[2].x&&layout[2].x<layout[1].x&&layout[2].width>layout[1].width);
  await choose('切换','onClick');
  await preview('预览效果');
  await new Promise(r=>setTimeout(r,450));
  assert.deepEqual(await animations(),[[],[],[]]);
  await mouseClick(stage);
  await until(async()=>(await animations()).every(([state])=>state==='running'),'run on first click');
  await preview('停止');
  assert.deepEqual(await animations(),[[],[],[]]);
  await choose('切换','afterPrevious');
  const timed=async(speed,duration,count)=>{
    if(speed)await choose('速度',speed);
    await choose('轮播次数',count);
    await preview('预览效果');
    await evaluate(`(()=>{window.carouselMeasure=null;void(async()=>{
      const frame=${ui(stage)}, cards=[...frame.children], clips=cards.map(node=>node.getAnimations()[0]);
      if(clips.some(clip=>!clip))return {missing:true};
      const done=Promise.all(clips.map(a=>a.finished.then(()=>performance.now())));
      const timing=clips.map(clip=>clip.effect.getComputedTiming());
      const start=performance.now()-Number(clips[0].currentTime);
      const seen=new Set();
      let left=Infinity, right=-Infinity, clipped=false;
      const rect=frame.getBoundingClientRect();
      while(clips[0].playState==='running') {
        const current=clips[0].effect.getComputedTiming().currentIteration;
        if(current!==null)seen.add(current);
        for(const item of cards){
          const r=item.getBoundingClientRect();
          left=Math.min(left,r.left-rect.left);
          right=Math.max(right,r.right-rect.right);
          if(r.right<rect.left||r.left>rect.right)clipped=true;
        }
        await new Promise(r=>requestAnimationFrame(r));
      }
      const stops=await done;
      return {elapsed:stops[0]-start,wall:performance.now()-start,timing:timing.map(t=>[t.duration,t.iterations]),seen:[...seen],
        left,right,clipped,overflow:getComputedStyle(frame).overflow};
    })().then(sample=>window.carouselMeasure=sample,error=>window.carouselMeasure={error:String(error)})})()`);
    await new Promise(r=>setTimeout(r,duration*count));
    const sample=await until(()=>evaluate('window.carouselMeasure'),'actual finished carousel');
    assert.ok(sample.timing,JSON.stringify(sample));
    assert.deepEqual(sample.timing,Array(3).fill([duration,count]));
    assert.ok(Math.abs(sample.elapsed-duration*count)<Math.max(650,duration/4),JSON.stringify(sample));
    assert.deepEqual(sample.seen,Array.from({length:count},(_,i)=>i));
    assert.ok(sample.clipped&&sample.left<0&&sample.right>0&&sample.overflow==='hidden');
    assert.deepEqual(await animations(),[[],[],[]]);
    measure.push({speed,count,...sample});
    console.log(speed,count,sample.elapsed);
  };
  for(const [speed,duration] of [['slow',4200],['verySlow',6000],['normal',3000],['fast',1800]])await timed(speed,duration,1);
  for(const count of [2,5,10])await timed(undefined,1800,count);
  await choose('轮播次数',1);
  await screenshot('center');
  await preview('取消');
  assert.equal((await status()).revision,old.revision);
  assert.equal((await status()).cursor,old.cursor);
  assert.deepEqual(await current(),original);
  await wait(shape(5)+'.office-active-object','keep source selected');
  await open();
  await choose('分类','row');
  await choose('切换','onClick');
  await choose('轮播次数',2);
  const timeline=async()=>(await deck()).slides[0].animations.map(({targetShapeId,trigger,durationMs,repeatTimes,motionPath})=>
    ({targetShapeId,trigger,durationMs,repeatTimes,motionPath}));
  let saved;
  await commit('native',()=>preview('应用轮播'),async(before,after)=>{
    assert.equal(after.length,before.length+2);
    const cards=after.slice(-3),center=cards.at(-1);
    assert.equal(center.id,'5');
    assert.ok(cards[0].bounds.width<center.bounds.width&&cards[0].bounds.x<center.bounds.x&&cards[1].bounds.x>center.bounds.x);
    for(const c of cards){
      assert.equal(c.rotation,center.rotation);
      assert.deepEqual(c.crop,center.crop);
      assert.equal(c.source,center.source);
    }
    saved=await timeline();
    assert.deepEqual(saved.map(a=>a.targetShapeId),cards.map(c=>c.id));
    assert.ok(saved.every(a=>a.repeatTimes===2&&a.durationMs===3000&&a.motionPath.startsWith('M 0 0 ')));
    return {saved,layout};
  });
  assert.deepEqual(await timeline(),saved);
  const ids=['U-O04','U-S67','U-S68','U-S69','U-S70','U-S71','U-S72'];
  await finish([],{measure,saved},(changed,before,after)=>{
    assert.ok(changed.every(k=>k==='ppt/slides/slide1.xml'||k==='ppt/slides/_rels/slide1.xml.rels'),JSON.stringify(changed));
    const xml=Buffer.from(after['ppt/slides/slide1.xml']).toString();
    assert.equal(xml.match(/<p:animMotion\b/g)?.length,3);
  });
  assert.deepEqual(await timeline(),saved);
  for(const effect of saved){
    await hit('select a separate carousel object',shape(effect.targetShapeId));
    await wait(shape(effect.targetShapeId)+'.office-active-object','select picture');
  }
  await tab('放映');await tool('从当前页放映');
  const show='.office-slideshow[open] .office-slideshow-stage';
  const target=show+' [data-presentation-shape="5"]';
  await wait(target,'native carousel on first slide');
  await nextFrame();
  const running=()=>evaluate(ui(target)+'.getAnimations().filter(a=>a.playState==="running").length');
  assert.equal(await running(),0);
  await mouseClick('.office-slideshow[open] '+button('下一页'));
  await until(running,'manual carousel in full show');
  await new Promise(r=>setTimeout(r,530));
  await screenshot('show');
  await evaluate('window.carouselSource='+ui(target)+';true');
  await mouseClick('.office-slideshow[open] '+button('下一页'));
  await until(()=>evaluate('!window.carouselSource.isConnected && Boolean('+ui(target)+')'),'reset on next slide');
  assert.equal(await running(),0);
  assert.equal(await evaluate('window.carouselSource.getAnimations().length'),0);
  await mouseClick('.office-slideshow[open] '+button('上一页'));
  await wait(show+' [data-presentation-shape="'+saved[0].targetShapeId+'"]','return to original carousel');
  // Going Back restores the click history of that page. A new show must start from zero.
  assert.ok(await evaluate(ui(target)+'.getAnimations().some(a=>a.currentTime>=400)'));
  await cancel();
  await until(()=>evaluate('!'+ui(show)),'leave the current show');
  await tab('放映');await tool('从当前页放映');
  await wait(target,'fresh show with no inherited clicks');
  await nextFrame();
  assert.equal(await running(),0);
  await cancel();
  context.passed(...ids);
}
