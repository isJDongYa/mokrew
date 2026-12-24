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
import { pathToFileURL } from 'node:url';
import { setTimeout as delay } from 'node:timers/promises';

const file='pptx-17-master-layout-design.pptx';
export const pptxShowNavigationFixtures=[file];
const ribbon='.document-ribbon:not([hidden])';
const current='.office-slideshow[open]';
const stage=current+' .office-slideshow-stage';
const picker=current+' select[aria-label="跳转幻灯片"]';
const page=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const nav=n=>'.office-nav [data-slide-number="'+n+'"]';
const control=(name,parent=ribbon)=>parent+' button[aria-label="'+name+'"]:not(:disabled)';
const quick=name=>control(name,'.office-quick-actions');

export async function checkPptxShowNavigationDesktop(context) {
  const {activeDocument,openOffice,reopenSavedOffice,saveDocument,project,call,evaluate,mouseClick,hit,ui,until,resize,
    shot,passed,host,savedChecklistSamples}=context;
  const rows=[];
  const dispatch=async(name,fields={})=>host.runtime.dispatch(name,{id:await activeDocument(),...fields});
  const deck=async()=>(await dispatch('document.preview')).content.presentation;
  const edit=async()=>{
    await hit('edit the selected deck','.document-mode[aria-label="编辑"]');
    await hit('open the slideshow ribbon',ribbon+' [role=tab][aria-label="放映"]');
  };
  const key=async(key,windowsVirtualKeyCode,code=key,modifiers=0)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  };
  const select=async n=>{
    await hit('go to slide '+n,nav(n));
    await until(()=>evaluate('Boolean('+ui(nav(n)+'[aria-current="page"]')+'&&'+ui(page(n))+')'),'activate slide '+n);
    await hit('return to the slideshow tab',ribbon+' [role=tab][aria-label="放映"]');
    await until(()=>evaluate('Boolean('+ui(control('从当前页放映'))+')'),'show actions');
  };
  await prepare(context);
  await resize(1680,1000);
  await openOffice(file,page(1));
  const source=await deck();
  const ids=source.slides.map(s=>s.id);
  const visible=ids.filter(id=>id!==ids[2]);
  assert.ok(ids.length>=5 && source.slides.every(s=>!s.hidden));
  const observe=async (name,page,order=ids)=>{
    const row=await until(()=>evaluate(`(() => {
      const stage=${ui(stage)},picker=${ui(picker)};
      if(!stage||stage.dataset.slideId!==${JSON.stringify(ids[page-1])})return;
      return {slide:stage.dataset.slideId,position:Number(picker.value),
        pages:[...picker.options].map(o=>Number(o.text.split(' · ')[0])),
        focus:document.activeElement.className};
    })()`),'show real slide '+page+' via '+name);
    assert.equal(row.position,order.indexOf(ids[page-1]));
    assert.deepEqual(row.pages,order.map(id=>ids.indexOf(id)+1));
    rows.push({name,...row});
  };
  const start=async (from,n,order=ids)=>{
    const button=control(from);
    await evaluate(ui(button)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
    await mouseClick(button);
    await observe(from,n,order);
    assert.equal(await evaluate('document.activeElement === '+ui(stage)),true);
  };
  const close=async from=>{
    await key('Escape',27);
    await until(()=>evaluate('!'+ui(current)),'leave the slide show');
    const focus=await evaluate('document.activeElement?.getAttribute("aria-label")');
    assert.equal(focus,from);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    assert.equal(await evaluate('document.activeElement === '+ui(control(from))),true,'focus survives a ribbon refresh');
    rows.push({name:'Escape',focus});
  };
  const hidden=async value=>{
    await until(async()=>Boolean((await deck()).slides[2].hidden)===value,'persist hidden flag '+value);
    const revision=(await dispatch('document.status')).revision;
    await until(()=>evaluate(ui(page(3))+'?.dataset.documentRevision === "'+revision+'"'),'paint slide 3');
    const badge=await evaluate(`(() => {
      const row=${ui(nav(3))};
      const badge=row.querySelector('[data-slide-thumbnail-status="hidden"]');
      return {revision:${revision},badge:Boolean(badge?.getClientRects().length),
        label:row.getAttribute('aria-label'),selected:row.getAttribute('aria-current')};
    })()`);
    assert.equal(badge.badge,value);
    assert.equal(badge.selected,'page');
    rows.push({name:'hidden',value,...badge});
  };
  const beginning='从头放映', here='从当前页放映';
  await edit();
  await select(3);
  for (const [from,n] of [[here,3],[beginning,1]]) {
    await start(from,n);
    await key('ArrowRight',39);
    await observe('ArrowRight',n+1);
    await close(from);
    await select(3);
  }
  await mouseClick(control('隐藏幻灯片'));
  await hidden(true);
  await mouseClick(control('取消隐藏幻灯片'));
  await hidden(false);
  await hit('undo the unhide action',quick('撤销'));
  await hidden(true);
  await hit('redo the unhide action',quick('重做'));
  await hidden(false);
  await hit('restore the hidden source for saving',quick('撤销'));
  await hidden(true);
  await shot('pptx-show-hidden-third-page');
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  await edit();
  await select(3);
  await hidden(true);
  await start(here,3);
  await key('ArrowRight',39);
  await observe('ArrowRight from hidden',4);
  await close(here);
  await select(1);
  await start(beginning,1,visible);
  await key('ArrowRight',39);
  await observe('ArrowRight',2,visible);
  await key('ArrowRight',39);
  await observe('ArrowRight skips hidden',4,visible);
  await key('ArrowLeft',37);
  await observe('ArrowLeft skips hidden',2,visible);
  await close(beginning);
  await select(3);
  await hidden(true);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'show-navigation.json'),JSON.stringify({file,ids,rows},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'show-navigation.pptx'),readFileSync(join(project,file)));
  }
  passed('U-H01','U-H09');
}

async function prepare(context) {
  const {project}=context;
  const {createPptxDocumentSession:open} = await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const native=open(path,readFileSync(path));
  try {
    const pages=()=>native.ast().presentation.slides;
    for(const slide of pages()) if(slide.hidden) native.apply({kind:'presentation.setSlideHidden',slideId:slide.id,hidden:false});
    while (pages().length<12) native.apply({kind:'presentation.duplicateSlide',slideId:pages()[0].id,
      position:pages().length,name:'Inspection '+(pages().length+1)});
    native.apply({kind:'presentation.setShowProperties',selection:{kind:'all'},loop:false,useTimings:false});
    writeFileSync(path,native.serialize());
  } finally {native.close()}
}

export async function checkPptxShowMenuDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,mousePoint,hit,ui,until,resize,shot,passed,host,savedChecklistSamples}=context;
  const seen=[];
  const menu=current+' .office-show-menu';
  const keyboard=async(key,code=key,mods=0)=>{
    const windowsVirtualKeyCode={ArrowRight:39,ArrowLeft:37,ArrowUp:38,ArrowDown:40,Escape:27,Enter:13,Backspace:8,
      Home:36,End:35,F10:121,F1:112,PageUp:33,PageDown:34,' ':32}[key]??key.toUpperCase().charCodeAt(0);
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers:mods});
  };
  const press=async(type,point,button='right')=>call('Input.dispatchMouseEvent',{type,...point,button,
    buttons:type==='mousePressed'?(button==='right'?2:1):0,clickCount:1});
  await prepare(context);
  await resize(1680,1000);
  await openOffice(file,page(1));
  await hit('edit the selected deck','.document-mode[aria-label="编辑"]');
  await hit('open the slideshow ribbon',ribbon+' [role=tab][aria-label="放映"]');
  await hit('start from the first page',control('从头放映'));
  const deck=(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation;
  const at=async(name,n)=>{
    const expected=deck.slides[n-1].id;
    await until(()=>evaluate(ui(stage)+'?.dataset.slideId==='+JSON.stringify(expected)),'navigate '+name+' to '+n);
    const status=await evaluate(`({slide:${ui(stage)}.dataset.slideId,position:+${ui(picker)}.value,focus:document.activeElement.className})`);
    assert.equal(status.position,n-1);
    seen.push({name,...status});
  };
  const active=async selector=>until(()=>evaluate('Boolean('+ui(selector)+')'),'open '+selector);
  const contextMenu=async at=>{
    const point=at??await mousePoint(stage);
    await press('mousePressed',point);
    await press('mouseReleased',point);
    await active(menu);
  };
  const command=async label=>{
    const selector=control(label,menu);
    await active(selector);
    await mouseClick(selector);
  };
  const disabled=label=>evaluate(ui(menu+' button[aria-label="'+label+'"]')+'.disabled');
  const number=async(n,expect=n)=>{
    for(const d of String(n)) await keyboard(d,'Digit'+d);
    assert.equal(await evaluate(ui('.office-show-number')+'.value'),String(n));
    await keyboard('Enter');
    await at('number '+n,expect);
    assert.equal(await evaluate('Boolean('+ui('.office-show-number')+')'),false);
  };
  await at('start',1);
  const viewport=stage+' .office-slideshow-viewport';
  const bounds=async()=>evaluate(ui(viewport)+'.getBoundingClientRect().toJSON()');
  const beforeZoom=await bounds();
  const pivot={x:beforeZoom.left+.35*beforeZoom.width,y:beforeZoom.top+.55*beforeZoom.height};
  await contextMenu(pivot);
  await command('放大');
  const zoomed=await bounds();
  assert.ok(Math.abs(zoomed.width-2*beforeZoom.width)<2);
  assert.ok(Math.abs(zoomed.left+.35*zoomed.width-beforeZoom.left-.5*beforeZoom.width)<2);
  assert.ok(Math.abs(zoomed.top+.55*zoomed.height-beforeZoom.top-.5*beforeZoom.height)<2);
  await keyboard('Escape');
  const reset=await bounds();
  assert.deepEqual(reset,beforeZoom);
  await at('restore zoom',1);
  await keyboard('F1');
  const help=current+' [role=dialog][aria-label="放映帮助"]';
  await active(help);
  const helpText=await evaluate(ui(help)+'.innerText');
  assert.match(helpText,/Shift \+ F10/u);
  await keyboard('Escape');
  await at('exit help',1);
  const box=await evaluate(ui(stage)+'.getBoundingClientRect().toJSON()');
  const corner={x:box.right-10,y:box.bottom-11};
  await contextMenu(corner);
  assert.equal(await disabled('上一页'),true);
  assert.equal(await disabled('第一页'),true);
  assert.equal(await disabled('图片预览'),true);
  const menuBounds=await evaluate(ui(menu)+'.getBoundingClientRect().toJSON()');
  assert.ok(menuBounds.right<=box.right+3 && menuBounds.bottom<=corner.y+2,JSON.stringify(menuBounds));
  const hover=await mousePoint(control('定位',menu));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...hover});
  await active(menu+'[aria-label="定位"]');
  assert.equal(await disabled('回退'),true);
  assert.equal(await disabled('以前查看过的'),true);
  const sub=await evaluate(ui(menu+'[aria-label="定位"]')+'.getBoundingClientRect().toJSON()');
  assert.ok(sub.right<=menuBounds.left+1,JSON.stringify({menuBounds,sub}));
  await shot('pptx-show-menu-near-window-edge');
  await mouseClick(control('按标题',menu));
  const titles=menu+'[aria-label="按标题"]';
  await active(titles);
  const choices=await evaluate('[...'+ui(titles)+'.querySelectorAll("button")].map(n=>n.textContent)');
  assert.equal(choices.length,12);
  assert.equal(new Set(choices).size,12);
  await keyboard('Escape');
  assert.equal(await evaluate('Boolean('+ui(titles)+')'),false);
  assert.equal(await evaluate('document.activeElement.getAttribute("aria-label")'),'按标题');
  await keyboard('Escape');
  assert.equal(await evaluate('document.activeElement.getAttribute("aria-label")'),'定位');
  await keyboard('Escape');
  assert.equal(await evaluate('document.activeElement==='+ui(stage)),true);
  await keyboard('F10','F10',8);
  await active(menu);
  await keyboard('ArrowDown');
  await keyboard('Home');
  assert.equal(await evaluate('document.activeElement.getAttribute("aria-label")'),'下一页');
  await keyboard('Enter');
  await at('keyboard menu Next',2);
  await contextMenu();
  await command('上一页');
  await at('menu Previous',1);
  await contextMenu();
  await command('最后一页');
  await at('menu Last',12);
  await contextMenu();
  assert.equal(await disabled('下一页'),true);
  assert.equal(await disabled('最后一页'),true);
  await command('第一页');
  await at('menu First',1);
  await number(4);
  await keyboard('ArrowLeft');
  await at('ArrowLeft',3);
  await contextMenu();
  await command('第一页');
  await at('First from page 3',1);
  await press('mousePressed',corner,'left');
  await press('mouseReleased',corner,'left');
  await at('left click',2);
  await number(10);
  await number(99,10);
  await number(12);
  await keyboard('ArrowLeft');
  await at('ArrowLeft',11);
  await number(1);
  await number(6);
  await contextMenu();
  await command('定位');
  await command('回退');
  await at('previously viewed, distinct from previous page',1);
  await contextMenu();
  await command('定位');
  await command('以前查看过的');
  const visited=await evaluate('[...'+ui(menu+'[aria-label="以前查看过的"]')+'.querySelectorAll("button")].map(b=>b.textContent)');
  assert.deepEqual(visited.map(v=>Number(v.split(' · ')[0])),[6,11,12,10,2,3,4]);
  await keyboard('Escape');
  await keyboard('Escape');
  await keyboard('Escape');
  const steps=[['Enter',2],['ArrowDown',3],['ArrowUp',2],[' ',3,'Space'],['n',4,'KeyN'],['p',3,'KeyP'],
    ['PageDown',4],['PageUp',3],['Backspace',2],['ArrowRight',3],['ArrowLeft',2],['End',12],['Home',1]];
  for(const [key,n,code] of steps) {
    await keyboard(key,code);
    await at(key,n);
  }
  await contextMenu();
  await command('屏幕');
  assert.equal(await disabled('暂停'),true);
  assert.equal(await disabled('继续执行'),true);
  await command('黑屏');
  const blank=async mode=>{
    await until(()=>evaluate(ui(stage)+'.dataset.blank==='+JSON.stringify(mode)),'blank '+mode);
    await at(mode||'resume',1);
    if(mode) assert.equal(await evaluate('getComputedStyle('+ui(stage)+',"::after").backgroundColor'),
      mode==='white'?'rgb(255, 255, 255)':'rgb(0, 0, 0)');
  };
  await blank('black');
  await keyboard('b','KeyB');
  await blank('');
  await keyboard('w','KeyW');
  await blank('white');
  await contextMenu();
  await command('屏幕');
  await command('白屏');
  await blank('');
  await number(10);
  await keyboard('Escape');
  await until(()=>evaluate('!'+ui(current)),'close show after numeric jump');
  await active(nav(10)+'[aria-current="page"]');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'show-menu.json'),JSON.stringify({file,seen,helpText,menuBounds,sub,choices,visited,beforeZoom,pivot,zoomed,reset},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'show-menu.pptx'),readFileSync(join(project,file)));
  }
  passed('U-H15','U-H17','U-H35','U-H38','U-H39','U-H40','U-H41');
}

const clip='pptx-55-audio-video-captions.pptx';
export const pptxShowPauseFixtures=[clip];

export async function checkPptxShowPauseDesktop(context) {
  const {activeDocument,openOffice,project,tree,call,evaluate,mouseClick,ui,until,resize,shot,passed,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open} = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,clip);
  const session=open(path,readFileSync(path));
  const slideId='256',advanceAfterMs=4050;
  try {
    for(const [shapeId,trigger] of [['2','onClick'],['3','withPrevious']]) session.apply({
      kind:'presentation.addAnimation',slideId,shapeId,preset:'fade',trigger,durationMs:2700});
    session.apply({kind:'presentation.setShowProperties',selection:{kind:'all'},loop:false,useTimings:true});
    session.apply({kind:'presentation.setSlideTransition',slideId,patch:true,transition:{advanceAfterMs}});
    writeFileSync(path,session.serialize());
  } finally {session.close()}
  await resize(1600,980);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(clip,page(1));
  const deck=(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation;
  assert.equal(deck.slides[0].transition.advanceAfterMs,advanceAfterMs);
  const menu=current+' .office-show-menu';
  const enter=async()=>{
    await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
    await until(()=>evaluate(ui(stage)+'?.dataset.slideId==="256"'),'start at slide 1');
  };
  const key=async(key,code,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode});
  };
  const right=async()=>{
    const point=await evaluate('(()=>{const b='+ui(stage)+'.getBoundingClientRect();return {x:b.left+6,y:b.top+6}})()');
    for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',
      {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await until(()=>evaluate('Boolean('+ui(menu)+')'),'open slide menu');
  };
  const command=async name=>{
    await until(()=>evaluate('Boolean('+ui(control(name,menu))+')'),'enable menu item '+name);
    await mouseClick(control(name,menu));
  };
  const screen=async name=>{
    await right();
    await command('屏幕');
    await command(name);
  };
  const read=()=>evaluate(`(() => {
    const s=${ui(stage)}, video=s.querySelector('video');
    const shapes=['2','3'].map(id=>{
      const node=s.querySelector('[data-presentation-shape="'+id+'"]');
      return {id,alpha:+getComputedStyle(node).opacity,effects:node.getAnimations().map(a=>({time:a.currentTime,state:a.playState,pending:a.pending}))};
    });
    return {t:performance.now(),slide:s.dataset.slideId,blank:s.dataset.blank,focus:document.activeElement.className,shapes,
      video:video && {width:video.videoWidth,t:video.currentTime,paused:video.paused,duration:video.duration}};
  })()`);
  const active=r=>r.shapes.every(s=>s.alpha>0 && s.alpha<1 && s.effects.length===1 && s.effects[0].state==='running');
  const frozen=async mode=>{
    const a=await until(async()=>{const r=await read();return r.slide===slideId && r.blank===mode && r.video?.paused
      && r.shapes.every(s=>s.alpha>0 && s.alpha<1 && s.effects.length===1 && s.effects[0].state==='paused' && !s.effects[0].pending) && r},'freeze motion and video');
    await delay(mode?270:advanceAfterMs+120);
    const b=await read();
    assert.equal(b.slide,slideId);
    assert.deepEqual(a.shapes,b.shapes);
    assert.equal(b.video.t,a.video.t);
    await evaluate(`(() => {
      const stage=${ui(stage)},v=stage.querySelector('video');
      const probe=window.showResumeTrace={visibility:document.visibilityState,paused:v.currentTime};
      v.addEventListener('play',()=>{
        probe.play={t:performance.now(),position:v.currentTime};
        requestAnimationFrame(()=>{
          const shapes=['2','3'].map(id=>{
            const node=stage.querySelector('[data-presentation-shape="'+id+'"]');
            return {time:node?.getAnimations()[0]?.currentTime,alpha:node && +getComputedStyle(node).opacity};
          });
          probe.frame={t:performance.now(),position:v.currentTime,shapes};
        });
      },{once:true});
    })()`);
    return {a,b};
  };
  const resumed=async before=>{
    const result=await until(async()=>{const r=await read();return !r.blank && active(r) && !r.video.paused
      && r.video.t>before.video.t+.04 && r.shapes.every((s,i)=>s.alpha>before.shapes[i].alpha) && r},'resume two animations and the same player');
    const probe=await until(async()=>{const p=await evaluate('window.showResumeTrace');return p?.frame && p},'first frame after play');
    const sample={before,result,probe,elapsedMs:result.t-before.t,videoMs:(result.video.t-before.video.t)*1000};
    console.log('Resume sample',JSON.stringify(sample));
    assert.ok(probe.frame.t-probe.play.t<450,JSON.stringify(sample));
    assert.ok(probe.frame.position-probe.paused<.45,JSON.stringify(sample));
    assert.ok(result.video.t-before.video.t<.45,JSON.stringify(sample));
    assert.ok(result.shapes.every((s,i)=>s.effects[0].time-before.shapes[i].effects[0].time<450));
    return {...result,probe};
  };
  await enter();
  const before=await read();
  assert.ok(before.shapes.every(s=>s.alpha===0 && !s.effects.length));
  await right();
  await command('下一页');
  await until(async()=>active(await read()),'play first group before advancing');
  await mouseClick(stage+' [data-presentation-shape="90"] .office-slide-play');
  const playing=await until(async()=>{const r=await read();return r.video?.width===320 && r.video.t>.2 && active(r) && r},'decode and play while animations run');
  await screen('暂停');
  const pause=await frozen('');
  await shot('pptx-show-menu-suspended-video');
  await screen('继续执行');
  const resume=await resumed(pause.b);
  await screen('黑屏');
  const black=await frozen('black');
  await key('b','KeyB',66);
  const unblack=await resumed(black.b);
  await key('w','KeyW',87);
  const white=await frozen('white');
  await key('w','KeyW',87);
  const unwhite=await resumed(white.b);
  const finish=await until(async()=>{const r=await read();return r.slide===slideId && r.shapes.every(s=>s.alpha===1) && r},'complete the first group exactly once');
  const end=await until(async()=>{const r=await read();return r.slide==='257'&&r},'advance with the remaining interval');
  const elapsed=end.t-before.t-[pause,black,white].reduce((t,{a,b})=>t+b.t-a.t,0);
  assert.ok(Math.abs(elapsed-advanceAfterMs)<440,JSON.stringify({elapsed,before,end}));
  await right();
  await command('上一页');
  const previous=await until(async()=>{const r=await read();return r.slide===slideId && r.shapes.every(s=>s.alpha===1) && r},'restore the completed group');
  await right();
  await command('上一页');
  const undone=await read();
  assert.equal(undone.slide,slideId);
  assert.ok(undone.shapes.every(s=>s.alpha===0 && !s.effects.length));
  await right();
  await command('结束放映');
  await until(()=>evaluate('!'+ui(current)),'close show via the right-click menu');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'show-pause.json'),JSON.stringify({clip,advanceAfterMs,elapsed,before,playing,pause,
      resume,black,unblack,white,unwhite,finish,end,previous,undone},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'show-pause.pptx'),readFileSync(path));
  }
  passed('PL-30','U-H35','U-H36','U-H37','U-H38','U-H47','U-H48');
}

export async function checkPptxShowRouteDesktop(context) {
  const {activeDocument,openOffice,project,tree,call,evaluate,mouseClick,mousePoint,ui,until,resize,shot,passed,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open} = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const session=open(path,readFileSync(path));
  const route='Gate sequence';
  try {
    for(const [slideId,text] of [['261','Survey the gate'],['260','']]) session.apply({kind:'presentation.setShapeText',slideId,shapeId:'2',paragraphs:[{runs:text?[{text}]:[]}]});
    for(const preset of ['fade','fade-out']) session.apply({
      kind:'presentation.addAnimation',slideId:'258',shapeId:'2',preset,trigger:'onClick',durationMs:450});
    session.apply({kind:'presentation.addCustomShow',name:route,slideIds:['260','259','260']});
    session.apply({kind:'presentation.setShowProperties',selection:{kind:'range',start:2,end:6},loop:false,useTimings:false});
    writeFileSync(path,session.serialize());
  } finally {session.close()}
  await resize(1600,980);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(file,page(1));
  const deck=(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation;
  const slides=deck.slides;
  const range=[2,3,5,6], plan=[5,4,5];
  assert.equal(slides[3].hidden,true);
  assert.deepEqual(deck.customShows.find(s=>s.name===route).slideIds,plan.map(n=>slides[n-1].id));
  const steps=[];
  await evaluate(`(() => {
    window.routeAnimations=[];
    const animate=Element.prototype.animate;
    Element.prototype.animate=function(keyframes,options) {
      const player=animate.call(this,keyframes,options);
      if(this.dataset.presentationShape==='2' && this.closest('.office-slideshow-stage')?.dataset.slideId==='258') {
        window.routeAnimations.push({frames:player.effect.getKeyframes().map(k=>k.opacity),duration:player.effect.getTiming().duration});
      }
      return player;
    };
  })()`);
  const menu=current+' .office-show-menu';
  const show=async(name,route,index,opacity,effects)=>{
    const row=await until(()=>evaluate(`(() => {
      const stage=${ui(stage)},picker=${ui(picker)};
      if(stage?.dataset.slideId!==${JSON.stringify(slides[route[index]-1].id)} || Number(picker.value)!==${index}) return;
      const node=stage.querySelector('[data-presentation-shape="2"]');
      return {name:${JSON.stringify(name)},slide:stage.dataset.slideId,position:+picker.value,focus:document.activeElement.className,
        pages:[...picker.options].map(o=>+o.text.split(' · ')[0]),
        opacity:+getComputedStyle(node).opacity,effects:node.getAnimations().map(a=>a.playState)};
    })()`),'route '+name);
    assert.deepEqual(row.pages,route);
    if (opacity!==undefined) assert.equal(row.opacity,opacity);
    if (effects!==undefined) assert.equal(row.effects.length,effects);
    steps.push(row);
  };
  const click=async(selector)=>{
    await until(()=>evaluate('Boolean('+ui(selector)+')'),'find '+selector);
    await mouseClick(selector);
  };
  const command=name=>click(control(name,menu));
  const label=name=>menu+'[aria-label="'+name+'"]';
  const labels=name=>evaluate('[...'+ui(label(name))+'.querySelectorAll("button")].map(n=>n.getAttribute("aria-label"))');
  const key=async(key,windowsVirtualKeyCode,code=key)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode});
  };
  const go=async name=>{
    const point=await mousePoint(stage);
    for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',
      {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await command('定位');
    if (name) await command(name);
  };
  const latest=async n=>{
    await until(()=>evaluate(`(() => {
      const node=${ui(stage)}.querySelector('[data-presentation-shape="2"]');
      return node.getAnimations().length===${n} && node.getAnimations().every(a=>a.playState==='finished');
    })()`),'finish click group '+n);
  };
  const escape=()=>key('Escape',27);
  await click('.document-mode[aria-label="编辑"]');
  await click(ribbon+' [role=tab][aria-label="放映"]');
  await click(control('从头放映'));
  await show('start',range,0);
  await go('按标题');
  const titles=await labels('按标题');
  assert.deepEqual(titles,['2 · Survey the gate','3 · Configure test channel','5 · Slide 5','6 · Survey the gate']);
  await command(titles[1]);
  await show('by title',range,1,0,0);
  await key('ArrowRight',39);
  await latest(1);
  await show('reveal',range,1,1,1);
  await go('幻灯片漫游');
  const grid=current+' .office-show-browser';
  const thumbs=await until(()=>evaluate(`(() => {
    const items=[...${ui(grid)}.querySelectorAll(':scope>button')];
    const data=items.map(node=>({title:node.getAttribute('aria-label'),current:node.getAttribute('aria-current'),
      id:node.querySelector('.slide-surface')?.dataset.slideId,width:node.querySelector('.slide-surface')?.offsetWidth}));
    return data.every(item=>item.id&&item.width>100) && data;
  })()`),'render current range as thumbnails');
  assert.deepEqual(thumbs.map(item=>item.title),titles);
  assert.deepEqual(thumbs.map(item=>item.id),range.map(n=>slides[n-1].id));
  assert.deepEqual(thumbs.map(item=>item.current),[null,'page',null,null]);
  await shot('pptx-show-range-thumbnails');
  await escape();
  await show('dismiss browser',range,1,1,1);
  await go('幻灯片漫游');
  await click(control(titles[3],grid));
  await show('select duplicate title',range,3);
  await go('回退');
  await show('return from browser selection',range,1,1,1);
  await go('自定义放映');
  const schemes=await labels('自定义放映');
  assert.deepEqual(schemes,deck.customShows.map(s=>s.name));
  await command(route);
  await show('nested show',plan,0);
  await go();
  for (const name of ['以前查看过的','回退']) assert.equal(await evaluate(ui(menu+' button[aria-label="'+name+'"]')+'.disabled'),true);
  await command('按标题');
  const custom=await labels('按标题');
  assert.deepEqual(custom,['5 · Slide 5 · 位置 1','4 · Verify the new channel','5 · Slide 5 · 位置 3']);
  await escape();await escape();await escape();
  await key('2',50,'Digit2');await key('Enter',13);
  await show('reject out of range',plan,0);
  await key('ArrowRight',39);
  await show('explicit hidden page',plan,1);
  await key('ArrowRight',39);
  await show('second occurrence',plan,2);
  await go('以前查看过的');
  const visits=await labels('以前查看过的');
  assert.deepEqual(visits,[custom[1],custom[0]]);
  await command(visits[0]);
  await show('navigate history',plan,1);
  await key('ArrowRight',39);
  await click(control('返回原放映',current+' .office-slideshow-controls'));
  await show('natural return',range,1,1,1);
  await go('自定义放映');
  await command(route);
  await key('ArrowRight',39);
  await escape();
  await show('escape nested route',range,1,1,1);
  await go('自定义放映');
  await command(route);
  await go('返回原放映');
  await show('explicit return',range,1,1,1);
  await key('ArrowRight',39);
  await until(()=>evaluate(`(() => {
    const node=${ui(stage)}.querySelector('[data-presentation-shape="2"]');
    return +getComputedStyle(node).opacity===0 && node.getAnimations().every(a=>a.playState==='finished');
  })()`),'complete exit animation after route returns');
  const animations=await evaluate('window.routeAnimations');
  assert.deepEqual(animations.map(a=>a.frames),Array.from({length:5},()=>['0','1']).concat([['1','0']]));
  assert.ok(animations.every(a=>a.duration===450));
  await show('continue previous group',range,1,0);
  await key('ArrowRight',39);
  await show('continue original order',range,2);
  await go('以前查看过的');
  const originals=await labels('以前查看过的');
  assert.deepEqual(originals,[titles[1],titles[3],titles[0]]);
  await command(titles[1]);
  await show('jump starts at first group',range,1,0,0);
  await escape();
  await until(()=>evaluate('!'+ui(current)),'leave original show');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'show-route.json'),JSON.stringify({file,steps,titles,thumbs,schemes,custom,visits,originals,animations},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'show-route.pptx'),readFileSync(path));
  }
  passed('PL-32','U-H18','U-H19','U-H20','U-H21','U-H22');
}

export async function checkPptxShowClockDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,mousePoint,hit,ui,until,resize,shot,passed,host,savedChecklistSamples}=context;
  const states=[];
  const dialog='.office-slide-countdown[open]';
  const edit=async (name,value)=>evaluate(`(() => {
    const field=${ui(dialog+' input[aria-label="'+name+'"]')};
    field.focus();
    field.value='${value}';
    field.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  const active=selector=>until(()=>evaluate('Boolean('+ui(selector)+')'),'find '+selector);
  const closed=selector=>until(()=>evaluate('!'+ui(selector)),'close '+selector);
  const clock=current+' .office-show-clock';
  const begin=async()=>{
    await mouseClick(control('倒计时'));
    await active(dialog);
    return evaluate(`[...${ui(dialog)}.querySelectorAll('input')].map(input=>input.type==='checkbox'?input.checked:input.valueAsNumber)`);
  };
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  await prepare(context);
  await resize(1680,1000);
  await openOffice(file,page(1));
  await hit('edit the selected deck','.document-mode[aria-label="编辑"]');
  await hit('open the slideshow ribbon',ribbon+' [role=tab][aria-label="放映"]');
  await active(control('倒计时'));
  const revision=(await status()).revision;
  const init=await begin();
  assert.deepEqual(init,[0,20,0,0,false]);
  await edit('分',0);
  await mouseClick(dialog+' button[type=submit]');
  assert.equal(await evaluate(ui(dialog+' form')+'.checkValidity()'),false);
  await edit('秒',5);
  await edit('高亮提醒（剩余分钟，0 关闭）',1);
  await mouseClick(control('保存设置',dialog));
  await closed(dialog);
  const next=await begin();
  assert.deepEqual(next,[0,0,5,1,false]);
  await mouseClick(dialog+' button[type=submit]');
  await active(dialog+' .office-clock-alert');
  await mouseClick(control('暂停倒计时',dialog));
  const paused=await evaluate(ui(dialog+' output')+'.value');
  assert.match(paused,/已暂停/u);
  await delay(1120);
  assert.equal(await evaluate(ui(dialog+' output')+'.value'),paused);
  await mouseClick(control('取消',dialog));
  await closed(dialog);
  await closed(current);
  await mouseClick(control('从头放映'));
  await active(stage);
  const invoke=async label=>{
    const point=await mousePoint(stage);
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'right',
      buttons:type==='mousePressed'?2:0,clickCount:1});
    for(const item of ['倒计时',label]) {
      const selector=control(item,current+' .office-show-menu');
      await active(selector);
      await mouseClick(selector);
    }
  };
  const inspect=async phase=>{
    const state=await evaluate(`(() => {
      const timer=${ui(clock)}, stage=${ui(stage)};
      return {value:timer?.value,alert:timer?.classList.contains('office-clock-alert'),page:Number(${ui(picker)}.value)+1,
        stage:document.activeElement===stage};
    })()`);
    states.push({...state,phase});
    return state;
  };
  await invoke('开始倒计时');
  await active(clock);
  const running=await inspect('running');
  assert.ok(running.alert && running.page===1 && running.stage);
  await invoke('暂停倒计时');
  const pause=await inspect('paused');
  assert.match(pause.value,/已暂停/u);
  await delay(1100);
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'End',code:'End',windowsVirtualKeyCode:35});
  const last=await inspect('end');
  assert.ok(last.stage && last.page===12);
  assert.equal(last.value,pause.value);
  await invoke('继续倒计时');
  await until(()=>evaluate(ui(clock)+'.value==="00:00:00"'),'reach zero on last page');
  assert.equal((await inspect('zero')).page,12);
  await shot('pptx-countdown-last-page');
  await invoke('关闭倒计时');
  await closed(clock);
  await invoke('编辑倒计时');
  await active(dialog);
  await edit('秒',1);
  await mouseClick(dialog+' button[type=submit]');
  await active(clock);
  await closed(dialog);
  await until(()=>evaluate(ui(clock)+'.value==="00:00:00"'),'restart from edited 1 second');
  assert.ok((await inspect('restart')).stage);
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await closed(current);
  assert.equal((await status()).revision,revision);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'show-clock.json'),JSON.stringify({file,init,next,paused,states,revision},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'show-clock.pptx'),readFileSync(join(project,file)));
  }
  passed('U-H12','U-H45');
}

export async function checkPptxMediaAdvanceDesktop(context) {
  const {openOffice,project,tree,call,evaluate,mouseClick,ui,until,resize,passed,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open} = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,clip);
  const {unzipSync,zipSync}=await import('fflate');
  // The original .15s cue is too short to span a slide change. Repeat the
  // fixture's PCM samples 22 times, preserving format, channels and rate.
  const parts=unzipSync(readFileSync(path));
  const audio='ppt/media/harbor-cue.wav', wav=Buffer.from(parts[audio]);
  assert.equal(wav.subarray(36,40).toString(),'data');
  assert.equal(wav.readUInt32LE(40),wav.length-44);
  const sound=Buffer.concat([wav.subarray(0,44),...Array(22).fill(wav.subarray(44))]);
  sound.writeUInt32LE(sound.length-8,4);
  sound.writeUInt32LE(sound.length-44,40);
  parts[audio]=sound;
  const d=open(path,zipSync(parts));
  const timers=[1150,1350,4400];
  try {
    const apply=(kind,properties)=>d.apply({kind:'presentation.'+kind,...properties});
    apply('setShowProperties',{selection:{kind:'all'},loop:false,useTimings:true});
    apply('duplicateSlide',{slideId:'256'});
    apply('moveSlide',{slideId:'260',position:2});
    for(const [i,slideId] of ['256','257','260'].entries()) {
      if(i!==1)apply('setMediaPlayback',{slideId,shapeId:'91',playback:{
        autoplay:true,loop:false,playAcrossSlides:i===0?2:1,rewind:false}});
      apply('setSlideTransition',{slideId,transition:{type:'cut',advanceAfterMs:timers[i]}});
    }
    assert.ok(d.undo());assert.ok(d.redo());
    writeFileSync(path,d.serialize());
  } finally {d.close()}
  const cold=open(path,readFileSync(path));
  try {
    const slides=cold.ast().presentation.slides;
    assert.deepEqual(slides.map(s=>s.id),['256','257','260','258','259']);
    assert.deepEqual(slides.slice(0,3).map(s=>s.transition.advanceAfterMs),timers);
    for(const i of [0,2]) {
      const active=slides[i].elements.find(s=>s.id==='91').playback;
      assert.equal(active.autoplay,true);
      assert.equal(active.playAcrossSlides,i===0?2:1);
      assert.equal(active.loop,false);
    }
  } finally {cold.close()}
  await resize(1510,960);
  await openOffice(clip,page(1));
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const playing=stage+' [data-presentation-shape="91"] audio';
  await until(()=>evaluate('Boolean('+ui(playing)+'&&!'+ui(playing)+'.paused&&'+ui(playing)+'.readyState>=3)'),'begin first audio');
  await evaluate(`(() => {
    const root=${ui(stage)}, first=${ui(playing)}, events=[];
    const visit=()=>events.push({slide:root.dataset.slideId,t:performance.now(),cue:first.currentTime});
    const observer=new MutationObserver(visit);
    observer.observe(root,{attributes:true,attributeFilter:['data-slide-id']});
    visit();
    window.pptxRace={first,events,observer};
  })()`);
  const read=()=>evaluate(`(() => {
    const {first,events}=pptxRace,stage=${ui(stage)};
    const second=${ui(playing)};
    const inspect=a=>a&&({t:a.currentTime,duration:a.duration,paused:a.paused,connected:a.isConnected,
      ended:a.ended,playingAcross:a.parentElement?.classList.contains('office-show-continuous-audio')});
    return {slide:stage.dataset.slideId,t:performance.now(),first:inspect(first),second:inspect(second),events};
  })()`);
  const wait=(check,label)=>until(async()=>{const s=await read();return check(s)&&s},label);
  const key=async(key,code,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode});
  };
  const first=await wait(s=>s.first.t>.12,'first playback time');
  const across=await wait(s=>s.slide==='257','advance before cue ends');
  assert.ok(across.first.playingAcross&&!across.first.paused&&across.first.t>first.first.t);
  assert.equal(across.first.duration,3.3);
  await key('b','KeyB',66);
  const paused=await wait(s=>s.first.paused,'pause the cross-slide track and clock');
  await delay(timers[1]+120);
  const held=await read();
  assert.equal(held.slide,'257');
  assert.ok(Math.abs(held.first.t-paused.first.t)<.025);
  await key('b','KeyB',66);
  const resumed=await wait(s=>!s.first.paused&&s.first.t>held.first.t+.05,'resume in the same track');
  const stopped=await wait(s=>s.slide==='260'&&s.second?.t>.1,'stop after two slides');
  assert.ok(stopped.first.paused&&!stopped.first.connected&&!stopped.first.ended);
  const ended=await wait(s=>s.slide==='260'&&s.second?.ended,'second cue ends before timer');
  assert.equal(ended.second.duration,3.3);
  assert.equal(ended.second.t,3.3);
  const landed=await wait(s=>s.slide==='258','advance after cue ends');
  await delay(550);
  const final=await read();
  assert.deepEqual(final.events.map(e=>e.slide),['256','257','260','258']);
  const elapsed=final.events.slice(1).map((event,i)=>event.t-final.events[i].t-(i===1?held.t-paused.t:0));
  for(const [i,t] of elapsed.entries())assert.ok(Math.abs(t-timers[i])<500,JSON.stringify({elapsed,timers,final}));
  await evaluate('pptxRace.observer.disconnect();delete window.pptxRace');
  await key('Escape','Escape',27);
  await until(()=>evaluate('!'+ui(current)),'release both audio cues');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    const report={clip,timers,elapsed,first,across,paused,held,resumed,stopped,ended,landed,final};
    writeFileSync(join(savedChecklistSamples,'media-advance.json'),JSON.stringify(report,null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'media-advance.pptx'),readFileSync(path));
  }
  passed('PL-29');
}
