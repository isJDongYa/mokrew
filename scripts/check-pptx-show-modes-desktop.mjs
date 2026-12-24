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
import { documentProbe } from './document-macos.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const objects='pptx-07-tables-and-charts.pptx';
const pictures='pptx-23-picture-editing-and-shared-assets.pptx';
export const pptxShowModeFixtures=[objects,pictures,'pptx-58-native-animation-cues-and-paragraphs.pptx','pptx-57-handout-paper-slide-fields-and-notes.pptx'];
const show='.office-slideshow[open]';
const stage=show+' .office-slideshow-stage';
const dialog='.form-popover[aria-label="设置放映"]';
const input=name=>dialog+' [aria-label="'+name+'"]';
const btn=name=>'button[aria-label="'+name+'"]';
const menu=name=>'[role^=menuitem][aria-label="'+name+'"]';
const arrow={key:'ArrowRight',code:'ArrowRight',windowsVirtualKeyCode:39};
const surface='.document-body .slide-surface';
const toolbar=show+' .office-slideshow-controls';

function setup(context) {
  const g=pptxGuideDesktopDriver(context);
  const {until,evaluate,ui,hit,resize,call,savedChecklistSamples,project}=context;
  const open=async name=>{
    await resize(1660,1020);
    await g.open(name);
    await g.tab('放映');
    await g.nextFrame();
  };
  const dom=(selector,query)=>evaluate(ui(selector)+'?.'+query);
  const check=(selector,query,value)=>until(async()=>await dom(selector,query)===value,selector+' '+query+' '+value);
  const close=async()=>{
    await g.cancel();
    await until(()=>evaluate('!'+ui(show)),'dismiss slide show');
  };
  const press=async()=>{for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,...arrow})};
  const changes=async run=>{
    const before=(await g.status()).revision;
    await run();
    await until(async()=>(await g.status()).revision>before,'commit to document history');
    await g.nextFrame();
  };
  const action=async name=>hit(name,menu(name));
  const record=(id,rows,file)=>{
    if(!savedChecklistSamples)return;
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,id+'.json'),JSON.stringify(rows,null,2)+'\n');
    if(file)writeFileSync(join(savedChecklistSamples,id+'.pptx'),readFileSync(join(project,file)));
  };
  return {...g,dom,open,close,press,check,changes,action,record};
}

export async function checkShowModes(context) {
  const {valueOf,hit,saveDocument,reopenSavedOffice,passed,shot,until,evaluate,ui}=context;
  const g=setup(context);
  await g.open(objects);
  const settings=async()=> (await g.deck()).showProperties;
  const rows={initial:await settings()};
  const choose=async (label,checked)=>{
    await g.tool('放映方式');
    await g.check(menu(label),'getAttribute("aria-checked")',String(checked));
    await g.changes(()=>g.action(label));
  };
  await choose('手动放映',false);
  assert.equal((await settings()).useTimings,false);
  await g.tool('放映方式');
  await g.action('设置放映方式');
  await g.wait(dialog,'open linked settings');
  assert.equal(await g.dom(input('使用换页计时'),'value'),'no');
  assert.equal(await g.dom(input('起始页'),'disabled'),true);
  assert.equal(await g.dom(input('结束页'),'disabled'),true);
  const set=(label,value)=>valueOf(input(label),String(value));
  const accept=()=>hit('save setup',dialog+' button[type=submit]');
  const save=()=>g.changes(accept);
  await set('放映范围','range');
  await g.check(input('起始页'),'disabled',false);
  for(const [first,last] of [[3,2],[1,4]]) {
    await set('起始页',first);
    await set('结束页',last);
    const revision=(await g.status()).revision;
    await accept();
    await g.wait(dialog+' [role=alert]:not([hidden])','invalid range error');
    assert.equal((await g.status()).revision,revision);
  }
  await set('起始页',1);
  await set('结束页',3);
  await set('放映类型','kiosk');
  await set('绘图笔颜色','#124578');
  await set('显示对象动画','no');
  await save();
  rows.kiosk=await settings();
  assert.deepEqual(rows.kiosk.selection,{kind:'range',start:1,end:3});
  assert.deepEqual([rows.kiosk.mode,rows.kiosk.loop,rows.kiosk.useTimings,rows.kiosk.penColor,rows.kiosk.showAnimation],
    ['kiosk',true,true,'#124578',false]);
  const replay=async(mode,from='从头放映',slide='256')=>{
    await g.tool(from);
    await g.check(show,'dataset.showMode',mode);
    await g.check(stage,'dataset.slideId',slide);
    await g.nextFrame();
    return g.box(show);
  };
  rows.screen=await evaluate('[innerWidth,innerHeight]');
  rows.kioskBounds=await replay('kiosk');
  assert.deepEqual([rows.kioskBounds.width,rows.kioskBounds.height],rows.screen);
  assert.equal(await g.dom(toolbar,'hidden'),true);
  await g.press();
  await evaluate(ui(stage)+'.click()');
  await g.nextFrame();
  assert.equal(await g.dom(stage,'dataset.slideId'),'256');
  await shot('pptx-show-kiosk');
  await g.close();
  await g.tool('设置放映');
  await set('放映类型','browse');
  await set('循环播放','no');
  await save();
  rows.browse=await settings();
  assert.equal(rows.browse.loop,false);
  await g.changes(()=>g.history('撤销'));
  assert.equal((await settings()).mode,'kiosk');
  await g.changes(()=>g.history('重做'));
  assert.deepEqual(await settings(),rows.browse);
  rows.window=await replay('browse');
  assert.ok(rows.window.width<rows.screen[0]&&rows.window.height<rows.screen[1]);
  await g.press();
  await g.check(stage,'dataset.slideId','257');
  await g.close();
  await g.tool('设置放映');
  await set('放映类型','present');
  await set('放映范围','all');
  await save();
  await choose('手动放映',false);
  await choose('自动放映',false);
  rows.present=await settings();
  assert.equal(rows.present.penColor,'#124578');
  await saveDocument();
  await reopenSavedOffice(objects,surface);
  assert.deepEqual(await settings(),rows.present);
  await hit('select first slide','.office-nav [data-slide-number="1"]');
  await g.edit();
  await g.tab('放映');
  await hit('open second page','.office-nav [data-slide-number="2"]');
  await replay('rehearsal','排练当前页','257');
  const clock=show+' .office-slide-rehearsal-time';
  await g.wait(clock,'elapsed and total times');
  await delay(850);
  rows.oldClock=await g.dom(clock,'textContent');
  await hit('retry',show+' '+btn('重新排练此页'));
  await g.nextFrame();
  rows.retryClock=await g.dom(clock,'textContent');
  assert.ok(parseFloat(rows.retryClock.split(' ')[1])<parseFloat(rows.oldClock.split(' ')[1]));
  await g.press();
  await g.check(stage,'dataset.slideId','257');
  await g.close();
  assert.equal((await g.deck()).slides[1].transition?.advanceAfterMs,undefined);
  await replay('rehearsal','排练计时');
  await delay(550);
  await g.press();
  await g.check(stage,'dataset.slideId','257');
  await delay(420);
  rows.total=await g.dom(clock,'textContent');
  const durations=rows.total.match(/[\d.]+(?=s)/gu).map(Number);
  assert.ok(durations[1]>=durations[0]+.4);
  await g.changes(()=>hit('retain',show+' '+btn('应用排练计时')));
  await until(()=>evaluate('!'+ui(show)),'close rehearsal');
  const timings=async()=> (await g.deck()).slides.map(page=>page.transition?.advanceAfterMs);
  rows.times=await timings();
  assert.ok(rows.times[0]>=500&&rows.times[1]>=400&&rows.times[2]===undefined);
  await g.changes(()=>g.history('撤销'));
  assert.deepEqual(await timings(),[undefined,undefined,undefined]);
  await g.changes(()=>g.history('重做'));
  assert.deepEqual(await timings(),rows.times);
  await choose('手动放映',false);
  await saveDocument();
  await reopenSavedOffice(objects,surface);
  assert.deepEqual(await timings(),rows.times);
  await hit('select first slide','.office-nav [data-slide-number="1"]');
  await g.edit();
  await g.tab('放映');
  await replay('present');
  await delay(rows.times[0]+300);
  assert.equal(await g.dom(stage,'dataset.slideId'),'256');
  await g.close();
  await choose('自动放映',false);
  rows.automatic=await settings();
  assert.equal(rows.automatic.useTimings,true);
  assert.deepEqual(await timings(),rows.times);
  await replay('present');
  const visits=await evaluate(`new Promise(resolve=>{
    const stage=${ui(stage)},list=[stage.dataset.slideId];
    const observer=new MutationObserver(()=>{if(list.at(-1)!==stage.dataset.slideId)list.push(stage.dataset.slideId)});
    observer.observe(stage,{attributes:true,attributeFilter:['data-slide-id']});
    setTimeout(()=>{observer.disconnect();resolve(list)},${rows.times[0]+rows.times[1]+600});
  })`);
  rows.visits=visits;
  assert.deepEqual(visits,['256','257','258'],JSON.stringify(rows));
  await g.close();
  g.record('show-modes',rows,objects);
  passed('U-H03','U-H04','U-H10');
}

export async function checkShowFirstFrame(context) {
  const {loadImage,createCanvas}=await import('@napi-rs/canvas');
  const {unzipSync}=await import('fflate');
  const {project,passed,evaluate,ui,until,shot,call}=context;
  const g=setup(context);
  await g.open(pictures);
  const deck=await g.deck();
  const slide=deck.slides[0];
  const initial=await g.status();
  await g.tool('从头放映');
  await g.check(stage,'dataset.slideId',slide.id);
  const frame=stage+' .slide-surface';
  const rows=await until(()=>evaluate(`(()=>{
    const surface=${ui(frame)};
    const nodes=Array.from(surface.querySelectorAll('[data-presentation-shape]'));
    const images=nodes.map(node=>node.querySelector('.slide-picture-frame img'));
    if(images.filter(Boolean).length!==3||images.some(img=>img&&!img.naturalWidth))return;
    return {width:innerWidth,height:innerHeight,page:surface.getBoundingClientRect().toJSON(),title:surface.innerText,
      order:nodes.map(el=>el.dataset.presentationShape),layers:nodes.map((node,i)=>{
        const img=images[i],box=node.getBoundingClientRect(),matrix=new DOMMatrix(getComputedStyle(node).transform);
        return {id:node.dataset.presentationShape,width:box.width,height:box.height,
          transform:[matrix.a,matrix.b,matrix.c,matrix.d],crop:img?[img.style.left,img.style.top,img.style.width,img.style.height].map(parseFloat):null};
      })};
  })()`),'render all three pictures on the first frame');
  assert.ok(rows.title.includes('Pressure gauge inspection'),rows.title);
  assert.deepEqual(rows.order,slide.elements.map(item=>item.id));
  assert.ok(Math.abs(rows.page.x)<2&&Math.abs(rows.page.width-rows.width)<2&&rows.page.y>10);
  assert.ok(Math.abs(rows.page.y-(rows.height-rows.page.bottom))<2);
  const left=rows.layers.find(row=>row.id==='5');
  const radians=11*Math.PI/180,cos=Math.cos(radians),sin=Math.sin(radians);
  assert.ok(left.transform.every((n,i)=>Math.abs(n-[-cos,-sin,-sin,cos][i])<.001));
  assert.ok(left.crop.every((n,i)=>Math.abs(n-[-1250/79.5,-600/90,10000/79.5,10000/90][i])<.001));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:rows.width/2,y:rows.height/2});
  const opacity=()=>evaluate('Number(getComputedStyle('+ui(toolbar)+').opacity)');
  await until(async()=>await opacity()===0,'fade the show controls');
  const bitmap=async bytes=>{
    const image=await loadImage(bytes);
    const ctx=createCanvas(image.width,image.height).getContext('2d');
    ctx.drawImage(image,0,0);
    return {width:image.width,height:image.height,at:(x,y)=>Array.from(ctx.getImageData(Math.floor(x),Math.floor(y),1,1).data).slice(0,3)};
  };
  const {data}=await call('Page.captureScreenshot',{format:'png',fromSurface:true});
  const shotPixels=await bitmap(Buffer.from(data,'base64'));
  const image=await bitmap(unzipSync(readFileSync(join(project,pictures)))['ppt/media/image.png']);
  const sample=(x,y)=>shotPixels.at(x*shotPixels.width/rows.width,y*shotPixels.height/rows.height);
  rows.matte=[sample(rows.width/2,6),sample(rows.width/2,rows.height-6)];
  assert.ok(rows.matte.flat().every(component=>component<24));
  rows.pixels=[];
  for(const id of ['5','6','8']){
    const picture=slide.elements.find(item=>item.id===id);
    const {x,y,width,height}=picture.bounds,crop=picture.crop;
    let tested=0,good=0;
    const distinct=new Set();
    for(let j=1;j<49;j++)for(let i=1;i<64;i++){
      const u=i/64,v=j/49;
      const expected=image.at(image.width*(crop.left+u*(100-crop.left-crop.right))/100,
        image.height*(crop.top+v*(100-crop.top-crop.bottom))/100);
      const dx=(u-.5)*width,dy=(v-.5)*height;
      const X=x+width/2+(id==='5'?-dx*cos-dy*sin:dx);
      const Y=y+height/2+(id==='5'?-dx*sin+dy*cos:dy);
      const actual=sample(rows.page.x+rows.page.width*X/deck.slideSize.width,rows.page.y+rows.page.height*Y/deck.slideSize.height);
      tested++;
      if(expected.every((value,i)=>Math.abs(actual[i]-value)<14)) {
        good++;
        distinct.add(expected.join(','));
      }
    }
    rows.pixels.push({id,good,tested,distinct:distinct.size});
    assert.ok(good>tested*.85&&distinct.size>=4,JSON.stringify(rows.pixels));
  }
  await shot('pptx-23-show-fullscreen');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:12,y:rows.height-12});
  await until(async()=>await opacity()===1,'reveal controls near the lower-left corner');
  rows.controls=await g.box(toolbar);
  assert.ok(rows.controls.left<20&&rows.controls.bottom>rows.height-20);
  assert.equal(await g.dom(toolbar+' > span','textContent'),'1 / '+deck.slides.length);
  await delay(2500);
  assert.equal(await opacity(),1);
  await shot('pptx-23-show-controls');
  rows.interactive=await evaluate(`(()=>{
    const el=${ui(toolbar)},button=el.querySelector('button:not(:disabled)'),bounds=button.getBoundingClientRect();
    return [el.matches(':hover'),getComputedStyle(el).pointerEvents,getComputedStyle(el).opacity,el.className,button.outerHTML.slice(0,120),bounds.toJSON(),document.elementsFromPoint(bounds.x+10,bounds.y+10).map(node=>node.className)];
  })()`);
  rows.buttons=await evaluate(`Array.from(${ui(toolbar)}.querySelectorAll('button')).filter(button=>!button.disabled).map(button=>{
    const {x,y,width,height}=button.getBoundingClientRect();
    return {label:button.getAttribute('aria-label'),width,height,
      hit:document.elementFromPoint(x+width/2,y+height/2)?.className,active:button.contains(document.elementFromPoint(x+width/2,y+height/2))};
  })`);
  assert.ok(rows.buttons.length>=4&&rows.buttons.every(item=>item.width>=20&&item.height>=20&&item.active),JSON.stringify(rows.interactive));
  await evaluate(`(()=>{
    const stage=${ui(stage)},probe=window.showFlipResults={ticks:[],stop:false};
    const tick=()=>{
      const page=stage.querySelector('.slide-surface');
      const title=page?.querySelector('[data-presentation-shape="10"]');
      const frame={page:stage.dataset.slideId,visible:!!page?.getClientRects().length,photos:Array.from(page?.querySelectorAll('.slide-picture-frame img')??[]).every(img=>img.complete&&img.naturalWidth>0)};
      if(frame.page==='256'&&title){
        const measure=document.createRange();measure.selectNodeContents(title);
        frame.spacing=getComputedStyle(title).letterSpacing;
        frame.titleWidth=measure.getBoundingClientRect().width;
      }
      probe.ticks.push(frame);
      if(!probe.stop)requestAnimationFrame(tick);
    };
    tick();
  })()`);
  for(const id of ['257','256','257','256']){
    const right=id==='257';
    const key=right?'ArrowRight':'ArrowLeft';
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:right?39:37});
    await g.check(stage,'dataset.slideId',id);
    await g.nextFrame();
  }
  const flips=await evaluate('window.showFlipResults.stop=true;window.showFlipResults.ticks');
  assert.ok(flips.every(tick=>tick.visible&&tick.photos),JSON.stringify(flips.filter(tick=>!tick.visible||!tick.photos)));
  rows.frames=flips.filter((tick,i)=>!i||flips[i-1].page!==tick.page);
  assert.deepEqual(rows.frames.map(tick=>tick.page),['256','257','256','257','256']);
  rows.frameCount=flips.length;
  assert.ok(rows.frames[0].titleWidth>20&&flips.filter(tick=>tick.page==='256').every(tick=>
    tick.titleWidth===rows.frames[0].titleWidth&&tick.spacing===rows.frames[0].spacing),JSON.stringify(rows.frames));

  await g.close();
  assert.equal((await g.status()).revision,initial.revision);
  g.record('first-frame',rows);
  passed('U-H14','U-H50');
}

export async function checkShowPrivateView(context) {
  const {call,evaluate,ui,mouseClick,until,shot,passed}=context;
  const g=setup(context);
  const filename='pptx-57-handout-paper-slide-fields-and-notes.pptx';
  await g.open(filename);
  const picker='.document-ribbon:not([hidden]) select.office-slide-display';
  await g.wait(picker,'choose a display');
  await until(()=>evaluate(ui(picker)+'.options.length>0'),'read desktop displays');
  const screens=await g.dom(picker,'options.length');
  const displayDisabled=await g.dom(picker,'disabled');
  assert.equal(displayDisabled,screens<2);
  const rows={screens,displayDisabled,sequence:[]};
  await g.tool('设置放映');
  await g.check(input('使用演讲者视图'),'disabled',screens<2);
  await g.cancel();
  await g.tool('演讲者视图');
  await g.wait('.form-popover select[aria-label="放映屏幕"]','offer explicit presenter setup');
  await g.cancel();
  assert.equal(Boolean(await g.dom(show,'open')),false);
  await context.waitForForm();
  await g.nextFrame();
  await mouseClick('.document-ribbon:not([hidden]) '+btn('幻灯片切换'));
  await g.nextFrame();
  assert.equal(await evaluate(`document.querySelector('.document-ribbon:not([hidden]) [data-office-tab][aria-selected=true]').dataset.officeTab`),'transition');
  await g.tab('放映');
  const editor='.office-slide-notes-page[open] textarea';
  const before=(await g.deck()).slides[0].notes.text;
  const edited='Private briefing notes. 09:30 check-in.';
  await g.tool('演讲备注');
  await g.wait(editor,'edit speaker notes');
  await context.valueOf(editor,edited);
  await g.changes(()=>mouseClick('.office-slide-notes-page[open] '+btn('应用备注')));
  assert.equal((await g.deck()).slides[0].notes.text,edited);
  await g.changes(()=>g.history('撤销'));
  assert.equal((await g.deck()).slides[0].notes.text,before);
  await g.changes(()=>g.history('重做'));
  assert.equal((await g.deck()).slides[0].notes.text,edited);
  await context.saveDocument();
  await context.reopenSavedOffice(filename,surface);
  await g.edit();
  await g.tab('放映');
  const revision=(await g.status()).revision;
  const source=await g.deck();
  assert.equal(source.slides[0].notes.text,edited);
  await g.tool('从头放映');
  const popup=show+' .office-show-menu';
  const presenter=show+' .office-slide-presenter';
  const note=presenter+' .office-presenter-notes';
  const expected=async(n,mode,visible=true)=>{
    const slide=source.slides[n-1];
    await g.check(stage,'dataset.slideId',slide.id);
    await g.nextFrame();
    const active=mode?presenter:stage;
    await until(()=>evaluate(ui(active)+'===document.activeElement'),'return focus to '+active);
    const entry=await evaluate(`(()=>{
      const stage=${ui(stage)},root=${ui(presenter)},notes=${ui(note)};
      return {slide:stage.dataset.slideId,stage:!!stage.getClientRects().length,
        privateId:root?.dataset.slideId,notes:notes?.querySelector('p')?.textContent,
        visible:!!notes?.getClientRects().length,leak:/briefing notes/iu.test(stage.textContent),
        focus:document.activeElement.className};
    })()`);
    assert.equal(entry.leak,false);
    assert.equal(entry.stage,!mode);
    if(mode) {
      assert.equal(entry.privateId,slide.id);
      assert.equal(entry.notes,slide.notes.text);
      assert.equal(entry.visible,visible);
    } else assert.equal(entry.privateId,undefined);
    rows.sequence.push(entry);
  };
  const rightClick=async selector=>{
    const {x,y,width,height}=await g.box(selector);
    const point=selector===stage?{x:x+width-9,y:y+height-80}:{x:x+width*.44,y:y+height*.25};
    for(const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{
      ...point,type,button:'right',clickCount:1,buttons:type==='mousePressed'?2:0});
    await g.wait(popup,'open local slideshow menu');
  };
  const option=label=>popup+' '+btn(label);
  await expected(1,false);
  await rightClick(stage);
  assert.equal(await g.dom(option('上一页'),'disabled'),true);
  assert.equal(await g.dom(option('演讲备注'),'disabled'),false);
  rows.parent=await g.box(popup);
  const child=popup+'[aria-label="屏幕"]';
  const screenRow=await g.box(option('屏幕'));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:screenRow.x+12,y:screenRow.y+8});
  await delay(50);
  assert.equal(Boolean(await g.dom(child,'isConnected')),false);
  await g.wait(child,'hover opens submenu');
  rows.submenu=await g.box(child);
  assert.ok(rows.submenu.right<=rows.parent.left+1&&rows.submenu.left>=0);
  await g.cancel();
  assert.equal(Boolean(await g.dom(child,'isConnected')),false);
  assert.equal(await evaluate(ui(option('屏幕'))+'===document.activeElement'),true);
  await mouseClick(option('演讲备注'));
  await expected(1,true);
  await shot('pptx-show-speaker-notes');
  await g.press();
  await expected(2,true);
  await rightClick(presenter);
  await mouseClick(option('演讲备注'));
  await expected(2,true,false);
  await rightClick(presenter);
  await mouseClick(option('使用幻灯片放映'));
  await expected(2,false);
  await rightClick(stage);
  await mouseClick(option('最后一页'));
  await expected(6,false);
  await rightClick(stage);
  assert.equal(await g.dom(option('下一页'),'disabled'),true);
  await mouseClick(option('使用演讲者视图'));
  await expected(6,true);
  await rightClick(presenter);
  await mouseClick(option('使用幻灯片放映'));
  await expected(6,false);
  await g.close();
  assert.equal((await g.status()).revision,revision);
  g.record('private-view',rows,filename);
  passed('U-H11','U-H16','U-H43','U-H44');
}

export async function checkShowFlags(context) {
  const {pathToFileURL}=await import('node:url');
  const {unzipSync}=await import('fflate');
  const {tree,project,call,evaluate,ui,mousePoint,mouseClick,until,hit,valueOf,saveDocument,reopenSavedOffice,passed}=context;
  const g=setup(context);
  const name='pptx-58-native-animation-cues-and-paragraphs.pptx';
  const path=join(project,name);
  const {createPptxDocumentSession: open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const session=open(path,readFileSync(path));
  try{
    session.apply({kind:'presentation.addAnimation',slideId:'256',shapeId:'5',trigger:'onClick',preset:'fade',durationMs:600});
    writeFileSync(path,session.serialize());
  }finally{session.close()}
  const readSlide=()=>Buffer.from(unzipSync(readFileSync(path))['ppt/slides/slide1.xml']).toString();
  const source=readSlide();
  const rows={visits:[]};
  await g.open(name);
  const timeline=(await g.deck()).slides[0].animations;
  assert.equal(timeline.length,1);
  const target=stage+' [data-presentation-shape="5"]';
  const begin=async enabled=>{
    await g.tool('从头放映');
    await g.wait(target,'draw animation target');
    const opacity=await evaluate('getComputedStyle('+ui(target)+').opacity');
    assert.equal(opacity,enabled?'0':'1');
    rows.visits.push({enabled,opacity});
  };
  const play=async color=>{
    await begin(false);
    const pt=await mousePoint(stage);
    for(const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{
      ...pt,type,button:'right',clickCount:1,buttons:type==='mousePressed'?2:0});
    const menu=show+' .office-show-menu';
    await g.wait(menu,'ink controls');
    await mouseClick(menu+' '+btn('墨迹画笔'));
    const swatch=menu+' '+btn('墨迹颜色')+' .office-show-swatch';
    await g.wait(swatch,'pen color');
    const value=await evaluate('getComputedStyle('+ui(swatch)+').backgroundColor');
    assert.equal(value,color);
    rows.visits.at(-1).pen=value;
    await g.cancel();
    await g.cancel();
    await g.press();
    await g.check(stage,'dataset.slideId','257');
    await g.press();
    await g.check(stage,'dataset.slideId','256');
    await g.close();
  };
  await begin(true);
  await g.press();
  await until(()=>evaluate('getComputedStyle('+ui(target)+').opacity==="1"'),'fade to visible');
  await g.close();
  await g.tool('设置放映');
  await valueOf(input('绘图笔颜色'),'#7344d4');
  await valueOf(input('显示对象动画'),'no');
  await valueOf(input('循环播放'),'yes');
  await g.changes(()=>hit('disable animations',dialog+' button[type=submit]'));
  const flags=async()=>(await g.deck()).showProperties;
  rows.off=await flags();
  assert.equal(rows.off.showAnimation,false);
  assert.equal(rows.off.loop,true);
  assert.equal(rows.off.penColor,'#7344D4');
  await g.changes(()=>g.history('撤销'));
  assert.equal((await flags()).showAnimation,true);
  await g.changes(()=>g.history('重做'));
  assert.deepEqual(await flags(),rows.off);
  await play('rgb(115, 68, 212)');
  await saveDocument();
  await reopenSavedOffice(name,surface);
  await g.edit();
  await g.tab('放映');
  assert.deepEqual(await flags(),rows.off);
  assert.equal(readSlide(),source);
  assert.deepEqual((await g.deck()).slides[0].animations,timeline);
  await play('rgb(115, 68, 212)');
  await g.tool('设置放映');
  await valueOf(input('显示对象动画'),'yes');
  await g.changes(()=>hit('restore animations',dialog+' button[type=submit]'));
  await begin(true);
  await g.press();
  await until(()=>evaluate('getComputedStyle('+ui(target)+').opacity==="1"'),'restore original animation');
  await g.close();
  await g.changes(()=>g.history('撤销'));
  assert.deepEqual(await flags(),rows.off);
  rows.timeline=timeline;
  g.record('show-flags',rows,name);
  passed('U-H06');
}

// An opt-in native recording exercise. The transient display is covered by
// the test card before opening the picker. Only the matching QA screen, or
// this test process's own slide surface, can be selected. No microphone.
export async function checkShowRecording(context) {
  const {execFileSync}=await import('node:child_process');
  const {fileURLToPath}=await import('node:url');
  const {readdirSync}=await import('node:fs');
  const {startDisplay}=await import('./check-pptx-native-displays-desktop.mjs');
  const {project,call,savedChecklistSamples,evaluate,ui,mouseClick,until,valueOf,passed}=context;
  const displayHelper=join(project,'qa-display');
  const script=name=>fileURLToPath(new URL('./check-pptx-'+name,import.meta.url));
  execFileSync('clang',['-fobjc-arc','-framework','AppKit','-framework','CoreGraphics','-framework','QuartzCore',
    script('native-display-macos.m'),'-o',displayHelper]);
  const question = documentProbe(context, 'slide-recording');
  const displays=()=>JSON.parse(execFileSync(displayHelper,['state'],{encoding:'utf8'})).screens;
  assert.ok(!displays().some(screen=>screen.name==='Mokrew QA display'));
  const g=setup(context);
  const rows=[];
  const base=savedChecklistSamples??project;
  mkdirSync(base,{recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:base});
  await g.open(objects);
  const version=(await g.status()).revision;
  const source=readFileSync(join(project,objects));
  await evaluate(`(()=>{
    const setter=Object.getOwnPropertyDescriptor(HTMLMediaElement.prototype,'srcObject');
    window.__recordStreams=[];
    Object.defineProperty(HTMLMediaElement.prototype,'srcObject',{...setter,set(stream){
      if(stream instanceof MediaStream)window.__recordStreams.push(stream);
      return setter.set.call(this,stream);
    }});
  })()`);
  const overlay='.office-slide-recording[open]';
  const command=name=>mouseClick(overlay+' '+btn(name));
  const bar='.office-slide-recording-bar';
  const begin='开始录制';
  const open=async live=>{
    await question('focus');
    await until(()=>evaluate('document.hasFocus()'),'focus the test window');
    await g.tool(live?'演讲实录':'屏幕录制');
    await g.wait(overlay,'recording setup');
    await g.check(overlay+' input[aria-label="录制麦克风讲解"]','checked',false);
  };
  for(const live of [true,false]){
    const mode=live?'show':'screen';
    const row={mode};
    let card;
    if(!live) {
      card=await startDisplay(displayHelper,'cards');
      const isolated=card.state.screens.find(screen=>screen.id===card.state.display);
      assert.equal(isolated?.name,'Mokrew QA display');
      row.isolated=isolated;
    }
    try{
      await open(live);
      const pick=live?begin:'选择屏幕与区域';
      await command(pick);
      row.cancel=await question('cancel-'+mode);
      row.denial=await until(()=>evaluate(ui(overlay+' [role=status]')+'?.textContent'),'cancel native capture');
      assert.ok(!await evaluate('window.__recordStreams.some(stream=>stream.active)'));
      assert.match(row.denial,/未获授权/u);
      await g.cancel();
      await until(()=>evaluate('!'+ui(overlay)),'close capture');
      for(const stamp of [false,true]){
        await open(live);
        if(stamp){
          await mouseClick(overlay+' input[aria-label="添加文字水印"]');
          await valueOf(overlay+' input[aria-label="水印文字"]','MOKREW QA');
        }
        await command(pick);
        row.permission=await question('record-'+mode);
        if(!live) {
          await g.wait(overlay+' .slide-recording-preview:not([hidden])','preview transient display');
          const sample=await evaluate(`(()=>{
            const v=${ui(overlay+' video')},c=document.createElement('canvas').getContext('2d');
            c.drawImage(v,0,0,20,20);
            return [v.videoWidth,v.videoHeight,...[4,16].flatMap(x=>Array.from(c.getImageData(x,10,1,1).data).slice(0,3))];
          })()`);
          row.preview=sample;
          assert.ok(sample[0]===1600&&sample[1]===1000&&sample[3]>125&&sample[4]<110&&sample[7]>170,JSON.stringify(sample));
          const bound=name=>overlay+' input[aria-label="'+name+'（%）"]';
          await valueOf(bound('宽'),'50');
          await valueOf(bound('左'),'25');
          await command(begin);
        }
        await g.wait(bar,'native recording started');
        await until(()=>evaluate(ui(bar+' output')+'?.value>"00:00"'),'capture the test presentation');
        assert.ok(await g.dom(bar+' output','value'));
        await mouseClick(bar+' '+btn('停止录制'));
        await g.wait(overlay+' '+btn('保存视频'),'preview recording');
        await until(()=>evaluate(ui(overlay+' video[controls]')+'?.readyState>=2'),'decode WebM preview');
        assert.equal(await evaluate('window.__recordStreams.every(stream=>!stream.active&&!stream.getAudioTracks().length)'),true);
        const files=()=>readdirSync(base).filter(file=>file.endsWith('.webm'));
        const before=new Set(files());
        await command('保存视频');
        const output=await until(()=>files().find(file=>!before.has(file)),'download the local recording');
        const bytes=readFileSync(join(base,output));
        assert.equal(bytes.readUInt32BE(0),0x1a45dfa3);
        const result=await evaluate(`(async()=>{
          const file=Uint8Array.from(atob("${bytes.toString('base64')}"),c=>c.charCodeAt(0));
          const player=document.createElement('video');player.muted=true;
          player.src=URL.createObjectURL(new Blob([file],{type:'video/webm'}));
          await player.play();
          await new Promise(resolve=>player.requestVideoFrameCallback(resolve));
          const w=player.videoWidth,h=player.videoHeight;
          const canvas=document.createElement('canvas');canvas.width=w;canvas.height=h;
          const c=canvas.getContext('2d');c.drawImage(player,0,0);
          const rgb=(x,y)=>Array.from(c.getImageData(x*w,y*h,1,1).data).slice(0,3);
          let white=0,dark=0;
          const right=c.getImageData(Math.floor(w*.49),Math.floor(h*.9),Math.floor(w*.5),Math.floor(h*.09)).data;
          for(let i=0;i<right.length;i+=4){
            const [r,g,b]=[right[i],right[i+1],right[i+2]];
            if(Math.min(r,g,b)>200)white++;
            if(Math.max(r,g,b)<130)dark++;
          }
          const result={w,h,white,dark,left:rgb(.25,.5),right:rgb(.75,.5)};
          player.pause();URL.revokeObjectURL(player.src);return result;
        })()`);
        if(!live) {
          assert.deepEqual([result.w,result.h],[800,1000]);
          assert.ok(result.left[1]>125&&result.right[2]>170);
        }
        row[stamp?'marked':'clean']={output,...result};
      }
      assert.ok(row.marked.dark>row.clean.dark+300,JSON.stringify(row));
      assert.equal((await g.status()).revision,version);
      assert.deepEqual(readFileSync(join(project,objects)),source);
      rows.push(row);
    }finally{ await card?.close() }
  }
  assert.ok(!displays().some(screen=>screen.name==='Mokrew QA display'));
  g.record('recordings',rows);
  passed('U-H13');
}

export const showExtensionFixtures=['regressions/xsd-vendor-transitions/ms-pptx-media-animation-attributes.pptx'];

export async function checkShowExtensions(context) {
  const {valueOf,hit,saveDocument,reopenSavedOffice,passed,shot,until,evaluate,ui,activeDocument,host}=context;
  const g=setup(context),name=showExtensionFixtures[0].split('/').at(-1);
  await g.open(name);
  const read=async selector=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
    selector:{...selector,detail:true}})).content.pptx;
  const settings=async()=> (await read({scope:'slides'})).showProperties;
  const records=async()=> (await read({scope:'timing',page:1})).showRecording;
  const view=async()=> (await read({scope:'overview'})).viewProperties.lastView;
  const original={show:await settings(),recording:await records(),view:await view()};
  assert.equal(original.show.showMediaControls,true);
  assert.equal(original.show.showBrowseStatus,false);
  const apply=async(media,status,color)=>{
    const before=await settings();
    await g.tool('设置放映');
    await g.wait(input('显示媒体控件'),'show extensions form');
    await valueOf(input('放映类型'),'browse');
    await valueOf(input('显示媒体控件'),media);
    await valueOf(input('浏览模式页码'),status);
    await valueOf(input('使用换页计时'),'yes');
    await valueOf(input('播放旁白'),'yes');
    await valueOf(input('激光笔颜色'),color);
    await g.changes(()=>hit('apply slideshow properties',dialog+' button[type=submit]'));
    const changed=await settings();
    assert.equal(changed.mode,'browse');
    assert.equal(changed.laserColor,color.toUpperCase());
    assert.equal(changed.showMediaControls,media==='default'?undefined:media==='yes');
    assert.equal(changed.showBrowseStatus,status==='yes');
    assert.equal(await view(),original.view);
    await g.changes(()=>g.history('撤销'));
    assert.deepEqual(await settings(),before);
    await g.changes(()=>g.history('重做'));
    assert.deepEqual(await settings(),changed);
    await saveDocument();
    await reopenSavedOffice(name,surface);
    await g.edit();
    await g.tab('放映');
    assert.deepEqual(await settings(),changed);
    const recording=await records();
    assert.deepEqual(recording.events,original.recording.events);
    assert.deepEqual(recording.points,original.recording.points);
    assert.equal(recording.laserColor,changed.laserColor);
    await g.tool('设置放映');
    assert.equal(await g.dom(input('显示媒体控件'),'value'),media);
    assert.equal(await g.dom(input('浏览模式页码'),'value'),status);
    assert.equal(await g.dom(input('激光笔颜色'),'value'),color);
    await g.cancel();
    await until(()=>evaluate('!'+ui(dialog)),'show settings closed');
    return changed;
  };
  const replay=async state=>{
    await evaluate(`(() => {
      const trace=window.mokrewShowTrace=[];
      window.mokrewObserver=new MutationObserver(()=>{
        const dot=document.querySelector('.office-slideshow[open] .office-slide-recorded-laser');
        const value=dot&&!dot.hidden?[dot.style.left,dot.style.top,dot.style.getPropertyValue('--laser')]:undefined;
        if(value && !trace.some(p=>p[0]===value[0])) trace.push(value);
      });
      window.mokrewObserver.observe(document.body,{subtree:true,childList:true,attributes:true,attributeFilter:['hidden','style']});
    })()`);
    await g.tool('从头放映');
    await g.check(show,'dataset.showMode','browse');
    await g.check(stage,'dataset.slideId','256');
    await g.check(toolbar+' > span:first-of-type','hidden',!state.showBrowseStatus);
    const play=stage+' [data-presentation-shape="90"] button[aria-label="播放媒体"]';
    await g.wait(play,'video start button in the show');
    await hit('play native embedded video',play);
    const video=stage+' video.office-slide-media';
    await until(()=>evaluate(ui(video)+'?.readyState >= 2'),'video decoded');
    assert.equal(await g.dom(video,'controls'),state.showMediaControls!==false);
    await until(()=>evaluate('window.mokrewShowTrace.length>=2'),'recorded pointer moves across the stage');
    await until(()=>evaluate('!'+ui(stage+' .office-slide-recorded-laser')),'pointer removed at final time');
    const trace=await evaluate('window.mokrewObserver.disconnect(); window.mokrewShowTrace');
    assert.equal(trace[0][2],state.laserColor);
    assert.ok(Math.abs(parseFloat(trace[0][0])-10)<0.01,JSON.stringify(trace));
    await shot('pptx-show-extensions-'+String(state.showMediaControls));
    await g.close();
    return {state,trace};
  };
  const hidden=await replay(await apply('no','no','#3366aa'));
  const defaults=await replay(await apply('default','yes','#992244'));
  g.record('show-extensions',{original,hidden,defaults},name);
  passed('PPTX-show-extensions-and-recorded-laser');
}
