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
import { execFile } from 'node:child_process';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { promisify } from 'node:util';

const name = 'pdf-47-viewport-physical-scale.pdf';
const reader = '.document-reading-controls:not([hidden])';
const viewport = '.document-body.pdf-document';
const footer = '.document-pane > .document-toolbar:not([hidden])';
const footerFormat = footer + ' > .editor-status > .document-format';
const modeButton = label => footer + ' > .editor-tools > button.document-mode[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const ribbon = '.document-ribbon:not([hidden])';
const pageField = reader + ' input[type=number]';
const readerMode = label => reader + ' button[aria-label=' + JSON.stringify(label) + '][aria-pressed="true"]';
const scaleField = reader + ' input[data-zoom]';
const page = number => `${viewport} .pdf-stage[data-page="${number}"]:not([hidden])`;
const paper = number => page(number) + ' canvas.pdf-page';
const pageWitnesses = ['A. Portrait crop witness', 'B. Source Rotate 90', 'C. Engineering sheet at UserUnit 2'];
const textWitness = pageWitnesses[2];
export const pdfViewportFixtures = [name];
const quarterTurnFixture='pdf-ui-negative-origin-quarter-turns-20261210.pdf';
export const pdfNativeQuarterTurnFixtures=[quarterTurnFixture];

export async function checkPdfScreensDesktop({activeDocument,call,desktopPid,evaluate,hit,host,openOffice,shot,ui,until,savedChecklistSamples}) {
  const helper=process.env.MOKREW_PDF_MACOS_POINTER_HELPER;
  assert.ok(helper && process.platform==='darwin');
  const execute=async(...args)=>(await promisify(execFile)(helper,args,{timeout:8000})).stdout.trim();
  const previous=await execute('--frontmost');
  const proof=[];
  await openOffice(name,paper(1));
  await call('Emulation.clearDeviceMetricsOverride');
  try {
    for (const index of [0,1,0]) {
      if(!proof.length) {
        await hit('choose actual size on the source display',reader+' button[aria-label="原始大小"]');
        await evaluate(ui(pageField)+'.focus()');
      }
      const screen=JSON.parse(await execute('--move-screen',String(desktopPid),String(index)));
      const record=await until(()=>evaluate(`(()=>{
        const page=${ui(paper(1))},node=${ui(pageField)};
        if (!page?.width || window.screenX<${screen.left} || window.screenX+window.outerWidth>${screen.right}+1) return;
        const b=page.getBoundingClientRect(),level=${ui('.pdf-zoom-status')}?.textContent;
        const run=[...document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span')].find(e=>e.textContent.includes('Portrait crop'));
        if (!run) return;
        const glyph=run.getBoundingClientRect(),x=glyph.left+glyph.width/2,y=glyph.top+glyph.height/2;
        if (!run.contains(document.elementFromPoint(x,y))) return;
        return {x:window.screenX,y:window.screenY,width:window.outerWidth,ratio:devicePixelRatio,page:node.value,
          focus:node===document.activeElement,level,paper:b.width,point:[x,y],text:run.textContent};
      })()`),'move the actual app window to '+screen.screen+' and restore the active PDF hit target');
      assert.equal(record.ratio,screen.scale);
      assert.equal(record.focus,true);
      assert.equal(record.page,'1');
      assert.equal(record.level,'100%');
      if (proof.length) assert.ok(Math.abs(record.paper-proof[0].record.paper)<1);
      proof.push({screen,record});
      await shot('pdf-native-display-'+proof.length);
    }
    assert.notEqual(proof[0].screen.screen,proof[1].screen.screen);
    assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
    writeFileSync(join(savedChecklistSamples,'screens.json'),JSON.stringify(proof,null,2));
  } finally {if (previous!==String(desktopPid) && previous!=='0') await execute('--activate',previous).catch(()=>{});}
}

export async function checkPdfNativeScrollingDesktop({activeDocument,call,desktopPid,evaluate,hit,host,openOffice,resize,shot,ui,until,valueOf}) {
  const metrics=()=>evaluate(`(() => {
    const view=${ui(viewport)}, box=view.getBoundingClientRect();
    return {left:view.scrollLeft,top:view.scrollTop,x:box.left,y:box.top,w:view.clientWidth,h:view.clientHeight,
      bar:view.offsetWidth-view.clientWidth,width:view.scrollWidth,height:view.scrollHeight,
      minThumb:parseFloat(getComputedStyle(view,'::-webkit-scrollbar-thumb:vertical').minHeight)};
  })()`);
  const pointer=(type,point,dragging=true)=>call('Input.dispatchMouseEvent',type==='mouseMoved'
    ? {type,...point,button:dragging?'left':'none',buttons:dragging?1:0}
    : {type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  const wheel=(at,dx,dy,modifiers=0)=>call('Input.dispatchMouseEvent',{type:'mouseWheel',...at,deltaX:dx,deltaY:dy,modifiers});
  const key=(type,key,code,windowsVirtualKeyCode)=>call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode});
  const native=process.platform==='darwin' && process.env.MOKREW_PDF_MACOS_POINTER_HELPER;
  if (native) await call('Emulation.clearDeviceMetricsOverride');
  else await resize(1470,925);
  async function nativeGesture(from,to) {
    const inset=await evaluate('({x:0,y:outerHeight-innerHeight})');
    assert.ok(inset.y>=0 && inset.y<90,inset);
    const points=[from.x+inset.x,from.y+inset.y,to.x+inset.x,to.y+inset.y].map(String);
    const {stdout}=await promisify(execFile)(native,['--scrollbar',String(desktopPid),...points],{timeout:8000});
    assert.match(stdout,/done scrollbar/u);
  }
  await openOffice(name,paper(1));
  await hit('enable continuous scrolling',reader+' button[aria-label="连续查看"]');
  await valueOf(scaleField,'245');
  const scrollHome=()=>evaluate(`${ui(viewport)}.scrollTo({left:0,top:0,behavior:'instant'})`);
  await scrollHome();
  const view=await until(async()=>{const rect=await metrics();return rect.width>rect.w+100 && rect.height>rect.h*2 && rect.bar>=8 && rect;},
    'enable both scrollbars on the actual high-zoom PDF');
  const origin={x:view.x+view.w*.4,y:view.y+view.h*.48};
  await wheel(origin,0,144,8);
  const shifted=await until(async()=>{const state=await metrics();return state.left>view.left+50 && state;},
    'send Shift-wheel input horizontally through the actual page viewport');
  assert.ok(Math.abs(shifted.top-view.top)<=2);
  await wheel(origin,-36,0);
  const horizontal=await until(async()=>{const state=await metrics();return state.left<shifted.left-1 && state;},
    'reverse the horizontal wheel offset');
  await wheel(origin,0,175);
  await until(async()=> (await metrics()).top>80,'ordinary wheel input scrolls the actual page vertically');
  assert.equal((await metrics()).left,horizontal.left);
  await scrollHome();
  const start=await metrics();
  const scrollbarX=start.x+start.w+start.bar/2;
  const track={x:scrollbarX,y:start.y+start.h*.85};
  if (native) await nativeGesture(track,track);
  else {
    await pointer('mousePressed',track);
    await pointer('mouseReleased',track);
  }
  await until(async()=> (await metrics()).top>100,'clicking the real scrollbar track advances the PDF viewport');
  await evaluate('new Promise(resolve => setTimeout(resolve, 350))');
  await scrollHome();
  await until(async()=> (await metrics()).top===0,'return the scrollbar thumb to the top of its track');
  const thumbHeight=Math.max(start.h*start.h/start.height,start.minThumb||24);
  const thumb={x:scrollbarX,y:start.y+thumbHeight/2};
  await shot('pdf-scrollbar-thumb-before-physical-drag');
  const end={...thumb,y:thumb.y+start.h*.65};
  if (native) await nativeGesture(thumb,end);
  else {
    await pointer('mouseMoved',thumb,false);
    await pointer('mousePressed',thumb);
    for(let step=1;step<=7;step++) {
      await pointer('mouseMoved',{...thumb,y:thumb.y+start.h*.65*step/7});
      await evaluate('new Promise(resolve => requestAnimationFrame(resolve))');
    }
    await pointer('mouseReleased',end);
  }
  await until(async()=> (await metrics()).top>start.height/2,'dragging the actual scrollbar thumb moves to the far physical pages').catch(async error=>{
    await shot('pdf-scrollbar-thumb-after-physical-drag');
    throw new Error(error.message+' · '+JSON.stringify({start,track,thumb,after:await metrics()}),{cause:error});
  });
  const whole=await metrics();
  const current=Number((await evaluate(ui('.pdf-page-status')+'.textContent')).split(' / ')[0]);
  assert.ok(current>=2 && whole.top<whole.height);
  await shot('pdf-real-scrollbar-thumb-and-logical-pages');

  await hit('enter native editing with the scrolled document','button.document-mode[aria-label="编辑"]');
  await hit('show the annotations ribbon','.document-ribbon [role=tab][aria-label="批注"]');
  const gallery='.document-ribbon button[aria-label="图章库"]';
  await until(()=>evaluate('Boolean('+ui(gallery)+')'),'make the stamp gallery button reachable by keyboard');
  await evaluate(ui(gallery)+'.focus({preventScroll:true})');
  await hit('open the focused stamp gallery on the desktop',gallery);
  const list='.pdf-stamp-list';
  const menu=await until(()=>evaluate(`(() => {
    const list=${ui(list)},box=list?.getBoundingClientRect();
    if(!box?.width || list.scrollHeight<=list.clientHeight+30) return;
    return {x:box.left+box.width*.5,y:box.top+box.height*.6};
  })()`),'mount the popup’s own scrollable list');
  const before=await metrics();
  await wheel(menu,0,153);
  await until(()=>evaluate(`${ui(list)}.scrollTop>50`),'scroll the open popup without turning the PDF pages');
  assert.deepEqual(await metrics(),before);
  for(const type of ['keyDown','keyUp']) await key(type,'Delete','Delete',46);
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor,0);
  for(const type of ['keyDown','keyUp']) await key(type,'Escape','Escape',27);
  await until(()=>evaluate(`(()=>{
    const button=${ui(gallery)};
    const visible=button?.offsetWidth && !button.closest('[inert],[hidden]');
    const trigger=${ui('.document-ribbon .office-group-trigger[aria-label="插入批注"][aria-expanded="false"]')};
    const returned=visible?button:trigger;
    return !${ui(list)} && returned?.offsetWidth && document.activeElement===returned;
  })()`),'dismiss the popup and restore focus to the visible stamp button or its collapsed ribbon group');
  assert.deepEqual(await metrics(),before);
}

export async function checkPdfPageJumpHistoryDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  resize,shot,ui,until,valueOf}) {
  const path=join(project,name);
  const before=readFileSync(path);
  const button=label=>reader+' button[aria-label='+JSON.stringify(label)+']';
  const tool=label=>hit(label,button(label)+':enabled');
  const pageAt=number=>until(()=>evaluate(`${ui('.pdf-page-status')}?.textContent.startsWith(${JSON.stringify(number+' / 3')})
    && Boolean(${ui(paper(number))}?.width)`),'paint physical page '+number);
  const state=()=>evaluate(`(() => {
    const view=${ui(viewport)}, active=${ui('.pdf-page-status')}, zoom=${ui('.pdf-zoom-status')};
    const visible=Array.from(view.querySelectorAll('.pdf-stage:not([hidden])'));
    const rotation=visible[0]?.querySelector('.pdf-surface')?.style.transform;
    return {page:active.textContent,zoom:zoom.textContent,rotation,top:view.scrollTop,left:view.scrollLeft,visible:visible.length,
      active:${ui('.office-nav [aria-current="page"]')}?.dataset.officePdfPage};
  })()`);
  const key=(type,key,code,windowsVirtualKeyCode,modifiers=0,commands)=>call('Input.dispatchKeyEvent',{
    type,key,code,windowsVirtualKeyCode,modifiers,...(commands ? {commands} : {}),
  });
  await resize(1510,980);
  await openOffice(name,paper(1));
  if(!await evaluate('Boolean('+ui('.office-nav [data-office-pdf-page]')+')')) await tool('缩略图');
  await until(()=>evaluate('Boolean('+ui('.office-nav [data-office-pdf-page="1"]')+')'),'open the actual PDF thumbnail pane');
  await tool('单页查看');
  await pageAt(1);
  assert.equal(await evaluate(ui(button('上一页'))+'.disabled'),true);
  assert.equal(await evaluate(ui(reader+' .pdf-total')+'.textContent.trim()'),'/ 3');
  await valueOf(pageField,'3');
  await pageAt(3);
  assert.equal(await evaluate(ui(button('下一页'))+'.disabled'),true);
  assert.equal((await state()).active,'3');
  assert.match((await state()).page,/SHEET-9/u);
  await valueOf(scaleField,'175');
  await tool('顺时针旋转视图');
  await pageAt(3);
  const mouse=await evaluate(`(() => { const bounds=${ui(viewport)}.getBoundingClientRect();
    return {x:bounds.left+bounds.width/2,y:bounds.top+bounds.height/2}; })()`);
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...mouse,deltaX:72,deltaY:183});
  let previous;
  const beforeJump=await until(async()=>{
    const now=await state();
    const settled=now.top>140 && now.rotation.includes('90deg') && previous?.top===now.top && previous?.left===now.left;
    previous=now;
    return settled && now;
  },'remember the settled scroll position in the rotated engineering page');
  for(const rejected of ['0','2.5','9','']) {
    await valueOf(pageField,rejected);
    assert.equal(await evaluate(ui(pageField)+'.value'),'3');
    assert.deepEqual(await state(),beforeJump);
  }
  await evaluate(ui(pageField)+'.focus()');
  const modifier=process.platform==='darwin'?4:2;
  await key('keyDown','a','KeyA',65,modifier,['selectAll']);
  await key('keyUp','a','KeyA',65,modifier);
  await call('Input.insertText',{text:'1'});
  assert.equal(await evaluate(ui(pageField)+'.value'),'1');
  await key('keyDown','Enter','Enter',13);
  await key('keyUp','Enter','Enter',13);
  await pageAt(1);
  assert.equal((await state()).active,'1');
  await tool('适应整页');
  await tool('逆时针旋转视图');
  await tool('连续查看');
  const afterJump=await state();
  assert.notEqual(afterJump.zoom,beforeJump.zoom);
  await tool('返回上一位置');
  await pageAt(3);
  const assertView=(actual,expected)=>{
    const {left,top,...rest}=actual;
    const {left:oldLeft,top:oldTop,...oldRest}=expected;
    assert.deepEqual(rest,oldRest);
    assert.ok(Math.abs(left-oldLeft)<=1 && Math.abs(top-oldTop)<=1,JSON.stringify({actual,expected}));
  };
  assertView(await state(),beforeJump);
  await shot('pdf-page-jump-back-restores-rotation-scale-and-scroll');
  await tool('前往下一位置');
  await pageAt(1);
  assertView(await state(),afterJump);
  assert.deepEqual(readFileSync(path),before);
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
}

export async function checkPdfNativeQuarterTurnsDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,visualWidth,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf}) {
  const expected=[
    {page:1,rotation:180,crop:[-56,-38,400,325],media:[-80,-65,445,350],unit:1.25,letter:'A'},
    {page:2,rotation:270,crop:[-74,-53,406,317],media:[-120,-110,465,380],unit:1.6,letter:'B'},
  ];
  const fieldRect=[165,58,300,84], delta=visualWidth===416?[24,-18]:[12,-9];
  const checkAngle=async(sample,angle,step)=>{
    await until(()=>evaluate(ui(page(sample.page)+' .pdf-surface')+'?.style.transform.includes("rotate('+angle+'deg)")'),
      'retain the viewer rotation on page '+sample.page+' after '+step);
  };
  const shifted=fieldRect.map((value,index)=>value+delta[index%2]);
  const quads=[-20,292,88,292,-20,268,88,268];
  const preview=async number=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:number})).content;
  const field=async sample=>(await preview(sample.page)).formFields.find(item=>item.name==='projection_'+sample.letter).widgets[0].rect;
  const rectMatches=(actual,target)=>actual.every((value,index)=>Math.abs(value-target[index])<.15);
  const tab=caption=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(caption)+']';
  const button=caption=>'button[aria-label='+JSON.stringify(caption)+']';
  const mode=caption=>'.document-body.pdf-document[data-pdf-tool='+JSON.stringify(caption)+']';
  const undo=()=>hit('undo the native PDF transform','.office-quick-actions button[aria-label="撤销"]:enabled');
  const redo=()=>hit('redo the native PDF transform','.office-quick-actions button[aria-label="重做"]:enabled');
  function scalePoint(sample,additional,x,y) {
    const [left,bottom,right,top]=sample.crop;
    const u=(x-left)/(right-left), v=(top-y)/(top-bottom);
    return [[u,v],[1-v,u],[1-u,1-v],[v,1-u]][((sample.rotation+additional)%360)/90];
  }
  async function point(sample,additional,x,y) {
    const [u,v]=scalePoint(sample,additional,x,y);
    return until(()=>evaluate(`(() => {
      const sheet=${ui(page(sample.page))};
      if(!sheet?.querySelector('canvas')) return;
      const rect=sheet.getBoundingClientRect(),x=rect.left+rect.width*${u},y=rect.top+rect.height*${v};
      if(sheet.contains(document.elementFromPoint(x,y))) return {x,y};
    })()`),'hit a point projected from native PDF space on page '+sample.page+' at '+(sample.rotation+additional));
  }
  async function overlay(sample,additional,selector,source) {
    const [a,b]=[scalePoint(sample,additional,source[0],source[1]),scalePoint(sample,additional,source[2],source[3])];
    const rectangle=await until(()=>evaluate(`(() => {
      const sheet=${ui(page(sample.page))}.getBoundingClientRect(), border=${ui(selector)}?.getBoundingClientRect();
      if(!border?.width || !sheet.width) return;
      return {box:[border.left,border.top,border.right,border.bottom],expected:[sheet.left+sheet.width*${Math.min(a[0],b[0])},
        sheet.top+sheet.height*${Math.min(a[1],b[1])},sheet.left+sheet.width*${Math.max(a[0],b[0])},
        sheet.top+sheet.height*${Math.max(a[1],b[1])}]};
    })()`),'see a geometry outline from the live PDF selection '+selector);
    assert.ok(rectangle.box.every((value,index)=>Math.abs(value-rectangle.expected[index])<=1),JSON.stringify(rectangle));
  }
  const mouse=(type,point,modifiers=0)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,
    clickCount:type==='mouseMoved'?0:1,modifiers});
  const pick=async(sample,extra,x,y)=>{
    const at=await point(sample,extra,x,y);
    await mouse('mousePressed',at);
    await mouse('mouseReleased',at);
  };

  await resize(1520,980);
  await openOffice(quarterTurnFixture,paper(1));
  await hit('fit the cropped pages','button[aria-label="适应整页"]');
  await hit('enter native editing','button.document-mode[aria-label="编辑"]');
  for (const sample of expected) {
    await hit('select the thumbnail for page '+sample.page,'.office-nav [data-office-pdf-page="'+sample.page+'"]');
    const document=await preview(sample.page);
    const native=document.pageSizes[sample.page-1];
    assert.deepEqual(native.mediaBox,sample.media);
    assert.deepEqual(native.cropBox,sample.crop);
    assert.equal(native.rotation,sample.rotation);
    assert.equal(native.userUnit,sample.unit);
    assert.deepEqual(document.pages[0].annotations.find(item=>item.subtype==='Highlight').quadPoints,quads);
    const imageFrame=page(sample.page)+' .pdf-image-transform polygon';
    for (const extra of [0,90]) {
      await hit('use the editor view controls',tab('开始'));
      if(extra) await hit('add a viewer rotation without changing the native Rotate',button('顺时针旋转视图'));
      await until(()=>evaluate(`${ui(page(sample.page)+' .pdf-surface')}?.style.transform.includes(${JSON.stringify('rotate('+extra+'deg)')})`),
        'paint this viewer rotation on the cropped source').catch(async error=>{
        console.log('Viewer orientation',sample.page,extra,await evaluate("Array.from(document.querySelectorAll('.pdf-stage'), s=> [s.dataset.page, s.hidden, s.querySelector('.pdf-surface')?.style.transform])"));
        await shot('pdf-native-turn-missing');
        throw error;
      });
      await hit('fit this orientation','button[aria-label="适应整页"]');
      await hit('activate native-content hits',tab('编辑'));
      await until(()=>evaluate('Boolean('+ui(mode('content'))+')'),'route the point to native content');
      await pick(sample,extra,88,70);
      await overlay(sample,extra,imageFrame,[38,40,148,102]);
      await pick(sample,extra,21,280);
      await until(()=>evaluate(`${ui('.pdf-selection-status')}?.textContent==='原生文字'`),'select the visible positioned source text');

      await hit('activate annotation hits',tab('批注'));
      await pick(sample,extra,21,280);
      await until(()=>evaluate(`${ui('.pdf-selection-status')}?.textContent==='批注'`),'prefer the overlapping real highlight in annotation mode');
      await overlay(sample,extra,page(sample.page)+' .pdf-selected-annotation',[-22,265,90,294]);
      await hit('activate field hits',tab('填写并签名'));
      await hit('enter field design',button('设计字段'));
      await until(()=>evaluate('Boolean('+ui(mode('form'))+')'),'select the field design tool');
      await pick(sample,extra,218,70);
      await overlay(sample,extra,page(sample.page)+' .pdf-widget-transform polygon',fieldRect);
      await shot('pdf-native-geometry-'+sample.rotation+'-view-'+extra);
    }
    const at=await point(sample,90,218,70),to=await point(sample,90,218+delta[0],70+delta[1]);
    await mouse('mousePressed',at);
    await mouse('mouseMoved',to,1);
    await until(()=>evaluate('Boolean('+ui('.pdf-widget-transform[data-pdf-image-dragging]')+')'),'preview the actual field drag').catch(async error=>{
      console.error(JSON.stringify({at,to,sample,target:await evaluate(`document.elementFromPoint(${at.x},${at.y})?.outerHTML.slice(0,160)`)}));
      throw error;
    });
    await overlay(sample,90,page(sample.page)+' .pdf-widget-transform polygon',shifted);
    await mouse('mouseReleased',to,1);
    await until(async()=>rectMatches(await field(sample),shifted),'write the expected native field change on the rotated page');
    await checkAngle(sample,90,'drag');
    await undo();
    await until(async()=>rectMatches(await field(sample),fieldRect),'restore the original native rectangle');
    await checkAngle(sample,90,'undo');
    await redo();
    await until(async()=>rectMatches(await field(sample),shifted),'reapply the exact native rectangle');
    await checkAngle(sample,90,'redo');
    await hit('return to viewer commands',tab('开始'));
    await hit('restore the original view orientation without changing the document',button('逆时针旋转视图'));
    await checkAngle(sample,0,'restoring the view');
  }
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,quarterTurnFixture),join(savedChecklistSamples,'pdf-native-quarter-turns-saved.pdf'));
  await reopenSavedOffice(quarterTurnFixture,paper(1));
  for(const sample of expected) {
    await valueOf('.office-page-tools input[aria-label="页码"]',String(sample.page));
    await until(()=>evaluate(`Boolean(${ui(paper(sample.page))}?.width) && ${ui('.pdf-page-status')}?.textContent.startsWith(${JSON.stringify(sample.page+' /')})`),
      'paint the reopened rotated and cropped page');
    assert.ok(rectMatches(await field(sample),shifted));
    const source=await preview(sample.page);
    assert.equal(source.pageSizes[sample.page-1].rotation,sample.rotation);
    assert.deepEqual(source.pages[0].annotations.find(item=>item.subtype==='Highlight').quadPoints,quads);
  }
  const sample=expected[1];
  await hit('rotate the reopened reader without changing its PDF Rotate',reader+' '+button('顺时针旋转视图'));
  await hit('fit the reopened rotated sheet',reader+' '+button('适应整页'));
  const anchor=await point(sample,90,21,280);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...anchor,button:'right',buttons:2,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...anchor,button:'right',clickCount:1});
  const contextMenu=await until(()=>evaluate(`(() => {
    const item=${ui('[role=menuitem][aria-label="复制所选文字"]')};
    const menu=item?.closest('[role=menu]');
    if(menu && menu.style.visibility==='visible' && !menu.getAnimations().some(animation=>animation.playState==='running')) {
      return menu.getBoundingClientRect().toJSON();
    }
  })()`),'open the native reading context menu at the projected PDF word');
  assert.equal(await evaluate('getSelection().toString()'),'Projection');
  const offsetX=Math.min(Math.abs(contextMenu.left-anchor.x),Math.abs(contextMenu.right-anchor.x));
  const offsetY=Math.min(Math.abs(contextMenu.top-anchor.y-5),Math.abs(contextMenu.bottom-anchor.y+4));
  assert.ok(offsetX<=1 && offsetY<=1,JSON.stringify({anchor,contextMenu,offsetX,offsetY}));
  await shot('pdf-cropped-rotated-page-context-menu-native-anchor');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
}

export async function checkPdfViewportDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, valueOf, resize, project, savedChecklistSamples, host, call, ui, mouseClick } = context;
  const path = join(project, name);
  const original = readFileSync(path);
  const mode = label => hit(label + ' PDF from the shared footer', modeButton(label));
  const tool = label => hit(label, reader + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const native = async number => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), page: number })).content;
  const rect = selector => evaluate(ui(selector) + '?.getBoundingClientRect().toJSON()');
  const settled = label => until(() => evaluate(ui('.pdf-page-status') + '?.textContent.includes(' + JSON.stringify(label) + ')'), 'show the physical page and logical label for ' + label);
  const goto = async number => {
    await valueOf(pageField, String(number));
    await settled('SHEET-' + (number + 6));
    await until(() => evaluate('Boolean(' + ui(paper(number)) + ')'), 'render physical page ' + number);
    assert.ok((await evaluate(ui('.pdf-page-status') + '.textContent')).startsWith(number + ' / '));
  };
  const painted = number => evaluate(`(() => {
    const canvas = ${ui(paper(number))};
    return canvas?.width > 0 && ${ui(page(number) + ' .pdf-text')}?.textContent.includes(${JSON.stringify(pageWitnesses[number - 1])});
  })()`);
  const checkSinglePage = async number => {
    await settled('SHEET-' + (number + 6));
    await until(async () => await painted(number) && await evaluate(`(() => {
      const visible = document.querySelectorAll(${JSON.stringify(viewport + ' .pdf-stage:not([hidden])')});
      return visible.length === 1 && visible[0].dataset.page === '${number}' && ${ui(pageField)}.value === '${number}';
    })()`), 'single-page reader paints only physical page ' + number);
  };
  const closeTo = (actual, expected, tolerance = 2) => Math.abs(actual - expected) <= tolerance;
  const theme = async label => {
    await hit('open management center', '#activity button[aria-label="管理中心"]');
    const preferences = '.management-home button[aria-label="设置"]';
    if (await evaluate('Boolean(' + ui(preferences) + ')')) await hit('open preferences', preferences);
    await hit('show general appearance options', '.settings-tabs button[aria-label="常规"]');
    await hit(label, '.theme-options button[aria-label=' + JSON.stringify(label) + ']');
    await hit('save the local test preferences', '.management-footer .primary-button');
    await until(() => evaluate('document.documentElement.dataset.theme === ' + JSON.stringify(label === '浅色' ? 'light' : 'dark')),
      'the workbench applies the saved PDF theme');
    await hit('return to the PDF', '.management-header button[aria-label="关闭管理中心"]');
    await until(() => evaluate('Boolean(' + ui(paper(1)) + ')'), 'paint the PDF after the theme change');
  };
  function pixels(number, positions) {
    return evaluate(`(() => {
      const canvas = ${ui(paper(number))};
      const image = canvas.getContext('2d');
      return ${JSON.stringify(positions)}.map(([x,y]) =>
        Array.from(image.getImageData(Math.round(canvas.width*x),Math.round(canvas.height*y),1,1).data));
    })()`);
  }
  const anchor = () => evaluate(`(() => {
    const view = ${ui(viewport)};
    const bounds = view.getBoundingClientRect();
    const page = ${ui(page(3))}.getBoundingClientRect();
    return { x: (bounds.left + view.clientWidth/2 - page.left)/page.width, y: (bounds.top + 8 - page.top)/page.height,
      left: view.scrollLeft, top: view.scrollTop, width: view.clientWidth, height: view.clientHeight };
  })()`);

  await resize(1536, 950);
  await openOffice(name, paper(1));
  await settled('SHEET-7');
  const openedId = await activeDocument();
  const activeTab = '[data-view=document] .tab[data-active=true]';
  const openedTab = await evaluate(ui(activeTab) + '?.dataset.tabKey');
  const originalTransaction = await host.runtime.dispatch('document.status', { id:openedId });
  await tool('适应整页');
  const expectedPaperWidth=(await native(1)).pageSizes[0].width;
  const density=()=>evaluate(`(() => {
    const canvas=${ui(paper(1))}, b=canvas?.getBoundingClientRect();
    return b?.width && {ratio:devicePixelRatio,raster:canvas.width,css:b.width,
      focus:document.activeElement===${ui(pageField)},page:${ui('.pdf-page-status')}?.textContent};
  })()`);
  const expectedRaster=state=>Math.round(expectedPaperWidth*Math.round(Math.max(1,state.css/expectedPaperWidth)*4)/4*state.ratio);
  await mouseClick(pageField);
  const resolution=await until(async()=>{
    const state=await density();return state?.focus && Math.abs(state.raster-expectedRaster(state))<=2 && state;
  },'focus the actual page-number field on the freshly fitted raster before a display density change').catch(async error=>{
    throw new Error(error.message+' '+JSON.stringify({expectedPaperWidth,actual:await density()}),{cause:error});
  });
  const other=resolution.ratio===1 ? 2 : 1;
  try {
    const [width,height]=await evaluate('[innerWidth,innerHeight]');
    await call('Emulation.setDeviceMetricsOverride',{width,height,screenWidth:width,screenHeight:height,deviceScaleFactor:other,mobile:false});
    const scaled=await until(async()=>{
      const state=await density();
      return state?.ratio===other && Math.abs(state.raster-resolution.raster*other/resolution.ratio)<=2 && state;
    },'rerasterize the same PDF page when device pixel density changes without a CSS resize');
    assert.ok(scaled.focus && Math.abs(scaled.css-resolution.css)<1 && scaled.page===resolution.page);
    await shot('pdf-density-reraster-keeps-page-and-focus');
  } finally { await resize(1536,950); }
  await until(async()=>{
    const state=await density();return state?.ratio===resolution.ratio && Math.abs(state.raster-resolution.raster)<=2 && state.focus;
  },'restore the original device pixel density with the PDF page still focused').catch(async error=>{
    throw new Error(error.message+' '+JSON.stringify({before:resolution,restored:await density()}),{cause:error});
  });
  const storedViewport = () => evaluate(`(() => {
    const key = Object.keys(localStorage).find(name => name.endsWith(${JSON.stringify(':pdf-view:' + openedId)}));
    return key && { ...JSON.parse(localStorage.getItem(key)), mode:localStorage.getItem(key + ':mode') };
  })()`);
  assert.equal(await evaluate(ui(footerFormat) + '?.textContent.trim()'), 'PDF');
  const [footerBounds, formatBounds, editBounds] = await Promise.all([rect(footer), rect(footerFormat), rect(modeButton('编辑'))]);
  const footerMiddle = footerBounds.left + footerBounds.width / 2;
  assert.ok(formatBounds.width > 0 && formatBounds.right < footerMiddle, 'the original file format is visible on the left of the common footer');
  assert.ok(editBounds.width > 0 && editBounds.left > footerMiddle, 'the edit icon is visible in the right footer actions');
  passed('PDF-U007');
  await assert.rejects(() => host.runtime.dispatch('document.command', {
    id:openedId, command:{ kind:'pdf.appendText', pageNumber:1, x:32, y:28, fontSize:12, text:'Read-only mutation witness' },
  }), /只读模式/u);
  assert.deepEqual(readFileSync(path),original);
  passed('PDF-E019');
  await tool('适应宽度');
  const width = await evaluate(ui(viewport) + '.clientWidth');
  const fittedWidths = [(await rect(page(1))).width, (await rect(page(2))).width];
  assert.ok(fittedWidths.every(paper => closeTo(paper, width - 24, 4)), JSON.stringify({ width, fittedWidths }));
  await tool('适应整页');
  const fitted = await rect(page(1));
  const capacity=await evaluate(`({width:${ui(viewport)}.clientWidth,height:${ui(viewport)}.clientHeight})`);
  const fitHeight=Math.min(capacity.height-24,(capacity.width-24)*400/240);
  assert.ok(fitted.height<=capacity.height && closeTo(fitted.height,fitHeight,4),JSON.stringify({fitted,capacity,fitHeight}));
  await tool('原始大小');
  const physical = await rect(page(1));
  assert.ok(closeTo(physical.width, 240 * 4 / 3));
  assert.ok(closeTo(physical.height, 400 * 4 / 3));
  assert.equal(await evaluate(ui('.pdf-zoom-status') + '.textContent'), '100%');
  assert.equal(await evaluate(ui('.pdf-page-status') + '.textContent'), '1 / 3 · SHEET-7');
  const samples = await pixels(1, [[.02,.02],[.15,.15]]);
  assert.deepEqual(samples[0], [255,255,255,255], 'the page crop clips the colored outer media border');
  assert.ok(samples[1].every((channel, index) => closeTo(channel, [46,130,189,255][index], 3)), JSON.stringify(samples));
  await theme('浅色');
  const light = await pixels(1, [[.15,.15]]);
  await theme('深色');
  assert.equal(await evaluate('document.documentElement.dataset.theme'), 'dark');
  assert.deepEqual(await pixels(1, [[.15,.15]]), light);
  assert.equal(await evaluate('getComputedStyle(' + ui(paper(1)) + ').filter'), 'none');
  await shot('checklist-pdf-47-crop-and-paper-color');
  passed('PDF-R012','PDF-R013','PDF-R014','PDF-R026','PDF-R027','PDF-R034','PDF-R037','PDF-V119');

  await tool('连续查看');
  await until(() => evaluate('Boolean(' + ui(readerMode('连续查看')) + ')'), 'show the pressed continuous view in the reading toolbar');
  await goto(1);
  const scrollArea = await rect(viewport);
  const scrollRemaining = await evaluate(`(() => {
    const reader = ${ui(viewport)};
    return reader.scrollHeight - reader.clientHeight - reader.scrollTop;
  })()`);
  assert.ok(scrollRemaining > 200, 'the continuous reader opens above the final sheet');
  await call('Input.dispatchMouseEvent', {
    type:'mouseWheel', x:Math.round(scrollArea.left + scrollArea.width / 2),
    y:Math.round(scrollArea.top + scrollArea.height / 2), deltaX:0, deltaY:Math.ceil(scrollRemaining + 64),
  });
  await settled('SHEET-9');
  await until(async () => await painted(3) && await evaluate(`(() => {
    const reader = ${ui(viewport)};
    return reader.scrollTop > 0 && reader.scrollHeight - reader.clientHeight - reader.scrollTop <= 2;
  })()`), 'scroll the continuous reader to its actual final sheet and paint it');
  const readRevision = async () => {
    const projection = await native(3);
    return { ast:projection.astRevision, page:projection.pages[0].astSelection };
  };
  const paintedSheet = () => evaluate(ui(paper(3)) + '?.toDataURL("image/png")');
  const continuousRevision = await readRevision();
  assert.equal(continuousRevision.ast.documentId, openedId);
  assert.equal(typeof continuousRevision.page.nodeId, 'string');
  const continuousPaint = await paintedSheet();
  await shot('checklist-pdf-47-continuous-last-page');
  passed('PDF-R001','PDF-V126');

  await tool('单页查看');
  await until(() => evaluate('Boolean(' + ui(readerMode('单页查看')) + ')'), 'show the pressed single-page view in the reading toolbar');
  await checkSinglePage(3);
  await tool('上一页');
  await checkSinglePage(2);
  await tool('下一页');
  await checkSinglePage(3);
  assert.deepEqual(await readRevision(),continuousRevision);
  await until(async () => await paintedSheet() === continuousPaint,
    'rasterize the same AST page in single-page and continuous modes at the same scale');
  await shot('checklist-pdf-47-single-page-step');
  passed('PDF-R415');
  assert.equal(await evaluate(ui(reader + ' .pdf-total') + '.textContent.trim()'), '/ 3');
  passed('PDF-R002','PDF-U002','PDF-U003','PDF-U005','PDF-U006');
  await goto(1);
  await checkSinglePage(1);
  await goto(3);
  await checkSinglePage(3);
  await shot('checklist-pdf-47-single-page-jump-to-final');
  passed('PDF-V127');
  await tool('连续查看');

  await goto(2);
  const rotated = await rect(page(2));
  assert.ok(closeTo(rotated.width, 320 * 4 / 3) && closeTo(rotated.height, 540 * 4 / 3));
  await goto(3);
  passed('PDF-R006','PDF-R028');
  const engineering = await native(3);
  assert.equal(engineering.pageSizes[2].userUnit, 2);
  assert.ok(closeTo((await rect(page(3))).width, 800 * 4 / 3));
  assert.ok(closeTo((await rect(page(3))).height, 1000 * 4 / 3));
  await tool('单页查看');
  await valueOf(scaleField, '200');
  await until(() => evaluate(ui('.pdf-zoom-status') + '.textContent === "200%"'), 'report custom zoom in the footer');
  assert.ok(closeTo((await rect(page(3))).width, 800 * 4 / 3 * 2));
  await until(async () => {
    const view = await storedViewport();
    return view?.scale === 200 && view.page === 3 && view.mode === 'single';
  }, 'store the changed page, zoom and layout in the viewer session');
  assert.deepEqual(await readRevision(),continuousRevision);
  const { revision, cursor, dirty } = await host.runtime.dispatch('document.status', { id:openedId });
  assert.deepEqual([revision,cursor,dirty],[originalTransaction.revision,originalTransaction.cursor,originalTransaction.dirty]);
  assert.deepEqual(readFileSync(path),original);
  passed('PDF-U004','PDF-A011');
  const temporaryFrom=await anchor();
  const documentArea=await rect(viewport);
  const held={x:Math.round(documentArea.left+documentArea.width/2),y:Math.round(documentArea.top+documentArea.height/2)};
  await evaluate(ui(viewport)+'.focus({preventScroll:true})');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:' ',code:'Space',windowsVirtualKeyCode:32});
  await until(()=>evaluate('Boolean('+ui(viewport+'[data-pdf-pan]')+')'),'hold Space for the temporary hand tool');
  assert.equal(await evaluate('getComputedStyle('+ui(page(3))+').cursor'),'grab');
  await until(()=>evaluate(`Boolean(document.elementFromPoint(${held.x},${held.y})?.closest('.pdf-stage[data-page="3"]'))`),
    'the temporary hand points at the actual zoomed third page');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...held});
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...held,button:'left',buttons:1,clickCount:1});
  await until(()=>evaluate('Boolean('+ui(viewport+'[data-pdf-panning]')+')'),'capture the temporary hand pointer');
  const room=await evaluate('(() => {const v='+ui(viewport)+';return [v.scrollWidth-v.clientWidth-v.scrollLeft,v.scrollHeight-v.clientHeight-v.scrollTop];})()');
  const firstDrag={x:held.x+(room[0]>40?-34:34),y:held.y+(room[1]>54?-47:47)};
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:(held.x+firstDrag.x)/2,y:(held.y+firstDrag.y)/2,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...firstDrag,button:'left',buttons:1});
  const temporarilyMoved=await until(async()=>{
    const next=await anchor();
    return Math.abs(next.left-temporaryFrom.left)>24 && Math.abs(next.top-temporaryFrom.top)>36 && next;
  },'pan the visible page while the temporary key is held').catch(async error=>{
    await shot('pdf-temporary-hand-diagnostic');
    throw new Error(error.message+' '+JSON.stringify({before:temporaryFrom,after:await anchor(),room,
      active:await evaluate(ui(viewport)+'?.dataset.pdfPan!==undefined'),captured:await evaluate(ui(viewport)+'?.dataset.pdfPanning!==undefined')}),{cause:error});
  });
  await shot('pdf-temporary-hand-in-progress');
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:' ',code:'Space',windowsVirtualKeyCode:32});
  await until(()=>evaluate('!'+ui(viewport+'[data-pdf-pan]')),'release Space before releasing the mouse and restore the reader tool');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:held.x-100,y:held.y-124,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:held.x-100,y:held.y-124,button:'left',clickCount:1});
  const stopped=await anchor();
  assert.ok(closeTo(stopped.left,temporarilyMoved.left) && closeTo(stopped.top,temporarilyMoved.top));
  assert.equal((await host.runtime.dispatch('document.status',{id:openedId})).cursor,originalTransaction.cursor);
  await evaluate(ui(viewport)+'.scrollTo('+temporaryFrom.left+','+temporaryFrom.top+')');
  await tool('拖动画布');
  const area = await rect(viewport);
  const beforePan = await anchor();
  const start = { x: Math.round(area.left + area.width / 2), y: Math.round(area.top + area.height / 2) };
  await until(() => evaluate(`Boolean(document.elementFromPoint(${start.x},${start.y})?.closest('.pdf-document[data-pdf-pan] .pdf-stage[data-page="3"]'))`), 'the zoomed paper receives hand-tool input');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...start });
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button:'left', buttons:1, clickCount:1 });
  await until(() => evaluate("Boolean(document.querySelector('.pdf-document[data-pdf-panning]'))"), 'capture the actual hand-tool pointer');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: start.x - 96, y: start.y - 170, button:'left', buttons:1 });
  const panned = await until(async () => {
    const next = await anchor();
    return next.left > beforePan.left + 70 && next.top > beforePan.top + 140 && next;
  }, 'pan the actual paper in both directions');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: start.x - 96, y: start.y - 170, button:'left', buttons:0, clickCount:1 });
  await tool('拖动画布');
  const zoomAt={x:Math.round(area.left+area.width*.43),y:Math.round(area.top+area.height*.42)};
  await until(()=>evaluate(`Boolean(document.elementFromPoint(${zoomAt.x},${zoomAt.y})?.closest('.pdf-stage[data-page="3"]'))`),
    'reach an actual paper point for a modifier-wheel zoom');
  const beforeWheel=await rect(page(3));
  const fraction={x:(zoomAt.x-beforeWheel.left)/beforeWheel.width,y:(zoomAt.y-beforeWheel.top)/beforeWheel.height};
  const wheel=deltaY=>call('Input.dispatchMouseEvent',{type:'mouseWheel',...zoomAt,deltaX:0,deltaY,modifiers:2});
  await wheel(-72);
  await until(()=>evaluate(`parseFloat(${ui('.pdf-zoom-status')}.textContent)>200`),'zoom the PDF on a modified wheel event');
  const afterWheel=await rect(page(3));
  const error=Math.hypot(afterWheel.left+afterWheel.width*fraction.x-zoomAt.x,afterWheel.top+afterWheel.height*fraction.y-zoomAt.y);
  assert.ok(error<=1.05,'the same PDF point stays within one DIP after wheel zoom: '+error);
  await wheel(72);
  await until(()=>evaluate(`${ui('.pdf-zoom-status')}.textContent==='200%'`),'reverse the same wheel zoom at the chosen anchor');
  await shot('checklist-pdf-47-wheel-zoom-at-cursor');
  await valueOf(scaleField, '250');
  await until(() => evaluate(ui('.pdf-zoom-status') + '?.textContent === "250%"'), 'apply the new zoom factor');
  const zoomed = await anchor();
  assert.ok(closeTo(zoomed.x, panned.x, .025) && closeTo(zoomed.y, panned.y, .025), JSON.stringify({ panned, zoomed }));
  await resize(1190, 850);
  const dock = await until(async () => {
    const now = await anchor();
    return now.width < zoomed.width && closeTo(now.x, panned.x, .025) && closeTo(now.y, panned.y, .025) && now;
  }, 'resize the PDF dock and keep its current page coordinates');
  await tool('连续查看');
  await settled('SHEET-9');
  const continuous = await anchor();
  assert.ok(closeTo(continuous.x, dock.x, .025) && closeTo(continuous.y, dock.y, .025), JSON.stringify({ dock, continuous }));
  passed('PDF-U012');
  await tool('顺时针旋转视图');
  await until(() => evaluate(ui(page(3) + ' .pdf-surface') + '?.style.transform.includes("rotate(90deg)")'), 'rotate the presentation surface while keeping the PDF source');
  assert.ok(closeTo((await rect(page(3))).width, 1000 * 4 / 3 * 2.5));
  assert.equal((await native(3)).pageSizes[2].rotation, 0);
  assert.deepEqual(readFileSync(path), original, 'reader rotation and zoom leave the source file intact');
  await tool('逆时针旋转视图');
  await until(() => evaluate(ui(page(3) + ' .pdf-surface') + '?.style.transform.includes("rotate(0deg)")'), 'restore source orientation');
  await tool('适应整页');
  await goto(1);
  await shot('checklist-pdf-47-physical-mixed-page-views');
  passed('PDF-R015','PDF-R016','PDF-R017','PDF-R018','PDF-R019','PDF-R033','PDF-R036','PDF-V128','PDF-V129','PDF-V138');

  await mode('编辑');
  await until(async () => await activeDocument() === openedId
    && await evaluate(ui(activeTab) + '?.dataset.tabKey === ' + JSON.stringify(openedTab))
    && await evaluate('Boolean(' + ui(ribbon) + ')'), 'activate PDF editing in the same open tab');
  passed('PDF-E001');
  const glyph = page(3) + ' .pdf-text [data-office-pdf-text]';
  await hit('jump to the third editable thumbnail', '.office-nav [data-office-pdf-page="3"]');
  const title = glyph + ':first-child';
  await until(() => evaluate(ui(title) + '?.textContent.includes(' + JSON.stringify(textWitness) + ')'), 'render the real title as a selectable native span');
  await mouseClick(title);
  await until(() => evaluate(ui(title) + '?.classList.contains("office-active-object")'), 'select the existing native PDF text block');
  await mode('只读');
  await settled('SHEET-7');
  assert.equal(await evaluate(ui(pageField) + '?.value'), '1');
  await until(async () => await activeDocument() === openedId && await painted(1)
    && await evaluate('Boolean(' + ui(modeButton('编辑')) + ')'), 'return to reading the same open PDF from the footer');
  await shot('checklist-pdf-47-footer-same-open-document');
  passed('PDF-U008','PDF-U009');
  await mode('编辑');
  await settled('SHEET-9');
  await until(() => evaluate(ui(title) + '?.classList.contains("office-active-object")'), 'restore the previously selected native text during a second edit session');
  passed('PDF-E002','PDF-E003','PDF-E036');

  const pageTab = ribbon + ' [role=tab][aria-label="页面"]';
  await hit('open the Page ribbon', pageTab);
  await until(() => evaluate(ui(pageTab) + '?.getAttribute("aria-selected") === "true"'
    + ' && Boolean(' + ui(ribbon + ' button[aria-label="裁剪页面"]:not(:disabled)') + ')'),
  'the selected Page tab exposes its native page crop command');
  await hit('edit the native crop boundary', ribbon + ' button[aria-label="裁剪页面"]');
  passed('PDF-E005');
  await evaluate(`(() => { const input = ${ui('.form-popover input[aria-label="右"]')};
    input.value = '408'; input.form.requestSubmit(); })()`);
  await until(async () => (await native(3)).pageSizes[2].cropBox[2] === 408, 'the native reader immediately reloads the modified CropBox');
  await until(() => evaluate('Boolean(' + ui('.pdf-dirty-status:not([hidden])') + ')'), 'show the unsaved native edit in the status bar');
  await saveDocument();
  await reopenSavedOffice(name, '.pdf-stage canvas.pdf-page');
  assert.deepEqual((await native(3)).pageSizes[2].cropBox, [28,40,408,540]);
  await goto(3);
  await tool('原始大小');
  await until(async () => closeTo((await rect(page(3))).width, 760 * 4 / 3), 'reopened raster uses the saved crop and unchanged UserUnit');
  assert.deepEqual((await native(3)).pageSizes[2].mediaBox, [10,20,540,600]);
  assert.equal((await native(3)).pageSizes[2].rotation, 0);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{ recursive:true });
    copyFileSync(path,join(savedChecklistSamples,'pdf-47-native-crop-desktop-reopened.pdf'));
  }
  await shot('checklist-pdf-47-reopened-crop-and-label');
  passed('PDF-E011','PDF-E028');
  const find = reader + ' input[type=search]';
  await mouseClick(find);
  assert.ok(await evaluate('document.activeElement === ' + ui(find)));
  const query = 'Engineering sheet';
  await call('Input.insertText', { text:query });
  await call('Input.dispatchKeyEvent', { type:'keyDown', key:'Enter', code:'Enter', windowsVirtualKeyCode:13 });
  await until(() => evaluate('getSelection()?.toString() === ' + JSON.stringify(query)), 'find native PDF text from the thin reading toolbar');
  await shot('checklist-pdf-47-reader-search');
  passed('PDF-U001');

  await mode('编辑');
  await hit('choose the intrinsically rotated second sheet', '.office-nav [data-office-pdf-page="2"]');
  if(context.visualWidth===416){
    await valueOf('.office-page-tools input[data-zoom]','200%');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="200%"'),'expose solid rotated glyph pixels in the narrow view');
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  }
  if(context.visualWidth===416) {
    assert.ok(await evaluate(`(()=>{
      const results=${ui('.pdf-results:not([hidden])')}, view=${ui('.pdf-document')};
      return results && view && results.getBoundingClientRect().top>=view.getBoundingClientRect().bottom-1;
    })()`),'the pinned results and the editable viewport are both visible without overlap');
    await shot('pdf-search-clear-of-page');
  }
  const rotatedWitness = pageWitnesses[1];
  await hit('select the native text interaction before probing the rotated page', ribbon + ' [role=tab][aria-label="编辑"]');
  const rotatedRuns = page(2) + ' [data-office-pdf-text]';
  const rotatedGlyph = await until(() => evaluate(`(() => {
    const nodes = [...document.querySelectorAll(${JSON.stringify(rotatedRuns)})];
    const found = nodes.find(node=>node.textContent.includes(${JSON.stringify(rotatedWitness)}));
    if (!found) return;
    found.scrollIntoView({block:'center',inline:'center'});
    const group = [...found.parentElement.children];
    return ${JSON.stringify(rotatedRuns)} + ':nth-child(' + (group.indexOf(found) + 1) + ')';
  })()`), 'expose a real glyph run on the intrinsically rotated page');
  const rotatedScene = await native(2);
  assert.equal(rotatedScene.pages[0].rotation,90);
  const sourceRuns = rotatedScene.pages[0].textItems.filter(run=>run.text.includes(rotatedWitness));
  assert.equal(sourceRuns.length,1);
  assert.equal(sourceRuns[0].editTarget.documentId,await activeDocument());
  assert.equal(typeof sourceRuns[0].editTarget.nodeId,'string');
  const ink = await until(() => evaluate(`(() => {
    const glyph = ${ui(rotatedGlyph)};
    const canvas = ${ui(paper(2))};
    if (!glyph || !canvas?.width) return;
    const text = glyph.getBoundingClientRect();
    const view = canvas.getBoundingClientRect();
    const scaleX = canvas.width / view.width, scaleY = canvas.height / view.height;
    const left = Math.max(0, Math.ceil((text.left - view.left) * scaleX));
    const top = Math.max(0, Math.ceil((text.top - view.top) * scaleY));
    const right = Math.min(canvas.width, Math.floor((text.right - view.left) * scaleX));
    const bottom = Math.min(canvas.height, Math.floor((text.bottom - view.top) * scaleY));
    const width = right-left, height = bottom-top;
    if (width < 3 || height < 3) return;
    const data = canvas.getContext('2d').getImageData(left,top,width,height).data;
    for (let row = 1; row < height-1; row++) {
      for (let column = 1; column < width-1; column++) {
        const index = row * width + column;
        const cross = [-width,-1,0,1,width].map(offset=>(index+offset)*4);
        if (!cross.every(offset=>data[offset]<80 && data[offset+1]<80 && data[offset+2]<80 && data[offset+3]>220)) continue;
        const x = view.left + (left+column+.5) / scaleX;
        const y = view.top + (top+row+.5) / scaleY;
        const hit = document.elementFromPoint(x,y);
        if (hit?.closest('.pdf-stage') === canvas.closest('.pdf-stage') && !hit.closest('button')) return {x,y};
      }
    }
  })()`), 'find a dark interior pixel of the actual painted rotated glyph').catch(async error=>{
    await shot('pdf-rotated-ink-diagnostic');
    const geometry=await evaluate(`(()=>{
      const glyph=${ui(rotatedGlyph)},p=${ui(paper(2))};
      return {glyph:glyph?.getBoundingClientRect().toJSON(),paper:p?.getBoundingClientRect().toJSON(),
        raster:[p?.width,p?.height],zoom:${ui('.pdf-zoom-status')}?.textContent};
    })()`);
    throw new Error(error.message+' '+JSON.stringify(geometry));
  });
  await call('Input.dispatchMouseEvent', {type:'mousePressed', ...ink, button:'left', buttons:1, clickCount:1});
  await call('Input.dispatchMouseEvent', {type:'mouseReleased', ...ink, button:'left', buttons:0, clickCount:1});
  await until(() => evaluate(ui(rotatedGlyph) + '?.classList.contains("office-active-object")'),
    'map the actual rotated-page pointer back to the source text operation').catch(async error => {
    const state = await evaluate(`({
      tool:document.querySelector('.pdf-document')?.dataset.pdfTool,
      target:document.elementFromPoint(${ink.x},${ink.y})?.outerHTML.slice(0,300),
      selection:document.querySelector('.pdf-selection-status')?.textContent,
      selected:[...document.querySelectorAll('.pdf-text .office-active-object')].map(span=>span.textContent),
      rotation:${ui(page(2) + ' .pdf-surface')}?.style.transform,
    })`);
    throw new Error(error.message+' '+JSON.stringify({ink,state}), {cause:error});
  });
  await hit('inspect the selected native text operand', ribbon + ' button[aria-label="编辑选中文字"]:not(:disabled)');
  assert.equal(await evaluate(ui('.form-popover input[aria-label="文字"]') + '.value'),sourceRuns[0].text);
  await shot('checklist-pdf-47-rotated-native-text-hit');
  await call('Input.dispatchKeyEvent', {type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(() => evaluate('!' + ui('.form-popover')), 'close the verified rotated text form');
  passed('PDF-R413');
}
