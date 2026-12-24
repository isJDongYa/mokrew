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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const pdf='pdf-57-image-transform-input.pdf';
export const pdfImageTransformFixtures=[['pdf-57-canal-shared-image-occurrences.pdf',pdf]];
const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
const matrix=[126,0,0,76,50,180];

export async function checkPdfImageTransformDesktop(context) {
  const {activeDocument,call,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,
    savedChecklistSamples,shot,ui,until,valueOf}=context;
  const source=join(project,pdf);
  const before=readFileSync(source);
  const preview=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content.pages[0];
  const pixel=async (x,y)=>evaluate(`(() => {
    const paper=${ui(canvas)};
    if (!paper?.width) return;
    const data=paper.getContext('2d').getImageData(Math.floor(paper.width*${x/520}),Math.floor(paper.height*${1-y/370}),1,1).data;
    return [data[0],data[1],data[2]].map(channel=>Math.round((channel*data[3]+255*(255-data[3]))/255));
  })()`);
  const paper=async()=>until(()=>evaluate(`(() => { const area=${ui(canvas)}?.getBoundingClientRect();
    return area?.width && {left:area.left,top:area.top,width:area.width,height:area.height}; })()`),'mount the native image canvas');
  const at=(area,x,y)=>({x:area.left+area.width*x/520,y:area.top+area.height*(1-y/370)});
  const press=(point,modifiers=0)=>call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1,modifiers});
  const drag=(point,modifiers=0)=>call('Input.dispatchMouseEvent',{type:'mouseMoved',...point,button:'left',buttons:1,modifiers});
  const release=(point,modifiers=0)=>call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',clickCount:1,modifiers});
  const key=(type,name,code,virtual,modifiers=0)=>call('Input.dispatchKeyEvent',{
    type,key:name,code,windowsVirtualKeyCode:virtual,modifiers,
  });
  const click=async point=>{await press(point);await release(point);};
  const status=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const drawing='.pdf-image-transform[data-pdf-image-dragging]';
  const readout='.pdf-transform-value';
  const rightGrip='.pdf-image-transform-handle[data-pdf-image-corner="1,0.5"]';
  const gripBox=selector=>until(()=>evaluate(`(() => {
    const handle=${ui(selector)}, box=handle?.getBoundingClientRect();
    if (!box?.width) return;
    const x=box.left+box.width/2,y=box.top+box.height/2;
    if(handle.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'reach the actual image grip '+selector).catch(async error=>{
    await shot('pdf-image-grip-blocked');
    const state=await evaluate(`(()=>{
      const grip=${ui(selector)}?.getBoundingClientRect(),viewport=${ui('.pdf-document')};
      return {grip:grip?.toJSON(),viewport:viewport.getBoundingClientRect().toJSON(),
        hit:grip&&document.elementFromPoint(grip.x+grip.width/2,grip.y+grip.height/2)?.outerHTML.slice(0,180),
        scroll:[viewport.scrollLeft,viewport.scrollTop],selected:${ui('.pdf-selection-status')}?.textContent};
    })()`);
    throw new Error(error.message+' '+JSON.stringify(state),{cause:error});
  });
  const ghostPlacement=()=>evaluate(`(() => {
    const points=${ui(drawing+' polygon')}?.getAttribute('points')?.split(' ').map(pair=>pair.split(',').map(Number));
    if(!points) return;
    const xs=points.map(p=>p[0]*.52), ys=points.map(p=>370-p[1]*.37);
    return {x:Math.min(...xs),y:Math.min(...ys),width:Math.max(...xs)-Math.min(...xs),height:Math.max(...ys)-Math.min(...ys)};
  })()`);
  const nearly=(actual,expected,error=.25)=>Math.abs(actual-expected)<error;
  await resize(1530,980);
  await openOffice(pdf,canvas);
  await hit('fit the entire PDF paper','button[aria-label="适应整页"]');
  await until(async()=>JSON.stringify(await pixel(165,248))==='[255,255,255]','review the empty source region before resizing');
  await hit('enter the PDF native editor','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(`Boolean(${ui('.pdf-stage[data-page="1"] [data-office-pdf-text]')})`),'the edited page mounts before targeting its image');
  let area=await paper();
  await click(at(area,85,210));
  const handle='.pdf-image-transform-handle[data-pdf-image-corner="1,1"]';
  await until(()=>evaluate(`document.querySelectorAll('.pdf-image-transform .pdf-image-transform-handle').length===8 && ${ui(handle)}?.getBoundingClientRect().width>4`),
    'show four corner and four edge handles around the selected image');
  const selectedArea=await paper();
  for (const name of ['left','top','width','height'])assert.ok(nearly(selectedArea[name],area[name],1),
    JSON.stringify({message:'Image selection must leave fit-to-page geometry stable',area,selectedArea}));
  const gripLayout=await evaluate(`Array.from(document.querySelectorAll('.pdf-image-transform-handle'),handle=>{
    const bounds=handle.getBoundingClientRect(),x=bounds.left+bounds.width/2,y=bounds.top+bounds.height/2;
    return {index:handle.dataset.pdfImageCorner,x,y,cursor:getComputedStyle(handle).cursor,
      generous:handle===document.elementFromPoint(bounds.right+1,y)};
  })`);
  assert.equal(gripLayout.length,8);
  assert.deepEqual(new Set(gripLayout.map(grip=>grip.cursor)),new Set(['ew-resize','ns-resize','nesw-resize','nwse-resize']));
  for(const grip of gripLayout) {
    const [u,v]=grip.index.split(',').map(Number);
    const expected=at(area,50+100*u,180+60*v);
    assert.ok(nearly(grip.x,expected.x,1) && nearly(grip.y,expected.y,1) && grip.generous,JSON.stringify({grip,expected}));
  }
  await shot('checklist-pdf-image-transform-handles');
  const right=await gripBox(rightGrip);
  const tooNarrow={x:right.x-area.width*115/520,y:right.y-26};
  await press(right);
  await drag(tooNarrow);
  await until(async()=>{const ghost=await ghostPlacement();return ghost && nearly(ghost.width,1) && nearly(ghost.height,60);},
    'clamp the side grip at one point without changing height or flipping the image');
  await key('keyDown','Escape','Escape',27);
  await key('keyUp','Escape','Escape',27);
  await release(tooNarrow);
  assert.equal(await status(),0);

  const topRight=await gripBox(handle);
  const larger={x:topRight.x+area.width*19/520,y:topRight.y-area.height*7/370};
  await press(topRight);
  await drag(larger);
  const free=await until(async()=>{const ghost=await ghostPlacement();return ghost && ghost.width>115 && ghost;},'preview free corner dimensions');
  assert.match(await evaluate(ui(readout)+'?.textContent'),/^\d+(?:\.\d+)? × \d+(?:\.\d+)? pt$/u);
  assert.match(await evaluate(ui(handle)+'.dataset.hint'),/Ctrl.*Alt.*Shift/u);
  assert.ok(Math.abs(free.width/free.height-100/60)>.04);
  await key('keyDown','Meta','MetaLeft',91,4);
  await until(async()=>{const ghost=await ghostPlacement();return ghost && nearly(ghost.width/ghost.height,100/60,.003);},
    'holding Command with the mouse stationary preserves the aspect ratio');
  await key('keyDown','Alt','AltLeft',18,5);
  await until(async()=>{const ghost=await ghostPlacement();return ghost && nearly(ghost.x+ghost.width/2,100) && nearly(ghost.y+ghost.height/2,210);},
    'adding Option resizes from the original centre at the same pointer location');
  await key('keyUp','Alt','AltLeft',18,4);
  await until(async()=>{const ghost=await ghostPlacement();return ghost && nearly(ghost.x,50) && nearly(ghost.y,180);},
    'releasing Option returns the anchor to the opposite corner');
  await key('keyUp','Meta','MetaLeft',91);
  await until(async()=>{const ghost=await ghostPlacement();return ghost && nearly(ghost.width,free.width) && nearly(ghost.height,free.height);},
    'releasing Command restores the unmodified preview');
  await key('keyDown','Control','ControlLeft',17,2);
  await key('keyDown','Alt','AltLeft',18,3);
  const resized=await until(async()=>{
    const ghost=await ghostPlacement();
    return ghost && nearly(ghost.width/ghost.height,100/60,.003) && nearly(ghost.x+ghost.width/2,100)
      && nearly(ghost.y+ghost.height/2,210) && ghost;
  },'preview the same centre and aspect using Control and Option');
  await shot('pdf-image-resize-proportional-around-centre');
  await evaluate('window.pdfSizeBefore='+ui(canvas));
  await release(larger,3);
  await key('keyUp','Alt','AltLeft',18,2);
  await key('keyUp','Control','ControlLeft',17);
  const matchesSize=position=>['x','y','width','height'].every(key=>nearly(position[key],resized[key]));
  await until(async()=>matchesSize((await preview(1)).images[0].editablePlacement),'commit the same shape shown in the preview');
  await until(()=>evaluate(`${ui(canvas)} && ${ui(canvas)}!==window.pdfSizeBefore`),'paint the committed centered image');
  assert.equal(await status(),1);
  await evaluate('window.pdfSizeBefore='+ui(canvas));
  await hit('undo the centered resize','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(()=>evaluate(`${ui(canvas)} && ${ui(canvas)}!==window.pdfSizeBefore`),'paint the original image after undoing the centered resize');
  assert.deepEqual((await preview(1)).images[0].transform,[100,0,0,60,50,180]);
  await hit('open the native content settings','.document-ribbon [role=tab][aria-label="编辑"]');
  await hit('show the PDF-only alignment preferences','.document-ribbon button[aria-label="尺寸与对齐设置"]:enabled');
  await valueOf('.form-popover input[aria-label="解除吸附距离（屏幕 px）"]','14');
  await hit('apply the adjustable release distance','.form-popover button[type=submit]:enabled');
  await until(()=>evaluate('!'+ui('.form-popover')),'persist the revised PDF alignment tolerance');
  area=await paper();
  await click(at(area,85,210));
  await gripBox(handle);
  await evaluate('window.pdfAlignmentBefore='+ui(canvas));
  const alignmentFrom={x:area.left+area.width*85/520,y:area.top+area.height*(1-210/370)};
  const alignmentTo={...alignmentFrom,x:alignmentFrom.x-48.5*area.width/520};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...alignmentFrom,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...alignmentTo,button:'left',buttons:1});
  await until(()=>evaluate('Boolean('+ui('.pdf-alignment-guides line[x1="0"][x2="0"]')+')'),'show a smart guide as the image nears the actual page edge');
  assert.match(await evaluate(ui(readout)+'?.textContent'),/^X 0 · Y 180 pt$/u);
  const edgeX=alignmentFrom.x-50*area.width/520;
  await drag({...alignmentFrom,x:edgeX+10});
  await until(()=>evaluate(ui(readout)+'?.textContent.startsWith("X 0 ·") && Boolean('+ui('.pdf-alignment-guides line[x1="0"][x2="0"]')+')'),
    'hold the engaged guide ten pixels from the page edge after widening its release tolerance');
  await drag({...alignmentFrom,x:edgeX+40});
  await until(()=>evaluate('!'+ui('.pdf-alignment-guides line[x1="0"][x2="0"]')),'drop the original alignment beyond the configured tolerance');
  await drag(alignmentTo);
  await until(()=>evaluate('Boolean('+ui('.pdf-alignment-guides line[x1="0"][x2="0"]')+')'),'reacquire the paper edge before releasing the image');
  await shot('pdf-image-edge-alignment');
  const beforeRelease=await evaluate(ui(drawing+' polygon')+'.getAttribute("points")');
  await evaluate(`(() => {
    const fetch=window.fetch;
    const state={ready:false};
    window.pdfPlacementReply=state;
    window.fetch=(url,options)=>{
      if(url!=='/api/action' || typeof options?.body!=='string') return fetch(url,options);
      const {action,args}=JSON.parse(options.body);
      if(action!=='document.pdfEdit' || args?.edit?.operation!=='setImagePlacement') return fetch(url,options);
      const reply=fetch(url,options).then(response=>{state.ready=true;return response});
      return new Promise((resolve,reject)=>{state.deliver=()=>reply.then(resolve,reject)});
    };
    state.restore=()=>{window.fetch=fetch};
  })()`);
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...alignmentTo,button:'left',clickCount:1});
  await until(()=>evaluate('window.pdfPlacementReply.ready && Boolean('+ui('[data-pdf-transform-pending]')+')'),
    'keep the released image preview as the actual native change is being delivered');
  assert.equal(await evaluate(ui(drawing+' polygon')+'.getAttribute("points")'),beforeRelease);
  assert.equal(await evaluate('Boolean('+ui('[data-pdf-object-drag],.pdf-alignment-guides')+')'),false);
  assert.equal(await evaluate('Boolean('+ui(readout)+')'),false);
  await shot('pdf-move-release-keeps-preview-until-native-result');
  await evaluate('window.pdfPlacementReply.restore(); window.pdfPlacementReply.deliver()');
  await until(async()=>Math.abs((await preview(1)).images[0].transform[4])<.01,'snap the active image to the native page edge');
  await until(()=>evaluate('!'+ui('.pdf-alignment-guides')),'release clears the transient alignment guides');
  await until(()=>evaluate(`${ui(canvas)} && ${ui(canvas)}!==window.pdfAlignmentBefore`),'remount the native image at the snapped location');
  await evaluate('window.pdfAlignmentBefore='+ui(canvas));
  await hit('undo the aligned move','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await preview(1)).images[0].transform[4]===50,'restore the original image location');
  await until(()=>evaluate(`${ui(canvas)} && ${ui(canvas)}!==window.pdfAlignmentBefore`),'wait for the undone page canvas and its live controls');
  const refit=await paper();
  const selection={x:refit.left+refit.width*85/520,y:refit.top+refit.height*(1-210/370)};
  await click(selection);
  await gripBox(handle);
  await press(selection);
  const centerTarget={...selection,x:selection.x+(260-100)*refit.width/520};
  await drag(centerTarget);
  await until(()=>evaluate('Boolean('+ui('.pdf-alignment-guides line[x1="500"][x2="500"]')+')'),'align the image center with the native page center');
  await shot('pdf-image-center-alignment');
  const baselineTarget={x:centerTarget.x,y:centerTarget.y-(330-240)*refit.height/370};
  await drag(baselineTarget);
  await until(()=>evaluate(`Array.from(document.querySelectorAll('.pdf-alignment-guides line')).some(line=>{
    const a=Number(line.getAttribute('y1')),b=Number(line.getAttribute('y2'));return a===b && Math.abs(a-(1-330/370)*1000)<.03;
  })`),'align the visible top edge to the neighbouring native text baseline');
  await shot('pdf-image-aligned-to-neighbour-text-baseline');
  await key('keyDown','Escape','Escape',27);
  await key('keyUp','Escape','Escape',27);
  await release(baselineTarget);
  assert.deepEqual((await preview(1)).images[0].transform,[100,0,0,60,50,180]);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...selection,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...selection,button:'left',clickCount:1});
  const adjustedHandle=await until(()=>evaluate(`(() => {
    const handle=${ui(handle)};
    if(!handle) return;
    const b=handle.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    return handle.contains(document.elementFromPoint(x,y)) && {x,y};
  })()`),'locate the active resize grip after the alignment undo');
  const finishResize={x:adjustedHandle.x+refit.width*22.7/520,y:adjustedHandle.y-refit.height*18.5/370};
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...adjustedHandle});
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...adjustedHandle,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...finishResize,button:'left',buttons:1,modifiers:8});
  await until(()=>evaluate('Boolean('+ui('.pdf-image-transform[data-pdf-image-dragging]')+')'),'draw the scaled image preview');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...finishResize,button:'left',clickCount:1,modifiers:8});
  await until(async()=> (await preview(1)).images.some(item=>JSON.stringify(item.transform)===JSON.stringify(matrix)),
    'resizing with Shift snaps both target coordinates to the eight-point grid');
  assert.deepEqual((await preview(1)).images[1].transform,[100,0,0,60,250,180]);
  const expanded=await until(async()=>{ const rgb=await pixel(165,248);return rgb && rgb.some(channel=>channel<230) && rgb },
    'the resized native image paints inside the previously blank region');
  await saveDocument();
  assert.deepEqual(readFileSync(source).subarray(0,before.length),before);
  await reopenSavedOffice(pdf,canvas);
  assert.deepEqual((await preview(1)).images[0].transform,matrix);
  assert.deepEqual((await preview(2)).images[0].transform,[100,0,0,60,50,180]);
  await until(async()=>JSON.stringify(await pixel(165,248))===JSON.stringify(expanded),'the resized native geometry paints again after completely reopening');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(source,join(savedChecklistSamples,'pdf-57-transform-handles-native-reopened.pdf'));
  }
  await shot('checklist-pdf-image-transform-saved-reopened');
  await hit('reenter editing for image rotation','button.document-mode[aria-label="编辑"]');
  await hit('show image tools','.document-ribbon [role=tab][aria-label="编辑"]');
  await until(()=>evaluate(`${ui('.pdf-document')}?.dataset.pdfTool==='content' && Boolean(${ui('.pdf-stage[data-page="1"] [data-office-pdf-text]')})`),
    'mount the native images in the reopened edit revision');
  const adjusted=await paper();
  const imagePoint={x:adjusted.left+adjusted.width*113/520,y:adjusted.top+adjusted.height*(1-218/370)};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...imagePoint,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...imagePoint,button:'left',clickCount:1});
  const rotation='.pdf-image-transform button[aria-label="旋转图片"]';
  const turn=await until(()=>evaluate(`(() => {
    const handle=${ui(rotation)};if(!handle) return;
    const b=handle.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    return handle.contains(document.elementFromPoint(x,y)) && {x,y};
  })()`),'locate the outer rotation handle and its hit area').catch(async error=>{
    await shot('pdf-image-rotation-reopened-diagnostic');
    const live=await evaluate(`({tool:${ui('.pdf-document')}?.dataset.pdfTool, status:${ui('.pdf-selection-status')}?.textContent,
      point:document.elementFromPoint(${imagePoint.x},${imagePoint.y})?.outerHTML.slice(0,160),
      frame:Boolean(${ui('.pdf-image-transform')})})`);
    throw new Error(error.message+' '+JSON.stringify(live),{cause:error});
  });
  const dx45=turn.x-imagePoint.x,dy45=turn.y-imagePoint.y;
  const at45={x:imagePoint.x+(dx45+dy45)*Math.SQRT1_2,y:imagePoint.y+(dy45-dx45)*Math.SQRT1_2};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...turn,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at45,button:'left',buttons:1,modifiers:8});
  await until(()=>evaluate(ui('.pdf-image-angle:not([hidden])')+'?.textContent==="45°"'),'preview the snapped angle at the handle');
  await shot('pdf-image-rotation-45-deg');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at45,button:'left',clickCount:1,modifiers:8});
  await until(async()=>Math.abs((await preview(1)).images[0].editablePlacement.rotation-45)<.001,'write the native rotated image matrix');
  assert.deepEqual((await preview(1)).images[1].transform,[100,0,0,60,250,180]);
  await hit('undo native image rotation','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>JSON.stringify((await preview(1)).images[0].transform)===JSON.stringify(matrix),'restore the exact unrotated native placement');
  await hit('redo native image rotation','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>Math.abs((await preview(1)).images[0].editablePlacement.rotation-45)<.001,'restore the written angle');
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-57-rotated-image-reopened.pdf'));
  await reopenSavedOffice(pdf,canvas);
  assert.ok(Math.abs((await preview(1)).images[0].editablePlacement.rotation-45)<.001);
  assert.deepEqual((await preview(2)).images[0].transform,[100,0,0,60,50,180]);
  const originalPlacements=[(await preview(1)).images.map(image=>image.transform),(await preview(2)).images.map(image=>image.transform)];
  await hit('show facing pages before moving an image','button[aria-label="对页"]');
  const cover='button[aria-label="独立封面"][aria-pressed="true"]';
  if(await evaluate('Boolean('+ui(cover)+')')) await hit('show the first page beside the second',cover);
  await hit('fit both sides of the PDF spread','button[aria-label="适应整页"]');
  await hit('edit the PDF while both pages remain in view','button.document-mode[aria-label="编辑"]');
  await hit('show native content tools','.document-ribbon [role=tab][aria-label="编辑"]');
  const secondStage='.pdf-stage[data-page="2"]:not([hidden])';
  const pair=await until(()=>evaluate(`(() => {
    const first=${ui(canvas)}, second=${ui(secondStage+' canvas.pdf-page')};
    const view=${ui('.document-body.pdf-document')}?.getBoundingClientRect();
    const nav=${ui('.office-nav [aria-current="page"]')}?.getBoundingClientRect();
    const tab=${ui('.document-ribbon [role=tab][aria-label="编辑"][aria-selected="true"]')};
    if(!first || !second || !view || !nav?.width || !tab) return;
    const a=first.getBoundingClientRect(),b=second.getBoundingClientRect();
    if(!a.width || !b.width || a.left<nav.right || a.top<view.top) return;
    const y=Math.max(a.top,b.top)+Math.min(a.height,b.height)/2;
    const gap={x:(Math.min(a.right,b.right)+Math.max(a.left,b.left))/2,y};
    const to={x:b.left+b.width/2,y};
    if(document.elementFromPoint(a.left+a.width*113/520,a.top+a.height*(1-218/370))?.closest('.pdf-stage')?.dataset.page==='1'
      && document.elementFromPoint(to.x,to.y)?.closest('.pdf-stage')?.dataset.page==='2'
      && !document.elementFromPoint(gap.x,gap.y)?.closest('.pdf-stage')) return {a:a.toJSON(),gap,to};
  })()`),'locate the real targets on each side and the gap between them');
  const viewState=()=>evaluate(`({page:${ui('.pdf-page-status')}.textContent,
    thumbnail:${ui('.office-nav [aria-current="page"]')}?.dataset.officePdfPage})`);
  const beforeGap=await viewState();
  await click(pair.gap);
  assert.deepEqual(await viewState(),beforeGap);
  assert.equal(await status(),0);
  let grab=at(pair.a,113,218);
  await click(grab);
  await gripBox(rightGrip).catch(async error=>{
    const target=await evaluate(`(() => {
      const at=document.elementFromPoint(${grab.x},${grab.y});
      const handle=${ui(rightGrip)};
      const area=handle?.getBoundingClientRect();
      return {page:${ui(canvas)}.getBoundingClientRect().toJSON(),target:at?.outerHTML.slice(0,350),
        grip:area?.toJSON(),over:area&&document.elementFromPoint(area.x+area.width/2,area.y+area.height/2)?.outerHTML.slice(0,350)};
    })()`);
    await shot('pdf-image-selection-in-spread');
    console.error(JSON.stringify({pair,grab,target}));
    throw error;
  });
  const rotatedCursor=await evaluate(`getComputedStyle(${ui(rightGrip)}).cursor`);
  assert.equal(rotatedCursor,'nesw-resize');
  if(context.visualWidth===416){
    const interior=()=>evaluate(`(()=>{
      const frame=${ui('.pdf-image-transform')};
      if(!frame)return;
      const grips=Array.from(frame.querySelectorAll('.pdf-image-transform-handle'),h=>{
        const r=h.getBoundingClientRect();
        return [r.left+r.width/2,r.top+r.height/2,r.width];
      });
      if(grips.length!==8)return;
      const x=(grips[0][0]+grips[2][0])/2,y=(grips[0][1]+grips[2][1])/2;
      const at=document.elementFromPoint(x,y);
      return {x,y,grips,gap:frame.style.getPropertyValue('--pdf-image-grip-gap'),hit:at?.outerHTML.slice(0,98),
        cursor:at&&getComputedStyle(at).cursor,stage:at?.closest('.pdf-stage')?.dataset.page,button:!!at?.closest('button')};
    })()`);
    const target=await until(interior,'calculate the center of the rotated native image');
    assert.ok(!target.button && target.stage==='1',JSON.stringify(target));
    grab={x:target.x,y:target.y};
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...grab});
    await until(async()=> (await interior())?.cursor==='move','show the actual move cursor inside the rotated image')
      .catch(async error=>{console.error(JSON.stringify(await interior()));throw error});
    await shot('pdf-small-image-interior');
  }
  await press(grab);
  const moved={x:grab.x+20,y:grab.y+18};
  await drag(moved,1);
  await until(()=>evaluate('Boolean('+ui(drawing)+')'),'show the native image ghost before crossing pages');
  await drag(pair.gap);
  const cursorAt=point=>evaluate(`getComputedStyle(document.elementFromPoint(${point.x},${point.y})).cursor`);
  await until(async()=>await cursorAt(pair.gap)==='no-drop','forbid a drop on the blank workbench').catch(async error=>{
    const state=await evaluate(`(()=>{
      const desc=p=>{const n=document.elementFromPoint(p.x,p.y);return n&&[n.outerHTML.slice(0,144),getComputedStyle(n).cursor]};
      return {grab:desc(${JSON.stringify(grab)}),gap:desc(${JSON.stringify(pair.gap)}),
        page:${ui(canvas)}.getBoundingClientRect().toJSON(),mode:${ui('.pdf-document')}.dataset.pdfObjectDrag};
    })()`);
    await shot('pdf-image-gap-witness');
    console.log(JSON.stringify({pair,state}));throw error;
  });
  await drag(pair.to);
  await until(async()=>await cursorAt(pair.to)==='no-drop','show the prohibited cursor on the neighbouring page');
  await shot('pdf-image-no-drop-on-the-neighbouring-page');
  await release(pair.to);
  assert.equal(await evaluate('Boolean('+ui('[data-pdf-object-drag]')+')'),false);
  assert.equal(await status(),0);
  assert.deepEqual((await preview(1)).images.map(image=>image.transform),originalPlacements[0]);
  assert.deepEqual((await preview(2)).images.map(image=>image.transform),originalPlacements[1]);
  await click(pair.to);
  await until(async()=> (await viewState()).page.startsWith('2 /') && (await viewState()).thumbnail==='2',
    'a click directly on the other sheet updates the logical target and active thumbnail');

  await hit('open home ribbon for the in-editor page controls','.document-ribbon [role=tab][aria-label="开始"]');
  await hit('show scrollable pages for the drag edge','button[aria-label="连续查看"]');
  await valueOf('.office-page-tools input[aria-label="页码"]','1');
  await valueOf('.office-page-tools input[data-zoom]','200%');
  await hit('show native content tools in the scrolling view','.document-ribbon [role=tab][aria-label="编辑"]');
  const zoomed=await until(async()=>{const bounds=await paper();return bounds.width>1200 && bounds;},'zoom the page taller than the scrollport');
  const view='.document-body.pdf-document';
  const metrics=()=>evaluate(`(() => {const view=${ui(view)}, box=view.getBoundingClientRect();
    return {top:box.top,bottom:box.top+view.clientHeight,y:view.scrollTop};})()`);
  await evaluate(`(()=>{
    const view=${ui(view)},page=${ui(canvas)};
    view.scrollTop=0;
    const x=page.getBoundingClientRect().left+page.getBoundingClientRect().width*(113/520);
    view.scrollLeft+=x-view.getBoundingClientRect().left-view.clientWidth/2;
  })()`);
  const areaAtTop=await paper();
  const scrolledFrom=at(areaAtTop,113,218);
  assert.equal(await evaluate(`document.elementFromPoint(${scrolledFrom.x},${scrolledFrom.y})?.closest('.pdf-stage')?.dataset.page`),'1');
  const bounds=await metrics();
  assert.ok(zoomed.height>bounds.bottom-bounds.top && scrolledFrom.y>bounds.top && scrolledFrom.y<bounds.bottom);
  await click(scrolledFrom);
  await gripBox(rightGrip);
  await press(scrolledFrom);
  const edge={x:scrolledFrom.x,y:bounds.bottom-8};
  await drag(edge,1);
  await until(async()=> (await metrics()).y>bounds.y+24,'holding the captured pointer at the bottom scrolls the live viewport');
  await until(()=>evaluate(`(() => {const hint=${ui(readout)}, b=hint?.getBoundingClientRect();
    return b && b.bottom<=${edge.y}-12 && b.top>=${bounds.top}+4 && getComputedStyle(hint).pointerEvents==='none';})()`),
    'flip the live position feedback above the pointer and keep it transparent to hit testing');
  await shot('pdf-transform-value-flipped-inside-visible-page-viewport');
  const trace=()=>evaluate(ui(drawing+' polygon')+'?.getAttribute("points")');
  const firstTrace=await until(trace,'retain the ghost at the edge');
  await until(async()=>{const points=await trace();return points && points!==firstTrace;},'reproject the preview while the pointer remains stationary');
  const scrolledDown=(await metrics()).y;
  const upper={x:edge.x,y:bounds.top+8};
  await drag(upper,1);
  await until(async()=> (await metrics()).y<scrolledDown-12,'reversing the captured pointer scrolls in the opposite direction');
  await key('keyDown','Escape','Escape',27);
  await key('keyUp','Escape','Escape',27);
  const afterEscape=await metrics();
  await release(upper,1);
  assert.equal(await evaluate('Boolean('+ui('[data-pdf-object-drag],.pdf-alignment-guides,'+drawing)+')'),false);
  assert.equal(await evaluate('Boolean('+ui(readout)+')'),false);
  assert.equal((await metrics()).y,afterEscape.y);
  assert.equal(await status(),0);
  assert.deepEqual((await preview(1)).images.map(image=>image.transform),originalPlacements[0]);
  assert.deepEqual((await preview(2)).images.map(image=>image.transform),originalPlacements[1]);
  await hit('open the real view controls for the precise picture panel','.document-ribbon [role=tab][aria-label="开始"]');
  await hit('view the precise picture on one page','.office-page-tools button[aria-label="单页查看"]');
  await hit('fit the PDF before the view rotation','.office-page-tools button[aria-label="适应整页"]');
  await hit('rotate the picture test page clockwise','.office-page-tools button[aria-label="顺时针旋转视图"]');
  await valueOf('.office-page-tools input[aria-label="页码"]','1');
  await evaluate(ui(view)+'.scrollTop=0');
  await hit('display the precise geometry inspector','.document-ribbon button[aria-label="属性窗格"]');
  await hit('select the edit mode after rotating the page','.document-ribbon [role=tab][aria-label="编辑"]');
  const onTurn=await until(()=>evaluate(`(() => {
    const paper=${ui('.pdf-stage[data-page="1"]')}, b=paper?.getBoundingClientRect();
    if(!b?.width || !paper.querySelector('.pdf-surface')?.style.transform.includes('rotate(90deg)'))return;
    const x=b.left+b.width*${218/370},y=b.top+b.height*${113/520};
    if (paper.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'reach the same native picture on the rotated paint surface').catch(async error=>{
    await shot('pdf-precise-image-pointer-diagnostic');
    throw new Error(error.message+' '+JSON.stringify(await evaluate(`({page:${ui('.pdf-page-status')}?.textContent,
      transform:${ui('.pdf-stage[data-page="1"] .pdf-surface')}?.style.transform,tool:${ui(view)}?.dataset.pdfTool})`)),{cause:error});
  });
  await click(onTurn);
  const props='.pdf-object-properties';
  const imageWidth=props+' input[aria-label="图片宽度（pt）"]';
  const imageX=props+' input[aria-label="横向位置（pt）"]';
  await until(()=>evaluate(`${ui(imageWidth)}?.value==='126' && ${ui(imageX)}?.value==='50' && ${ui(props+' input[aria-label="旋转（°）"]')}?.value==='45'`),
    'show unrotated PDF coordinates and the actual image angle in the precise panel');
  assert.match(await evaluate(ui(props+' .pdf-object-property-note')+'.textContent'),/PDF 坐标 \(0, 0\)/u);
  await valueOf(imageWidth,'-12');
  await until(()=>evaluate(ui(imageWidth)+'?.getAttribute("aria-invalid")==="true"'),'reject the impossible native width without a transaction');
  assert.equal(await status(),0);
  await valueOf(imageWidth,'130');
  await until(async()=>nearly((await preview(1)).images[0].editablePlacement.width,130,.001),'write the repaired precision value in native axes');
  await shot('pdf-rotated-view-picture-properties-pdf-coordinates');
  await hit('undo the precise change','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>nearly((await preview(1)).images[0].editablePlacement.width,126,.001),'undo the native numeric change');
  await hit('redo the precise change','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>nearly((await preview(1)).images[0].editablePlacement.width,130,.001),'redo the same width');
  await saveDocument();
  await reopenSavedOffice(pdf,canvas);
  assert.ok(nearly((await preview(1)).images[0].editablePlacement.width,130,.001));
  assert.deepEqual((await preview(2)).images.map(image=>image.transform),originalPlacements[1]);
  if(savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-57-precise-geometry-on-rotated-view-reopened.pdf'));
  passed('PDF-E044','PDF-E045','PDF-E051');
}
