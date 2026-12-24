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
import { strFromU8,unzipSync } from 'fflate';
import { assertShapeNativePackage,nativeShapeFixture,nativeShapeSamples } from './check-xlsx-native-shapes.mjs';

export const nativeShapeFixtures = [nativeShapeFixture];

export async function checkXlsxNativeShapes({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,evaluate,until,shot,passed,
  hit,pressEnter,toggleMax,resize,project,savedChecklistSamples,ui,valueOf,waitForForm,call,mousePoint}) {
  const grid='.worksheet-grid:not([hidden])';
  const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const selected=sample=>'.worksheet-drawing[data-drawing-name='+JSON.stringify(sample.name)+']';
  const button=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const tab=label=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(label)+']';
  const submit='.form-popover button[type=submit]';
  const form=label=>'.form-popover [aria-label='+JSON.stringify(label)+']';
  const path=join(project,nativeShapeFixture);
  const {shape,box,art}=nativeShapeSamples;
  const original=readFileSync(path);
  const ready=(selector,detail)=>until(()=>evaluate('Boolean('+ui(selector)+')'),detail);
  async function positioned(sample,ref) {
    await until(()=>evaluate(`(() => {
      const art=${ui(selected(sample))}?.getBoundingClientRect(), cell=${ui(cell(ref))}?.getBoundingClientRect();
      const css=getComputedStyle(${ui(cell(ref))});
      const scale=Number(css.getPropertyValue('--sheet-axis-zoom')||1)*Number(css.getPropertyValue('--worksheet-grid-density')||1);
      return art && cell && Math.abs(art.left-cell.left)<2 && Math.abs(art.top-cell.top)<2
        && Math.abs(art.width-${sample.width}*scale)<2 && Math.abs(art.height-${sample.height}*scale)<2;
    })()`),'the native drawing position and extent match '+ref);
  }
  async function insert(action, ref, fields) {
    await pressEnter('.worksheet-formula-editing input:first-child',ref);
    await ready(cell(ref)+'.worksheet-active-cell','select '+ref+' as the drawing placement');
    await hit('open Insert tools',tab('插入'));
    const reachable=selector=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length && !'+ui(selector)+'?.closest("[inert]"))');
    const group='其他插入选项';
    let command=button(action);
    if (!await reachable(command)) {
      const compact='.office-group-trigger[aria-label="'+group+'"]:not([hidden])';
      if(await reachable(compact))await hit('open precision insertion tools',compact);
      else{
        await hit('open insertion overflow','.document-ribbon:not([hidden]) .office-group-overflow:not([hidden])');
        await hit('open precision group','[role=menuitem][aria-label="'+group+'"]');
      }
      command='.office-group-popup button[aria-label="'+action+'"]:not(:disabled)';
    }
    await hit('start '+action,command);
    await ready(submit,'show the drawing creation controls');
    for (const [label,value] of Object.entries(fields)) await valueOf(form(label),value);
    await hit('commit '+action,submit);
    await waitForForm();
  }
  async function paint() {
    await positioned(shape,'B4');
    await positioned(box,'E4');
    await positioned(art,'C10');
    const shapePanel = ui(selected(shape)+' .sheet-drawing-shape[data-preset="ellipse"]');
    const ellipse=await until(()=>evaluate(`(() => {
      const edge=${shapePanel}?.querySelector('svg path[fill]:not([fill="none"])');
      if(!edge)return;
      const {width,height}=edge.getBBox(),p=(x,y)=>edge.isPointInFill(new DOMPoint(x*width,y*height));
      return {fill:getComputedStyle(edge).fill,inside:[p(.5,.5),p(.05,.5),p(.5,.05)],corners:[p(.05,.05),p(.95,.05),p(.05,.95),p(.95,.95)]};
    })()`),'paint the native vector ellipse');
    assert.deepEqual(ellipse,{fill:'rgb(199, 68, 96)',inside:[true,true,true],corners:[false,false,false,false]});
    const html = await evaluate(`Array.from(${ui(selected(box))}.querySelectorAll('.sheet-drawing-text-box .sheet-drawing-paragraph'),row=>{
      const box=row.getBoundingClientRect(), run=row.querySelector('span');
      return {text:row.textContent,top:box.top,height:box.height,font:run&&getComputedStyle(run).fontSize};
    })`);
    assert.deepEqual(html.map(item=>item.text),box.text.split('\n'));
    assert.ok(html[1].top >= html[0].top+html[0].height-1 && html[0].font==='18px',JSON.stringify(html));
    const warped=selected(art)+' [data-word-art="textWave1"] svg';
    await ready(warped,'paint a native WordArt run on its DrawingML wave');
    const visible=await evaluate(`(() => {
      const art=${ui(warped)}, path=art.querySelector('path'), text=art.querySelector('textPath');
      const glyphs=text.getBBox(), length=path.getTotalLength();
      return {text:text.textContent,fill:text.parentNode.getAttribute('fill'),drawing:path.getAttribute('d'),
        below:path.getPointAtLength(length*.76).y,above:path.getPointAtLength(length*.23).y,width:glyphs.width,height:glyphs.height};
    })()`);
    assert.equal(visible.text,art.text);
    assert.equal(visible.fill,'#7B248A');
    assert.match(visible.drawing,/\bC\b/u);
    assert.ok(visible.width>120 && visible.height>23 && Math.abs(visible.below-visible.above)>15,JSON.stringify(visible));
  }
  const projection=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets;
  await resize(1710,1050);
  await openOffice(nativeShapeFixture,grid);
  const [before,existing]=await projection();
  assert.equal(before.drawings.length,0);
  assert.equal(existing.drawings[0].tree.paragraphs[0].text,'Original archived station');
  await hit('open the native workbook editor','button.document-mode[aria-label="编辑"]');
  await ready('.worksheet-formula-editing','mount edit mode');
  await insert('插入形状','B4',{'名称':shape.name,'形状':shape.geometry,'填充颜色':shape.fill});
  await positioned(shape,'B4');
  await ready(selected(shape)+'.office-active-object','a new shape remains the active object');
  await until(()=>evaluate('document.activeElement==='+ui(selected(shape))),'keyboard focus moves into the new shape');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'x',code:'KeyX',windowsVirtualKeyCode:88});
  await ready(selected(shape)+' textarea.sheet-shape-edit','first character goes to shape text');
  assert.equal(await evaluate(ui(selected(shape)+' textarea.sheet-shape-edit')+'.value'),'x');
  await shot('L149-object-text');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(selected(shape)+' textarea.sheet-shape-edit')),'cancel returns to the object');
  passed('XLSX-L-149');
  await insert('插入文本框','E4',{'名称':box.name,'文本框内容':box.text});
  await positioned(box,'E4');
  await insert('插入艺术字','C10',{'名称':art.name,'艺术字正文':art.text,'变形':art.preset,'文字颜色':art.color});
  await paint();
  await shot('xlsx-106-native-shapes-editing');
  await saveDocument();
  assertShapeNativePackage(original,readFileSync(path));
  await reopenSavedOffice(nativeShapeFixture,grid);
  await paint();
  const [after,preserved]=await projection();
  assert.deepEqual(after.drawings.map(item=>item.name),[shape.name,box.name,art.name]);
  assert.deepEqual(preserved.drawings,existing.drawings);
  await shot('xlsx-106-native-shapes-reopened');
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,nativeShapeFixture));
  }
  const object = selected(shape);
  const getStatus = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const field = '.worksheet-formula > input:first-child';
  const outline = object+'[data-drawing-hover]';
  const active = object+'.office-active-object';
  const beforeHover = await getStatus();
  const ref = await evaluate(ui(field)+'.value');
  const move = (at,buttons=0,modifiers=0)=>call('Input.dispatchMouseEvent',{type:'mouseMoved',...at,button:buttons?'left':'none',buttons,modifiers});
  const down = at=>call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:1});
  const up = (at,modifiers=0)=>call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',buttons:0,clickCount:1,modifiers});
  await evaluate(`(() => {
    window.xlsxDrawingPointer=[];
    for(const type of ['pointermove','pointerover','pointerout']) window.addEventListener(type,event=>{
      window.xlsxDrawingPointer.push({type,point:[event.clientX,event.clientY],buttons:event.buttons,pointer:event.pointerType,
        target:event.target.closest?.('.worksheet-drawing')?.dataset.drawingName});
    },true);
  })()`);
  const point = await mousePoint(object);
  const inside = {x:point.x-14,y:point.y+4};
  assert.equal(await evaluate(`document.elementFromPoint(${inside.x},${inside.y}).closest('.worksheet-drawing')?.dataset.drawingName`),shape.name);
  await move(await mousePoint(field));
  try {
    await move(point);
    await ready(outline,'entering the drawing activates its hover outline');
    assert.equal(await evaluate(`getComputedStyle(${ui(object)}).outlineStyle`),'solid');
    await move(inside);
    await ready(outline,'moving to a different point inside the drawing keeps the outline');
  } catch(error) {
    const observed=await evaluate('window.xlsxDrawingPointer.slice(-20)');
    throw new Error(error.message+' · '+JSON.stringify({point,inside,observed}),{cause:error});
  }
  assert.equal(await evaluate(ui(field)+'.value'),ref);
  assert.equal((await getStatus()).revision,beforeHover.revision);
  await shot('xlsx-visual-ui-003-drawing-hover');
  await move(await mousePoint(field));
  await until(()=>evaluate('!'+ui(outline)),'leaving the drawing clears its hover outline');
  await hit('edit the reopened drawings','button.document-mode[aria-label="编辑"]');
  await positioned(shape,'B4');
  await pressEnter(field,'A2');
  await ready(cell('A2')+'.worksheet-active-cell','sheet selection is independent of the floating drawing');
  const geometry = ()=>evaluate(`(() => {
    const rect=${ui(object)}?.getBoundingClientRect(), cell=${ui(cell('B4'))}?.getBoundingClientRect();
    return rect && cell && [Math.round(rect.left-cell.left),Math.round(rect.top-cell.top),Math.round(rect.width),Math.round(rect.height)];
  })()`);
  const initial = await until(geometry,'the cell and object have both rendered in the selected viewport');
  const start = await mousePoint(object), dest = {x:start.x+32,y:start.y+24};
  const projected = [initial[0]+32,initial[1]+24,...initial.slice(2)];
  const expectGeometry = expected=>until(async()=>JSON.stringify(await geometry())===JSON.stringify(expected),'drawing geometry '+expected.join(','));
  const gesture = object+'[data-drawing-drag]';
  await move(start);
  await down(start);
  await ready(active,'pressing a drawing selects it instead of the cell beneath');
  assert.equal(await evaluate('Boolean('+ui(gesture)+')'),false);
  assert.equal(await evaluate(ui(field)+'.value'),'A2');
  await move(dest,1);
  await ready(gesture,'movement past the threshold displays drawing drag feedback');
  await expectGeometry(projected);
  await ready(outline,'the moving pointer keeps the original hover target');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await up(dest);
  await expectGeometry(initial);
  const beforeMove = await getStatus();
  await evaluate(`document.addEventListener('pointerdown',event=>{
    window.xlsxObjectPen={type:event.pointerType,name:event.target.closest('.worksheet-drawing')?.dataset.drawingName};
  },{capture:true,once:true})`);
  const pen=(type,point,buttons)=>call('Input.dispatchMouseEvent',{type,...point,pointerType:'pen',
    button:type==='mouseMoved'?'none':'left',buttons,clickCount:type==='mouseMoved'?0:1,force:buttons ? 0.6 : 0});
  await pen('mouseMoved',start,0);
  await pen('mousePressed',start,1);
  await pen('mouseMoved',dest,1);
  await ready(gesture,'the pen operates on the drawing tool');
  await expectGeometry(projected);
  assert.deepEqual(await evaluate('window.xlsxObjectPen'),{type:'pen',name:shape.name});
  assert.equal(await evaluate(ui(field)+'.value'),'A2');
  await shot('xlsx-visual-ui-034-pen-drawing');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await pen('mouseReleased',dest,0);
  await expectGeometry(initial);
  assert.equal((await getStatus()).revision,beforeMove.revision);
  console.log('XLSX-UI-034: pen selects and drags the drawing, Esc restores the original anchor and A2 without a revision.');
  await move(start);
  await down(start);
  await move(dest,1);
  await expectGeometry(projected);
  await up(dest);
  await until(async()=>(await getStatus()).cursor===beforeMove.cursor+1,'the physical drawing drag creates one revision');
  await expectGeometry(projected);
  const moved = await projection();
  assert.deepEqual(moved[0].drawings.slice(1),after.drawings.slice(1));
  await hit('undo moving the drawing','button[aria-label="撤销"]:not(:disabled)');
  await expectGeometry(initial);
  await hit('redo moving the drawing','button[aria-label="重做"]:not(:disabled)');
  await expectGeometry(projected);
  await saveDocument();
  await reopenSavedOffice(nativeShapeFixture,grid);
  await expectGeometry(projected);
  assert.deepEqual(await projection(),moved);
  await shot('xlsx-visual-095-moved-drawing-reopened');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-visual-095-moved-drawing-reopened.xlsx'));
  await hit('return to editing for snapped movement and rotation','button.document-mode[aria-label="编辑"]');
  await ready('.worksheet-formula-editing','the drawing editor has remounted');
  await pressEnter(field,'A2');
  await ready(cell('A2')+'.worksheet-active-cell','keep A2 independent of the drawing while adjusting its geometry');
  const snapFrom = await mousePoint(object);
  const snapTo = await evaluate(`(() => {
    const original=${ui(object)}.getBoundingClientRect(), target=${ui(cell('C5'))}.getBoundingClientRect();
    return {x:${snapFrom.x}+target.left-original.left+3,y:${snapFrom.y}+target.top-original.top+4};
  })()`);
  const shapeModel = async()=>(await projection())[0].drawings[0];
  const beforeSnap = await getStatus();
  await down(snapFrom);
  await move(snapTo,1,1);
  await ready(gesture+'[data-drawing-drag="move"]','Alt drag snaps the object while showing an origin outline');
  await ready('.worksheet-drawing-origin','the starting geometry is still marked during the drag');
  await ready('.worksheet-drawing-readout','actual position and cell offsets appear beside the pointer');
  assert.equal(await evaluate('getComputedStyle('+ui('.worksheet-drawing-readout')+').pointerEvents'),'none');
  await evaluate('window.xlsxBeforeSnap='+ui(object)+'; true');
  await up(snapTo,1);
  await until(async()=>(await getStatus()).cursor===beforeSnap.cursor+1,'snap commits once');
  await until(()=>evaluate('!window.xlsxBeforeSnap?.isConnected && Boolean('+ui(active)+')'),
    'the snapped drawing replaces its pending drag preview');
  const snapped = await shapeModel();
  assert.equal(snapped.anchor.from.column,3);
  assert.equal(snapped.anchor.from.columnOffset,0);
  assert.notDeepEqual(snapped.anchor,moved[0].drawings[0].anchor);
  const rotate = active+' .worksheet-drawing-rotate';
  let rotationTarget;
  async function startRotation() {
    await ready(rotate,'the current object has the eight resize points and its rotation control');
    const at = await mousePoint(rotate);
    const center = await evaluate(`(() => {const b=${ui(object)}.getBoundingClientRect(); return {x:b.x+b.width/2,y:b.y+b.height/2};})()`);
    const angle = Math.atan2(at.y-center.y,at.x-center.x)+Math.PI/3;
    const radius = Math.hypot(at.x-center.x,at.y-center.y);
    rotationTarget={x:center.x+Math.cos(angle)*radius,y:center.y+Math.sin(angle)*radius};
    await move(at);
    await down(at);
    await move(rotationTarget,1,8);
    await until(()=>evaluate(ui('.worksheet-drawing-readout')+'?.value === "60°"'),'the rotation handle shows the live 60-degree angle');
  }
  const rotateBefore = await getStatus();
  await startRotation();
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await up(rotationTarget,8);
  assert.equal((await getStatus()).revision,rotateBefore.revision);
  assert.deepEqual(await shapeModel(),snapped);
  await startRotation();
  await up(rotationTarget,8);
  await until(async()=>(await shapeModel()).rotation===60,'the angle is now part of the native DrawingML');
  const rotated = await shapeModel();
  assert.equal((await getStatus()).cursor,rotateBefore.cursor+1);
  assert.deepEqual(rotated.anchor,snapped.anchor);
  assert.equal(rotated.tree.fill,snapped.tree.fill);
  await hit('undo native rotation','button[aria-label="撤销"]:not(:disabled)');
  await until(async()=>(await shapeModel()).rotation===snapped.rotation,'undo restores the original angle');
  await hit('redo native rotation','button[aria-label="重做"]:not(:disabled)');
  await until(async()=>(await shapeModel()).rotation===60,'redo restores the exact changed angle');
  assert.equal(await evaluate(ui(field)+'?.value'),'A2');
  await saveDocument();
  const packageParts = unzipSync(readFileSync(path));
  assert.match(strFromU8(packageParts['xl/drawings/drawing1.xml']),/<a:xfrm rot="3600000"/u);
  await reopenSavedOffice(nativeShapeFixture,grid);
  await ready(object,'the rotated object reopens');
  await until(()=>evaluate(ui(object)+'?.style.transform.includes("60deg")'),'native rotation is painted after reload');
  assert.deepEqual(await shapeModel(),rotated);
  assert.deepEqual((await projection())[0].drawings.slice(1),moved[0].drawings.slice(1));
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-visual-095-snapped-and-rotated-reopened.xlsx'));
  console.log('XLSX-UI-003 XLSX-095: physical hover, drawing snap, rotation and cancel, local source selection, undo/redo and native reopened anchors checked.');
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E242','XLSX-E243','XLSX-E244');
}
