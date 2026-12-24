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
import { copyFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';

const review = 'pdf-18-annotation-review-and-measurement.pdf';
const fields = 'pdf-03-multipage-acroform.pdf';
export const pdfInkAndFieldFixtures = [review];
const penCopy='pdf-18-pen-pressure-witness.pdf';
export const pdfPenPressureFixtures=[[review,penCopy]];

export async function checkPdfTouchDesktop({activeDocument,call,evaluate,hit,host,openOffice,resize,shot,ui,until}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const title=stage+' .pdf-text span';
  const press=(type,...points)=>call('Input.dispatchTouchEvent',{type,touchPoints:points.map((point,index)=>({id:index+1,...point,radiusX:5,radiusY:5}))});
  const end=()=>press('touchEnd');
  const zoom=()=>evaluate('parseFloat('+ui('.pdf-zoom-status')+'?.textContent)');
  await resize(1480,960);
  await openOffice(penCopy,stage+' canvas.pdf-page');
  await hit('fit the document before the touch gestures','button[aria-label="适应整页"]');
  await call('Emulation.setTouchEmulationEnabled',{enabled:true,maxTouchPoints:5});
  const points=await until(()=>evaluate(`(()=>{
    for(const span of document.querySelectorAll(${JSON.stringify(title)})){
      if(!span.firstChild || !/^[A-Za-z]{3,} .{4,}/u.test(span.textContent)) continue;
      const at=index=>{const range=document.createRange();range.setStart(span.firstChild,index);range.setEnd(span.firstChild,index+1);
        const b=range.getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2}};
      const a=at(1),b=at(span.textContent.length-2);
      if(span.contains(document.elementFromPoint(a.x,a.y)))return [a,b];
    }
  })()`),'find visible native text for touch selection');
  await press('touchStart',points[0]);
  const handles='.pdf-touch-handle';
  await until(()=>evaluate('document.querySelectorAll("'+handles+'").length===2'),'show both touch selection handles on long press');
  await end();
  const before=await evaluate('getSelection().toString()');
  assert.ok(before.length>=3);
  const handle=side=>evaluate(`(()=>{const b=${ui(handles+'[data-edge='+side+']')}.getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2}})()`);
  const inspect=()=>evaluate(`(()=>{const s=getSelection();return {text:s.toString(),anchor:s.anchorOffset,focus:s.focusOffset,
    handles:document.querySelectorAll('.pdf-touch-handle').length}})()`);
  const initial=await inspect();
  await press('touchStart',await handle('start'));
  await press('touchMove',points[1]);
  await until(async()=>{const s=await inspect();return s.handles===2 && s.anchor===initial.focus && s.focus>s.anchor && s.text.length>0},
    'carry the start handle past the far endpoint without losing the selection');
  await shot('pdf-touch-start-crosses-end');
  await press('touchMove',points[0]);
  await end();
  await until(async()=>{const s=await inspect();return s.handles===2 && s.anchor===initial.focus && s.focus<s.anchor && s.text.length>0},
    'move the same finger back across the fixed endpoint');
  await press('touchStart',await handle('end'));await press('touchMove',points[1]);await end();
  await until(()=>evaluate('getSelection().toString().length>'+before.length),'extend text selection using a touch handle');
  await shot('pdf-touch-selection-handles');
  const {x,y}=await evaluate(`(()=>{const b=${ui(stage)}.getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2}})()`);
  const level=await zoom();
  await press('touchStart',{x:x-55,y},{x:x+55,y});
  await press('touchMove',{x:x-115,y},{x:x+115,y});
  await end();
  await until(async()=>await zoom()>level*1.5,'pinch to zoom the page around the finger midpoint');
  const top=()=>evaluate(ui('.pdf-document')+'.scrollTop');
  const previous=await top();
  await press('touchStart',{x,y});await press('touchMove',{x,y:y-80});await end();
  await until(async()=>await top()>previous+45,'pan with one finger');
  await shot('pdf-touch-pinch-and-pan');
  await call('Emulation.setTouchEmulationEnabled',{enabled:false});
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
}

export async function checkPdfPenPressureDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const paper=stage+' canvas.pdf-page';
  const toolbar='.document-ribbon';
  const brush=toolbar+' button[aria-label="墨迹批注"]:enabled';
  const status=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const ink=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].annotations
    .filter(item=>item.subtype==='Ink');
  const point=(x,y)=>until(()=>evaluate(`(() => {const node=${ui(stage)},b=node?.getBoundingClientRect();if(!b?.width)return;
    const x=b.left+b.width*${x/612},y=b.top+b.height*(1-${y/792});
    if(node.contains(document.elementFromPoint(x,y))) return {x,y};})()`),'reach a native ink point with the test pen');
  const pen=(type,point,force)=>call('Input.dispatchMouseEvent',{type,...point,force,pointerType:'pen',button:'left',
    buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
  await resize(1530,1010);
  await openOffice(penCopy,paper);
  await hit('fit the real PDF for simulated pen input','button[aria-label="适应整页"]');
  await hit('edit the isolated pen witness file','button.document-mode[aria-label="编辑"]');
  await hit('show annotation drawing tools',toolbar+' [role=tab][aria-label="批注"]');
  const original=await ink();
  const [a,b,c,d]=await Promise.all([[150,160],[185,180],[222,176],[260,190]].map(([x,y])=>point(x,y)));
  await evaluate(`document.addEventListener('pointerdown',event=>{window.pdfWitnessPen=event.pointerId},true)`);
  await hit('arm the native Ink tool',brush);
  await until(()=>evaluate('Boolean('+ui('[data-pdf-drawing="ink"]')+')'),'open the pen editing scope');
  await pen('mousePressed',a,.12);await pen('mouseMoved',b,.22);
  await until(()=>evaluate('Boolean('+ui('.pdf-annotation-sketch[data-mode=ink] .pdf-pressure-trace[d^=M]')+')'),'paint the low-pressure draft stroke');
  await evaluate(`(() => {const page=${ui(stage)},id=window.pdfWitnessPen;page.releasePointerCapture(id);
    page.dispatchEvent(new PointerEvent('lostpointercapture',{bubbles:true,pointerType:'pen',pointerId:id}));})()`);
  await until(()=>evaluate('!'+ui('.pdf-annotation-sketch,.pdf-ink-brush-cursor')),'discard the partial stroke when the pen capture is lost');
  await pen('mouseReleased',b,0);
  assert.equal(await status(),0);
  await hit('restart the native Ink tool after the capture loss',brush);
  await until(()=>evaluate('Boolean('+ui('[data-pdf-drawing="ink"]')+')'),'open a fresh native pen transaction');
  await pen('mousePressed',a,.12);
  await pen('mouseMoved',b,.22);
  await evaluate(`(()=>{
    const area=${ui(stage)};
    for (const type of ['pointerdown','pointermove','pointercancel']) area.dispatchEvent(new PointerEvent(type,{
      bubbles:true,pointerType:'touch',pointerId:310,width:65,height:57,buttons:1,clientX:${c.x},clientY:${c.y+60}
    }));
  })()`);
  assert.equal(await status(),0);
  await pen('mouseMoved',c,.9);
  await pen('mouseMoved',d,.95);
  await until(()=>evaluate(`new Set(Array.from(document.querySelectorAll('.pdf-pressure-trace[d^=M]'),path=>path.style.strokeWidth)).size>=3`),
    'reflect multiple applied pressure levels in the visible ink preview');
  await shot('pdf-pen-pressure-levels-visible-during-capture');
  await pen('mouseReleased',d,0);
  const stroke=await until(async()=>{const strokes=await ink();return strokes.length===original.length+1 && strokes.at(-1)},
    'commit one standard native Ink annotation with the calibrated appearance');
  assert.equal(await status(),1);
  assert.ok(stroke.inkList[0].length>=8);
  assert.ok(stroke.inkList[0].filter((_,index)=>index%2).every(y=>y>=150),'palm touches did not write ink');
  const square=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].annotations
    .find(item=>item.subtype==='Square' && item.contents==='Handoff outline');
  const box=await square();
  const mouse=(type,p)=>call('Input.dispatchMouseEvent',{type,...p,pointerType:'mouse',button:'left',
    buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
  const [x0,y0,x1,y1]=box.rect;
  const select=await point(x0+1,(y0+y1)/2);
  await mouse('mousePressed',select);await mouse('mouseReleased',select);
  await until(()=>evaluate(`${ui('.pdf-selected-annotation')}?.dataset.annotationId===${JSON.stringify(box.id)}`),
    'release the pen capture and let a mouse select another annotation');
  const from=await point((x0+x1)/2,(y0+y1)/2);
  const to={x:from.x+18,y:from.y+12};
  await mouse('mousePressed',from);await mouse('mouseMoved',to);
  await until(()=>evaluate('Boolean('+ui('.pdf-annotation-transform[data-pdf-image-dragging]')+')'),'preview a mouse drag after pen release');
  await mouse('mouseReleased',to);
  await until(async()=>await status()===2 && (await square()).rect[0]>x0+5,'commit exactly one drag after lifting the pen');
  assert.equal((await ink()).length,original.length+1);
  const moved=(await square()).rect;
  await shot('pdf-pen-to-mouse-handoff');
  for (const [label,count,rect] of [['撤销',1,box.rect],['重做',2,moved],['撤销',1,box.rect]]) {
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await until(async()=>await status()===count,'restore the mouse transaction on '+label);
    assert.deepEqual((await square()).rect,rect);
  }
  for (const [label,count] of [['撤销',0],['重做',1]]) {
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await until(async()=> (await ink()).length===original.length+count,'restore the pen stroke on '+label);
  }
  await saveDocument();
  await reopenSavedOffice(penCopy,paper);
  assert.deepEqual((await ink()).find(item=>item.id===stroke.id).inkList,stroke.inkList);
  if (savedChecklistSamples) copyFileSync(join(project,penCopy),join(savedChecklistSamples,'pdf-18-pen-pressure-reopened.pdf'));
  await shot('pdf-pen-pressure-visible-after-native-reopen');
}
const canvas = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
const toolbar = '.document-ribbon:not([hidden])';
const control = label=>`button[aria-label=${JSON.stringify(label)}]`;
const tab = label=>`${toolbar} [role=tab][aria-label=${JSON.stringify(label)}]`;
const firstInk = [[118,481],[131,500],[142,485],[157,503]];
const secondInk = [[218,477],[231,497],[247,482],[263,500]];

export async function checkPdfInkAndFieldsDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm } = context;
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const projectPath=filename=>join(project,filename);
  const edit=()=>hit('enter the native editor',control('编辑')+'.document-mode');
  const command=title=>hit(title,toolbar+' '+control(title)+':not(:disabled)');
  const paperPlan=()=>until(()=>evaluate(`(() => {
    const rect=${ui(canvas)}?.getBoundingClientRect();
    return rect?.width && {x:rect.left,y:rect.top,width:rect.width,height:rect.height};
  })()`),'paint the current physical page for the gesture');
  const points = async coords=>{
    let r=await paperPlan();
    if (context.visualWidth===416){
      const xx=coords.map(([x])=>r.x+x/612*r.width);
      const yy=coords.map(([,y])=>r.y+(792-y)/792*r.height);
      await evaluate(`(()=>{
        const viewport=${ui('.pdf-document')},b=viewport.getBoundingClientRect();
        const x=${JSON.stringify(xx)},y=${JSON.stringify(yy)};
        if(Math.min(...x)<b.left+10||Math.max(...x)>b.right-10)
          viewport.scrollLeft+=(Math.max(...x)+Math.min(...x)-b.left-b.right)/2;
        if(Math.min(...y)<b.top+10||Math.max(...y)>b.bottom-10)
          viewport.scrollTop+=(Math.max(...y)+Math.min(...y)-b.top-b.bottom)/2;
      })()`);
      r=await paperPlan();
    }
    return coords.map(([x,y])=>({x:r.x+x/612*r.width,y:r.y+(792-y)/792*r.height}));
  };
  const drag = async locations=>{
    const positions=await points(locations);
    for(const [index,point] of positions.entries()) {
      const type=index===0?'mousePressed':index===positions.length-1?'mouseReleased':'mouseMoved';
      await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
    }
  };
  const press = async (x,y)=>{
    const [point]=await points([[x,y]]);
    assert.ok(await evaluate(`document.elementFromPoint(${point.x},${point.y})?.closest('.pdf-stage[data-page="1"]')!=null`),'actual-size paper can receive the pointer');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',buttons:0,clickCount:1});
  };
  const annotations=async()=> (await read()).annotationIndex;
  const expectNew = async (type,count)=> until(async()=>{
    const latest=(await annotations()).filter(item=>item.subtype===type);
    return latest.length===count && latest.at(-1);
  },`keep ${count} ${type} items in the native annotation list`);
  const drawInk=async coords=>{
    const mode='[data-pdf-drawing="ink"]';
    await until(()=>evaluate(`(() => {
      if (${ui(mode)}) return true;
      if (${ui(canvas)}?.width) ${ui(toolbar+' '+control('墨迹批注')+':not(:disabled)')}?.click();
      return false;
    })()`),'switch to physical pen input after a fresh page paint');
    const [start]=await points(coords);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...start});
    await until(()=>evaluate(`Boolean(${ui('.pdf-ink-brush-cursor')}) && getComputedStyle(${ui('.pdf-ink-brush-cursor')}).pointerEvents==='none'`),
      'show the round pen-width cursor at the actual paper pointer');
    await drag(coords);
    await until(()=>evaluate('!'+ui('.pdf-ink-brush-cursor,.pdf-annotation-sketch')),'clear the pen cursor and temporary stroke on release');
  };
  const selectAnno=async (id,x,y)=>{
    const {astRevision}=await read();
    await until(()=>evaluate(`${ui('.pdf-stage[data-page="1"] .pdf-surface')}?.dataset.pdfRevision===${JSON.stringify(String(astRevision.revision))}`),
      'paint the current native annotations before selecting');
    await until(async()=>{
      await press(x,y);
      return evaluate(`${ui('.pdf-selected-annotation')}?.dataset.annotationId===${JSON.stringify(id)}`);
    },'hit the expected item on the actual-size page');
  };
  const widgetPixels = rect=>evaluate(`(() => {
    const paper=${ui(canvas)};
    const [a,b,c,d]=${JSON.stringify(rect)};
    const width=paper.width/612,height=paper.height/792;
    const pixels=paper.getContext('2d').getImageData(Math.round((a+4)*width),Math.round((792-d+4)*height),
      Math.max(1,Math.round((c-a-8)*width)),Math.max(1,Math.round((d-b-8)*height))).data;
    let count=0;
    for (let index=0;index<pixels.length;index+=4) if (pixels[index]<100 && pixels[index+3]>100) count++;
    return count;
  })()`);

  await resize(1570,1010);
  await openOffice(review,canvas);
  await hit('show the actual page size',control('原始大小'));
  await edit();
  await hit('open the comments ribbon',tab('批注'));
  const base=(await annotations()).filter(item=>item.subtype==='Ink').length;
  await drawInk(firstInk);
  const retained=await expectNew('Ink',base+1);
  assert.ok(retained.inkList[0].length>=8);
  await drawInk(secondInk);
  const removed=await expectNew('Ink',base+2);
  assert.ok(removed.inkList[0].length>=8 && retained.id!==removed.id);
  const square=(await annotations()).find(item=>item.pageNumber===1 && item.subtype==='Square' && item.contents==='Handoff outline');
  assert.ok(square);
  const [x0,y0,,y1]=square.rect;
  await selectAnno(square.id,x0+1,(y0+y1)/2);
  await until(()=>evaluate(`${ui('.pdf-selection-status')}?.textContent==='批注'`),'the native editor reports the selected annotation');
  await shot('checklist-pdf-actual-size-selected-shape');
  await saveDocument();
  await reopenSavedOffice(review,canvas);
  assert.ok((await annotations()).some(item=>item.id===removed.id));
  await hit('activate native actual-size coordinates again',control('原始大小'));
  await edit();
  await hit('return to the drawing group',tab('批注'));
  await press(220,498);
  assert.notEqual(await evaluate(ui('.pdf-selected-annotation')+'?.dataset.annotationId'),removed.id,'the ink rectangle does not own unused corners');
  const [, , x, y]=removed.inkList[0];
  await selectAnno(removed.id,x,y);
  await shot('checklist-pdf-selected-ink-before-erase');
  const cursor=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const previous=await cursor();
  async function mode(label) {
    await command('墨迹橡皮擦');
    await hit('choose '+label,'[role=menuitem][aria-label='+JSON.stringify(label)+']');
    await until(()=>evaluate('Boolean('+ui('.pdf-document[data-pdf-drawing^="ink-erase"]')+')'),'arm the requested ink eraser mode');
  }
  const [ux,uy,vx,vy]=removed.inkList[0].slice(2,6);
  const middle=[(ux+vx)/2,(uy+vy)/2];
  await mode('局部擦除墨迹');
  const [at]=await points([middle]);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
  await until(()=>evaluate('Boolean('+ui('.pdf-ink-eraser-cursor[data-pdf-ink-hit]')+')'),'show hit feedback only on the real ink path');
  await shot('pdf-eraser-circle-and-native-stroke-preview');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:1});
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',clickCount:1});
  await until(()=>evaluate('!'+ui('.pdf-ink-eraser-cursor,.pdf-ink-eraser-preview')),'cancel the path eraser without a partial stroke');
  assert.equal(await cursor(),previous);
  assert.deepEqual((await annotations()).find(item=>item.id===removed.id).inkList,removed.inkList);
  await mode('局部擦除墨迹');
  await drag([middle,[middle[0]+2,middle[1]],[middle[0]+4,middle[1]]]);
  const clipped=await until(async()=> (await annotations()).find(item=>item.id===removed.id && item.inkList?.length===2),
    'erase the swept middle area, splitting the original annotation into two remaining native paths');
  assert.equal(await cursor(),previous+1);
  assert.deepEqual(clipped.inkList[0].slice(0,2),removed.inkList[0].slice(0,2));
  assert.deepEqual(clipped.inkList.at(-1).slice(-2),removed.inkList[0].slice(-2));
  await hit('undo partial erasing','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await annotations()).find(item=>item.id===removed.id)?.inkList.length===1,'restore the complete native stroke');
  await hit('redo partial erasing','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> (await annotations()).find(item=>item.id===removed.id)?.inkList.length===2,'restore the two clipped native paths');
  await mode('擦除整条墨迹');
  const [rx,ry]=clipped.inkList[0];
  await drag([[rx-6,ry],[rx,ry],[rx+4,ry]]);
  await until(async()=>!(await annotations()).some(item=>item.id===removed.id),'remove only the selected stroke from the PDF');
  await hit('undo removal of the actual ink path','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await annotations()).some(item=>item.id===removed.id),'restore exactly the erased annotation');
  await hit('redo removal of the actual ink path','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> !(await annotations()).some(item=>item.id===removed.id),'erase the same ink path again');
  await saveDocument();
  await reopenSavedOffice(review,canvas);
  const reopened=await annotations();
  assert.ok(reopened.some(item=>item.id===retained.id && item.inkList[0].length>=8));
  assert.ok(!reopened.some(item=>item.id===removed.id));
  assert.ok(reopened.some(item=>item.id===square.id));

  await toggleMax(false);
  await openOffice(fields,canvas);
  const shift = async()=>(await read()).formFields.find(item=>item.name==='shift');
  const source=await shift();
  assert.equal(source.value,'AM');
  const [am,pm]=source.widgets;
  const paint=()=>Promise.all([widgetPixels(am.rect),widgetPixels(pm.rect)]);
  const before=await until(async()=>{
    const color=await paint();
    return color[0]>color[1] && color;
  },'AM selection is painted in its native AcroForm widget');
  await edit();
  await hit('open the native form controls',tab('填写并签名'));
  await command('填写字段');
  await until(()=>evaluate(`${ui('.office-properties select[aria-label="shift"]')}?.value==='AM'`),'show the current AcroForm value in the inspector');
  await valueOf('.office-properties select[aria-label="shift"]','PM');
  await until(async()=>(await shift()).value==='PM','the user control writes the native field value');
  await saveDocument();
  await reopenSavedOffice(fields,canvas);
  assert.equal((await shift()).value,'PM');
  await until(async()=>{
    const [left,right]=await paint();
    return left<before[0] && right>before[1];
  },'the changed field value paints the alternate native widget after reopening');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    for (const filename of [review,fields]) copyFileSync(projectPath(filename),join(savedChecklistSamples,filename));
  }
  await shot('checklist-pdf-acroform-current-value-reopened');
  passed('PDF-R057','PDF-R073','PDF-E041','PDF-E097','PDF-E098');
}
