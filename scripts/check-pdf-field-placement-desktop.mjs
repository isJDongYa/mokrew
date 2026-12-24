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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf-ui-overlap-routing-20261210.pdf';
export const pdfFieldPlacementFixtures=[fixture];

export async function checkPdfFieldPlacementDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const place='.document-ribbon button[aria-label="在页上创建字段"]';
  const popover='.form-popover';
  const name=popover+' input[aria-label="字段名"]';
  const submit=popover+' button[type=submit]';
  const draft=stage+' .pdf-widget-placement';
  const original=readFileSync(join(project,fixture));
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const fields=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.formFields;
  const find=async name=>(await fields()).find(field=>field.name===name);
  const key=async (key,code,windowsVirtualKeyCode)=>{
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code,windowsVirtualKeyCode});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code,windowsVirtualKeyCode});
  };
  async function create(label,box,snap=false) {
    await hit('launch in-page design for '+label,place);
    await hit('arm field type '+label,'[role=menuitem][aria-label='+JSON.stringify(label)+']');
    await until(()=>evaluate('Boolean('+ui('.pdf-document[data-pdf-drawing="widget-area"]')+')'),'start drawing the field on the paper');
    const points=await until(()=>evaluate(`(() => {
      const p=${ui(stage)};
      if(!p?.querySelector('canvas')) return;
      const b=p.getBoundingClientRect();
      const [l,d,r,t]=${JSON.stringify(box)};
      const screen=(x,y)=>({x:b.left+b.width*x/510,y:b.top+b.height*(1-y/380)});
      const a=screen(l,t),z=screen(r,d);
      if ([a,z].every(({x,y})=>p.contains(document.elementFromPoint(x,y)))) return [a,z];
    })()`),'reach both native field corners on the real page');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...points[0],button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...points[1],button:'left',buttons:1});
    await until(()=>evaluate('Boolean('+ui(stage+' .pdf-annotation-sketch[data-area=true]')+')'),'draw the field bounds before committing');
    if (snap) {
      const hint=ui(stage+' .pdf-sketch-hint');
      assert.match(await evaluate(hint+'.textContent'),/Shift/);
      await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Shift',code:'ShiftLeft',windowsVirtualKeyCode:16,modifiers:8});
      await until(()=>evaluate(`Boolean(${ui(stage+' [data-pdf-placement-snapped]')}) && ${hint}?.textContent.includes('144 × 24 pt')`),
        'show the exact snapped geometry live before releasing the widget');
      assert.equal((await status()).cursor,0);
      await shot('pdf-field-live-six-point-grid');
    }
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...points[1],button:'left',clickCount:1,modifiers:snap?8:0});
    if (snap) await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Shift',code:'ShiftLeft',windowsVirtualKeyCode:16});
    await until(()=>evaluate(`Boolean(${ui(name)} && ${ui(draft)})`),'retain a placement preview next to the editable definition');
  }
  async function saveField(fieldName,box) {
    await valueOf(name,fieldName);
    await hit('create '+fieldName,submit);
    const field=await until(()=>find(fieldName),'create the native field '+fieldName);
    await waitForForm();
    await until(()=>evaluate('!'+ui(draft)),'clean the temporary placement frame on commit');
    assert.ok(field.widgets[0].rect.every((value,index)=>Math.abs(value-box[index])<.25),JSON.stringify(field.widgets[0].rect));
    return field;
  }

  await resize(1540,990);
  await openOffice(fixture,canvas);
  await hit('fit the full PDF page','button[aria-label="适应整页"]');
  await hit('edit the test copy','button.document-mode[aria-label="编辑"]');
  await hit('open the form design tools','.document-ribbon [role=tab][aria-label="填写并签名"]');
  const textBox=[70,158,216,184];
  await create('文本域',textBox,true);
  await key('Escape','Escape',27);
  await waitForForm();
  await until(()=>evaluate('!'+ui(draft)+' && !'+ui(name)),'cancel retains only original native fields');
  if(await evaluate('Boolean('+ui('.office-group-popup')+')')){
    await key('Escape','Escape',27);
    await until(()=>evaluate('!'+ui('.office-group-popup')),'dismiss the source group before another placement');
  }
  assert.equal((await status()).cursor,0);
  await hit('return to the form design tools after cancelling','.document-ribbon [role=tab][aria-label="填写并签名"]');
  await create('文本域',textBox,true);
  await valueOf(name,'overlap');
  await hit('test the duplicate-name validation',submit);
  await until(()=>evaluate(`${ui(submit)} && !${ui(submit)}.disabled`),'allow the same draft to be corrected after rejection');
  assert.equal((await status()).cursor,0);
  assert.equal(await evaluate(ui(name)+'.value'),'overlap');
  await shot('pdf-field-name-validation');
  const text=await saveField('newText',[70,160,214,184]);
  assert.equal(text.type,'Tx');
  const checkbox=await saveAfterPlacement('复选框','agreed',[70,105,94,129]);
  assert.equal(checkbox.value,'Off');
  const choiceBox=[255,158,412,184];
  await create('下拉选择域',choiceBox);
  await valueOf(popover+' textarea[aria-label="选项（每行一个）"]','Alpha\nBeta');
  await saveField('newList',choiceBox);
  const radio=await saveAfterPlacement('单选按钮组','newRadio',[260,120,284,144]);
  assert.equal(radio.widgets.length,2);
  assert.equal(radio.value,'Off');
  assert.ok(radio.widgets[1].rect[1] < radio.widgets[0].rect[1]);
  await hit('undo the radio group creation','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>!(await find('newRadio')),'undo both radio widgets together');
  await hit('redo the radio group creation','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(()=>find('newRadio'),'redo both widgets on the original page');
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-in-page-fields-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  assert.deepEqual((await fields()).map(field=>field.name).sort(),['agreed','newList','newRadio','newText','next','overlap'].sort());
  await shot('pdf-field-placement-reopened');
  console.log('Verified field placement, cancellation, correction of a duplicate name, shared radio group geometry, history and saved native fields.');

  async function saveAfterPlacement(label,fieldName,box) { await create(label,box); return saveField(fieldName,box) }
}

export async function checkPdfNumericPropertiesDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,toggleMax,visualWidth}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const ribbon=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']:enabled';
  const panel='.pdf-object-properties';
  const width=panel+' input[aria-label="字段宽度（页面单位）"]';
  const left=panel+' input[aria-label="字段左位置（页面单位）"]';
  const grow=panel+' button[aria-label="字段宽度（页面单位） · 增加"]';
  const cursor=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const source=join(project,fixture),original=readFileSync(source);
  const field=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.formFields
    .find(item=>item.name==='overlap');
  const rect=async()=> (await field()).widgets[0].rect;
  const amount=selector=>evaluate(ui(selector)+'.valueAsNumber');
  const key=async(name,code,windowsVirtualKeyCode,modifiers=0)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:name,code,windowsVirtualKeyCode,modifiers});
  };
  const pointer=(type,point)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  const center=selector=>until(()=>evaluate(`(() => {
    const e=${ui(selector)}, b=e?.getBoundingClientRect(); if(!b?.width)return;
    const x=b.left+b.width/2,y=b.top+b.height/2;return e.contains(document.elementFromPoint(x,y)) && {x,y};
  })()`),'reach '+selector);
  async function assertWidth(start,expected,count,label) {
    await until(async()=>{
      const geometry=await rect();
      return (await cursor())===count && Math.abs(geometry[2]-geometry[0]-expected)<.015 && geometry[0]===start[0];
    },label).catch(async error=>{
      throw new Error(error.message+' '+JSON.stringify({at:await rect(),expected,count,cursor:await cursor(),
        ui:await evaluate(`({active:document.activeElement?.outerHTML.slice(0,240), value:${ui(width)}?.value,
          reason:${ui(panel+' .pdf-number-feedback:not(:empty)')}?.textContent})`)}),{cause:error});
    });
  }
  await resize(1600,1040);
  await openOffice(fixture,canvas);
  await hit('fit the entire actual form page','button[aria-label="适应整页"]');
  await hit('edit the live local test PDF','button.document-mode[aria-label="编辑"]');
  await hit('show home controls','.document-ribbon [role=tab][aria-label="开始"]');
  await hit('display the scoped PDF property inspector',ribbon('属性窗格'));
  await hit('enable the fitted PDF viewport before changing pane width','.office-page-tools button[aria-label="适应宽度"]');
  await hit('show the form tools','.document-ribbon [role=tab][aria-label="填写并签名"]');
  await hit('enable the widget canvas designer',ribbon('设计字段'));
  const point=await until(()=>evaluate(`(() => {
    const p=${ui(stage)}, b=p?.getBoundingClientRect();if(!p?.querySelector('canvas'))return;
    const x=b.left+b.width*94/510,y=b.top+b.height*(1-235/380);
    return p.contains(document.elementFromPoint(x,y)) && {x,y};
  })()`),'reach the original overlapping widget on the actual page');
  await pointer('mousePressed',point);
  await pointer('mouseReleased',point);
  await until(()=>evaluate('Boolean('+ui(width)+')'),'display the editable native widget dimensions');
  for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{type,...point,button:'right',
    clickCount:1,buttons:type==='mousePressed'?2:0});
  const widgetOptions='.menu [role=menuitem][aria-label="字段属性"]';
  await until(()=>evaluate(`Boolean(${ui(widgetOptions)}) && !${ui('.menu [role=menuitem][aria-label="替换图片"]')}`),
    'show only the field context actions at the real overlapping canvas point');
  await shot('pdf-context-designer-menu-routes-to-native-field');
  await hit('show the same selected field properties from its context menu',widgetOptions);
  await hit('return from field settings','dialog.pdf-field-editor[open] button[aria-label="关闭"]');
  const originalField=await field(),start=originalField.widgets[0].rect,initial=start[2]-start[0];
  assert.equal(await amount(left),start[0]);
  assert.equal(await amount(width),initial);
  const navGrip='.pdf-navigation-grip:not([hidden])';
  const projection=()=>evaluate(`(() => {
    const page=${ui(stage)}?.getBoundingClientRect(),view=${ui('.document-body.pdf-document')};
    const selected=${ui('.pdf-selected-annotation[data-pdf-widget]')};
    const frame=selected?.getBoundingClientRect();
    if (!page?.width || !frame) return;
    const box=view.getBoundingClientRect();
    return {width:page.width,available:view.clientWidth,id:selected.dataset.annotationId,
      page:${ui('.pdf-page-status')}?.textContent,top:Math.max(0,box.top-page.top)/page.height,gutter:Math.max(0,page.top-box.top),
      anchor:[(frame.left-page.left)/page.width,(frame.top-page.top)/page.height]};
  })()`);
  const oldProjection=await until(projection,'capture the selected field anchor in fit-width mode');
  const nav=await center(navGrip),newNav={x:nav.x+53,y:nav.y};
  await pointer('mousePressed',nav);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...newNav,button:'left',buttons:1});
  const compressed=await until(async()=>{const next=await projection();return next?.width<oldProjection.width-34 && next},
    'recompute fit width and the selected field projection before letting go of the navigation divider');
  await pointer('mouseReleased',newNav);
  // A fully visible, short sheet has no scrolled page fraction. Its top
  // gap is a fixed CSS distance, independent of the changing page height.
  assert.ok(Math.abs(compressed.gutter-oldProjection.gutter)<.03);
  assert.equal(compressed.id,oldProjection.id);
  assert.equal(compressed.page,oldProjection.page);
  assert.ok(Math.abs(compressed.top-oldProjection.top)<.02 && Math.abs(compressed.available-compressed.width-24)<2);
  assert.ok(compressed.anchor.every((value,index)=>Math.abs(value-oldProjection.anchor[index])<.004));
  assert.equal(await evaluate('document.activeElement==='+ui(navGrip)),true);
  await shot('pdf-fit-width-navigation-divider-and-unchanged-widget-anchor');
  await evaluate(ui(width)+'.scrollIntoView({block:"center",inline:"nearest"})');
  await mouseClick(width);
  const separator='.office-pane-grip[aria-label="调整属性窗格宽度"]:not([hidden])';
  const paneWidth=()=>evaluate(ui('.office-properties:not([hidden])')+'?.getBoundingClientRect().width');
  if(visualWidth===416){
    assert.equal(await evaluate(ui(separator)+'.offsetWidth'),0,'the property grip is hidden at 416 DIP');
    await toggleMax(true);
    await until(()=>evaluate(ui(separator)+'?.offsetWidth>0'),'restore the horizontal grip in the expanded editor');
    await mouseClick(width);
  }
  const previousWidth=await paneWidth(), split=await center(separator);
  const selectedBefore=await evaluate(ui('.pdf-selected-annotation[data-pdf-widget]')+'?.dataset.annotationId');
  await pointer('mousePressed',split);
  const wider={x:split.x-50,y:split.y};
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...wider,button:'left',buttons:1});
  await pointer('mouseReleased',wider);
  await until(async()=> (await paneWidth())>previousWidth+35,'resize the real PDF property panel beside the selected widget');
  assert.equal(await evaluate('document.activeElement==='+ui(width)),true);
  assert.equal(await evaluate(ui('.pdf-selected-annotation[data-pdf-widget]')+'?.dataset.annotationId'),selectedBefore);
  await shot('pdf-property-pane-drag-preserves-focused-field-and-canvas-target');
  if(visualWidth===416) {
    await toggleMax(false);
    await until(()=>evaluate(ui(separator)+'?.offsetWidth===0'),'restore the compact panel layout');
    assert.equal(await evaluate(ui('.pdf-selected-annotation[data-pdf-widget]')+'?.dataset.annotationId'),selectedBefore);
    await evaluate(ui(width)+'.scrollIntoView({block:"center",inline:"nearest"})');
    await mouseClick(width);
  }
  await key('ArrowUp','ArrowUp',38);
  assert.equal(await amount(width),initial+.1);
  assert.equal(await cursor(),0);
  await key('Escape','Escape',27);
  assert.equal(await amount(width),initial);
  await key('a','KeyA',65,process.platform==='darwin'?4:2);
  await call('Input.insertText',{text:'-2'});
  await key('Enter','Enter',13);
  await until(()=>evaluate(ui(width)+'?.getAttribute("aria-invalid")==="true" && '+ui(panel+' .pdf-number-feedback:not(:empty)')+'?.textContent'),
    'show the invalid dimension next to the affected input');
  assert.deepEqual(await rect(),start);
  await shot('pdf-property-invalid-geometry-with-unit');
  await key('Escape','Escape',27);
  assert.equal(await amount(width),initial);

  const step=await center(grow);
  await pointer('mousePressed',step);
  const held=await until(async()=>{
    const visible=await amount(width);return visible>initial+.35 && visible;
  },'repeat actual width steps while a physical pointer stays depressed');
  assert.equal(await cursor(),0);
  await shot('pdf-property-long-press-preview-before-commit');
  const applied=await amount(width);
  await evaluate('window.pdfPropertyBeforeCommit='+ui(width));
  await pointer('mouseReleased',step);
  await until(async()=> (await cursor())===1,'commit the held stepper as one transaction');
  const grown=await rect();
  assert.ok(grown[2]-grown[0]>=held-.01 && grown[2]-grown[0]<=applied+.41);
  await until(()=>evaluate('document.activeElement==='+ui(width)+' && '+ui(width)+'!==window.pdfPropertyBeforeCommit'),
    'retain numeric keyboard focus on the control rebuilt for the new document revision');
  await evaluate('window.pdfPropertyBeforeCommit='+ui(width));
  await key('ArrowDown','ArrowDown',40);
  const entered=await amount(width);
  await key('Enter','Enter',13);
  await assertWidth(start,entered,2,'commit one change on Enter');
  await until(()=>evaluate('document.activeElement==='+ui(width)+' && '+ui(width)+'!==window.pdfPropertyBeforeCommit'),
    'retain focus on the refreshed control for a second sequential edit');
  await key('ArrowUp','ArrowUp',38);
  const blurred=await amount(width);
  await mouseClick(left);
  await assertWidth(start,blurred,3,'commit once on leaving the field');
  await hit('undo the last property change','.office-quick-actions button[aria-label="撤销"]:enabled');
  await assertWidth(start,entered,2,'check the original entered width after undo');
  await hit('redo the last property change','.office-quick-actions button[aria-label="重做"]:enabled');
  await assertWidth(start,blurred,3,'check the same width after redo');
  const result=await rect();
  assert.equal((await field()).value,originalField.value);
  assert.equal((await field()).defaultValue,originalField.defaultValue);
  assert.deepEqual(readFileSync(source),original);
  await until(()=>evaluate(ui('.pdf-selected-annotation[data-pdf-widget]')+'?.dataset.annotationId==='+JSON.stringify(selectedBefore)),
    'after redo, remount the same selected native field on the actual draw surface');
  await mouseClick('.office-properties .office-side-title button[aria-label="关闭窗格"]');
  await until(()=>evaluate(`document.activeElement===${ui('.document-body.pdf-document')}
    && ${ui('.pdf-selected-annotation[data-pdf-widget]')}?.dataset.annotationId===${JSON.stringify(selectedBefore)}`),
    'close the properties pane and return focus to the selected PDF object').catch(async error=>{
    await shot('pdf-property-pane-close-focus-diagnostic');
    throw new Error(error.message+' '+JSON.stringify(await evaluate(`({focus:document.activeElement?.outerHTML.slice(0,145),
      pane:Boolean(${ui('.office-properties:not([hidden])')}),widget:${ui('.pdf-selected-annotation[data-pdf-widget]')}?.dataset.annotationId})`)),{cause:error});
  });
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-widget-numeric-field-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  assert.deepEqual(await rect(),result);
  await shot('pdf-widget-numeric-field-reopened');
}
