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
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createInterface } from 'node:readline';

const fixture = 'pdf-ui-overlap-routing-20261210.pdf';
const page = number => `.pdf-stage[data-page="${number}"]:not([hidden])`;
const canvas = number => page(number) + ' canvas.pdf-page';
const widget = (number, label) => page(number) + ' .pdf-page-widget input[aria-label=' + JSON.stringify(label) + ']';
const command = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']';
const tab = label => '.document-ribbon [role="tab"][aria-label=' + JSON.stringify(label) + ']';
function paperPoint(x,y,rotation) {
  const u=x/510,v=1-y/380;
  return [[u,v],[1-v,u],[1-u,1-v],[v,1-u]][rotation/90];
}

export const pdfModeRoutingFixtures = [fixture];
const hoverImageFixture='pdf-57-canal-shared-image-occurrences.pdf';
export const pdfModeHoverFixtures=[fixture,hoverImageFixture];

export async function checkPdfModeRoutingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until, valueOf } = context;
  const source = join(project, fixture);
  const original = readFileSync(source);
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const fields = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), page: 1 })).content.formFields;
  const events=[];
  async function record(receiver,expectedCursor) {
    const {revision,cursor,historyNode,dirty}=await status();
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    const focus=await evaluate('({active:document.activeElement?.getAttribute("aria-label"),tool:document.querySelector(".pdf-document")?.dataset.pdfTool})');
    const source=content.pages[0];
    const target=content.formFields.find(item=>item.name==='overlap');
    events.push({receiver,revision,cursor,historyNode,dirty,focus,ast:content.astRevision,
      field:target.value,rect:target.widgets[0].rect,annotations:source.annotations.map(a=>a.id),text:source.textItems.map(t=>t.text)});
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'routing.json'),JSON.stringify(events,null,2)+'\n');
    assert.equal(cursor,expectedCursor);
  }
  async function atOverlap(expected,rotation=0) {
    await evaluate(ui(page(1)) + '?.scrollIntoView({block:"center",inline:"nearest"})');
    const [left,top]=paperPoint(94,235,rotation);
    const point = await until(() => evaluate(`(() => {
      const stage = ${ui(page(1))};
      if (!stage?.querySelector('canvas')) return;
      const box = stage.getBoundingClientRect();
      const x = box.left + box.width * ${left}, y = box.top + box.height * ${top};
      const target = document.elementFromPoint(x,y);
      if (${JSON.stringify(expected)} ? target?.closest(${JSON.stringify(expected)}) : stage.contains(target)) return {x,y};
    })()`), 'reach the overlapping objects within the actual visible paper');
    const { x, y } = point;
    await call('Input.dispatchMouseEvent', { type:'mousePressed', x, y, button:'left', buttons:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', x, y, button:'left', clickCount:1 });
  }
  const focused = selector => until(() => evaluate('document.activeElement === ' + ui(selector)), 'focus the widget ' + selector);
  async function pressTab() {
    const event = { key:'Tab', code:'Tab', windowsVirtualKeyCode:9 };
    await call('Input.dispatchKeyEvent', { type:'keyDown', ...event });
    await call('Input.dispatchKeyEvent', { type:'keyUp', ...event });
  }
  const picked = caption => until(() => evaluate(ui('.pdf-selection-status') + '?.textContent === ' + JSON.stringify(caption)), 'pick ' + caption);
  const tool = name => until(() => evaluate(ui('.pdf-document') + '?.dataset.pdfTool === ' + JSON.stringify(name)), 'activate the PDF canvas tool ' + name);
  const field = async (name, expected) => (await fields()).some(item => item.name === name && item.value === expected);
  const fieldRect = async () => (await fields()).find(item => item.name === 'overlap').widgets[0].rect;
  const waitRect = (rect, message) => until(async () => (await fieldRect()).every((value, index) => Math.abs(value-rect[index]) < .15), message);
  const geometry = '.pdf-widget-transform';
  const corner = geometry + ' [data-pdf-image-corner="1,1"]';
  const undo = () => hit('undo the native PDF edit', '.office-quick-actions button[aria-label="撤销"]:enabled');
  const redo = () => hit('redo the native PDF edit', '.office-quick-actions button[aria-label="重做"]:enabled');
  const style = (selector,property) => evaluate(`getComputedStyle(${ui(selector)})[${JSON.stringify(property)}]`);
  async function theme(value) {
    await hit('open desktop appearance settings','#activity [data-rail-view="account"]');
    await hit('open preferences','.management-home button[aria-label="设置"]');
    await hit('show the theme selector','.settings-tabs button[aria-label="常规"]');
    await hit('choose the '+value+' theme','.theme-options button[aria-label="'+(value==='dark'?'深色':'浅色')+'"]');
    await hit('apply the desktop theme','.management-footer .primary-button');
    await until(()=>evaluate('document.documentElement.dataset.theme==='+JSON.stringify(value)),'set the chosen desktop theme');
    await hit('return to the same PDF view','.management-header button[aria-label="关闭管理中心"]');
  }
  async function dragWidget(start, shiftX, shiftY, cancel = false) {
    const drag = await evaluate(`(() => {
      const box = ${ui(canvas(1))}.getBoundingClientRect();
      const handle = ${ui(corner)}, hit = handle.getBoundingClientRect();
      window.pdfWidgetBeforeDrag = handle;
      const point = ${start === 'handle' ? '{x:hit.left+hit.width/2,y:hit.top+hit.height/2}'
        : '{x:box.left+box.width*94/510,y:box.top+box.height*(1-235/380)}'};
      return {point, end:{x:point.x+box.width*${shiftX}/510,y:point.y-box.height*${shiftY}/380},
        handleHit:document.elementFromPoint(point.x,point.y)===handle};
    })()`);
    if (start === 'handle') assert.equal(drag.handleHit, true);
    await call('Input.dispatchMouseEvent', {type:'mousePressed', ...drag.point, button:'left', buttons:1, clickCount:1});
    await call('Input.dispatchMouseEvent', {type:'mouseMoved', ...drag.end, button:'left', buttons:1, modifiers:start==='body'?1:0});
    await until(() => evaluate('Boolean('+ui(geometry+'[data-pdf-image-dragging]')+')'), 'show the field geometry preview on paper');
    if (cancel) {
      await call('Input.dispatchKeyEvent', {type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
      await call('Input.dispatchKeyEvent', {type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    }
    await call('Input.dispatchMouseEvent', {type:'mouseReleased', ...drag.end, button:'left', clickCount:1, modifiers:start==='body'?1:0});
  }

  await resize(1470, 960);
  await openOffice(fixture, canvas(1));
  const id = await activeDocument();
  await hit('fit the paper before comparing both workbench themes','button[aria-label="适应整页"]');
  const openingTheme=await evaluate('document.documentElement.dataset.theme');
  const search='.document-reading-controls input[type="search"]';
  const result=page(1)+' .pdf-active-search i';
  await evaluate(ui(search)+'.focus()');
  await call('Input.insertText',{text:'Same place'});
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await until(()=>evaluate('Boolean('+ui(result)+')'),'the actual query paints the current native search match');
  const readState=()=>evaluate(`({page:${ui('.pdf-page-status')}.textContent, thumb:${ui('.office-nav [aria-current="page"]')}?.dataset.officePdfPage,
    find:${ui('.pdf-find-count')}.textContent, png:${ui(canvas(1))}.toDataURL()})`);
  const reading=await readState();
  const findColor=await style(result,'borderTopColor');
  await theme(openingTheme==='dark'?'light':'dark');
  assert.deepEqual(await readState(),reading);
  assert.notEqual(await style(result,'borderTopColor'),findColor);
  await shot('pdf-overlap-reading-theme-preserves-search-thumbnail-and-paper');
  await hit('clear the themed search match','.pdf-find-navigation button[aria-label="清除 PDF 查找"]');
  if (await evaluate('document.documentElement.dataset.theme')!==openingTheme) await theme(openingTheme);
  await atOverlap('.pdf-internal-link');
  await record('link',0);
  await until(() => evaluate('Boolean(' + ui(canvas(2)) + ') && ' + ui('.pdf-page-status') + '?.textContent.startsWith("2 / 2")'),
    'reading the overlap follows its internal link');
  await valueOf('.document-reading-controls input[aria-label="页码"]', '1');
  await until(() => evaluate('Boolean(' + ui(canvas(1)) + ') && ' + ui('.pdf-page-status') + '?.textContent.startsWith("1 / 2")'),
    'return to the overlapping objects');
  await hit('enter PDF edit mode', 'button.document-mode[aria-label="编辑"]');
  await hit('open the native content tools', tab('编辑'));
  await tool('content');
  await until(() => evaluate('Boolean(' + ui(page(1) + ' [data-pdf-inline-text-target]') + ')'), 'mount native text hit geometry');
  await atOverlap('[data-pdf-inline-text-target]');
  await picked('原生文字');
  await record('text',0);
  await shot('pdf-overlap-content');

  await hit('open the review tools', tab('批注'));
  await tool('annotation');
  await atOverlap();
  await picked('批注');
  await record('annotation',0);
  assert.equal(await evaluate('Boolean(' + ui('.pdf-selected-annotation') + ')'), true);
  assert.equal(await evaluate('Boolean(' + ui('.pdf-text .office-active-object') + ')'), false);
  await hit('open the actual annotation pane',command('批注列表'));
  const selectedAnno='.pdf-review-list .pdf-review-row[aria-current="true"]';
  const reviewText=await until(()=>evaluate(`${ui(selectedAnno)}?.textContent`),'select the same annotation in the review list');
  await theme(openingTheme==='dark'?'light':'dark');
  assert.equal(await evaluate(`${ui(selectedAnno)}?.textContent`),reviewText);
  await picked('批注');
  await theme(openingTheme);
  await shot('pdf-overlap-annotation');

  await hit('open fill and sign', tab('填写并签名'));
  await hit('select the widget design tool', command('设计字段'));
  await tool('form');
  await atOverlap();
  await picked('表单字段');
  await record('design',0);
  const designLabel='.pdf-widget-transform-label[data-field-name="overlap"][data-field-type="Tx"]';
  await until(()=>evaluate(ui(designLabel)+'?.textContent.includes("文本")'), 'label the actual Widget name and type on the page');
  assert.equal(await field('overlap','Original'), true);
  await shot('pdf-overlap-form-design');

  await hit('select in-page form filling', command('填写字段'));
  await tool('fill');
  const first = widget(1, 'Overlapping text field');
  const second = widget(2, 'Second page field');
  await focused(first);
  await record('fill',0);
  assert.equal(await evaluate('Boolean('+ui(designLabel)+')'),false);
  await atOverlap(first);
  await focused(first);
  assert.equal(await evaluate(ui(first)+'.value'), 'Original');
  const currentWidget=page(1)+' .pdf-page-widget:focus-within';
  const focusColor=await style(currentWidget,'outlineColor');
  await theme(openingTheme==='dark'?'light':'dark');
  await atOverlap(first);
  await focused(first);
  assert.notEqual(await style(currentWidget,'outlineColor'),focusColor);
  await shot('pdf-overlap-widget-focus-uses-workbench-theme');
  await theme(openingTheme);
  await atOverlap(first);
  await focused(first);
  const paperBefore=await evaluate(ui(page(1)+' canvas.pdf-page')+'?.toDataURL()');
  await call('Emulation.setEmulatedMedia',{features:[{name:'forced-colors',value:'active'},{name:'prefers-reduced-motion',value:'reduce'}]});
  try {
    await until(()=>evaluate(`matchMedia('(forced-colors: active)').matches && matchMedia('(prefers-reduced-motion: reduce)').matches
      && getComputedStyle(${ui(currentWidget)}).outlineWidth==='2px' && getComputedStyle(${ui(currentWidget)}).transitionDuration==='0s'`),
      'show the native field’s keyboard focus in forced colors with reduced motion active');
    assert.equal(await evaluate(ui(page(1)+' canvas.pdf-page')+'?.toDataURL()'),paperBefore);
    assert.equal(await evaluate(ui(first)+'?.getAttribute("aria-label")'),'Overlapping text field');
    await shot('pdf-keyboard-focus-forced-colors-and-reduced-motion');
  } finally { await call('Emulation.setEmulatedMedia',{features:[]}); }
  await evaluate(ui(first)+'.select()');
  const beforeTypingRect=await fieldRect();
  await call('Input.insertText', { text:'Verified REMOVEin the widget' });
  assert.equal(await evaluate(ui(first)+'.value'),'Verified REMOVEin the widget');
  await evaluate(ui(first)+'.setSelectionRange(9,15)');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{
    type,key:'Delete',code:'Delete',windowsVirtualKeyCode:46,
  });
  assert.equal(await evaluate(ui(first)+'.value'),'Verified in the widget');
  await focused(first);
  assert.equal(await field('overlap','Original'),true);
  assert.deepEqual(await fieldRect(),beforeTypingRect);
  await record('delete-selection-in-draft',0);
  assert.equal((await status()).cursor, 0, 'typing in the field is local until it is confirmed');
  await shot('pdf-overlap-form-input');
  await record('draft',0);
  await pressTab();
  await until(() => field('overlap','Verified in the widget'), 'Tab confirms the correct native widget value');
  await focused(second);
  assert.equal(await evaluate(ui(second)+'.value'), 'Next value');
  assert.equal((await status()).cursor, 1);
  assert.equal(await activeDocument(), id);
  assert.deepEqual(readFileSync(source), original);
  await shot('pdf-overlap-field-next-page');
  await record('confirmed',1);
  await undo();
  await until(() => field('overlap','Original'), 'restore the native field value');
  await redo();
  await until(() => field('overlap','Verified in the widget'), 'redo the native field value');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, 'pdf-overlap-form-saved.pdf'));
  await reopenSavedOffice(fixture, 'canvas.pdf-page');
  assert.equal(await field('overlap','Verified in the widget'), true);
  assert.equal(await field('next','Next value'), true);
  await shot('pdf-overlap-form-reopened');
  await record('reopened',0);

  await hit('return to the form designer', 'button.document-mode[aria-label="编辑"]');
  await hit('show both form modes', tab('填写并签名'));
  await hit('select the widget design tool', command('设计字段'));
  await tool('form');
  await atOverlap();
  await picked('表单字段');
  await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(geometry+' button')}).length === 8`), 'show four corners and four edges');
  assert.equal(await evaluate(ui(designLabel)+'.firstChild.textContent'),'Overlapping text field');
  assert.equal(await evaluate(ui(designLabel+' .pdf-widget-transform-type')+'.textContent'),'文本');
  const originalRect = await fieldRect();
  for (const rotation of [90,180,270,0]) {
    await hit('show the editor view controls',tab('开始'));
    await hit('turn the actual PDF canvas without changing the source coordinates','button[aria-label="顺时针旋转视图"]');
    await until(()=>evaluate(`${ui(page(1)+' .pdf-surface')}?.style.transform.includes(${JSON.stringify('rotate('+rotation+'deg)')})`),
      'render the correct view rotation');
    await hit('fit the rotated paper within the actual canvas','button[aria-label="适应整页"]');
    await hit('return to the form design canvas after rotating',tab('填写并签名'));
    await tool('form');
    await atOverlap(undefined,rotation);
    await picked('表单字段');
    const [a,b]=[paperPoint(originalRect[0],originalRect[1],rotation),paperPoint(originalRect[2],originalRect[3],rotation)];
    const error=await until(()=>evaluate(`(() => {
      const outline=${ui(geometry+' polygon')}?.getBoundingClientRect();
      const stage=${ui(page(1))}.getBoundingClientRect();
      if (!outline?.width || !stage.width) return;
      const expected=[stage.left+stage.width*${Math.min(a[0],b[0])},stage.top+stage.height*${Math.min(a[1],b[1])},
        stage.left+stage.width*${Math.max(a[0],b[0])},stage.top+stage.height*${Math.max(a[1],b[1])}];
      return {pixels:Math.max(...[outline.left,outline.top,outline.right,outline.bottom].map((value,index)=>Math.abs(value-expected[index])))};
    })()`),'measure all four corners of the actual selected Widget');
    assert.ok(error.pixels<=1,'the rotated Widget agrees with the native Rect within 1 DIP '+JSON.stringify({rotation,error}));
    await waitRect(originalRect,'view rotations keep the native Widget Rect unchanged');
  }
  await shot('pdf-overlap-field-four-view-rotations-coordinate-proof');
  const movedRect = originalRect.map((value, index) => value + (index % 2 ? 14 : 20));
  const grownRect = [movedRect[0], movedRect[1], movedRect[2]+19, movedRect[3]+12];
  await dragWidget('handle', 19, 12, true);
  await waitRect(originalRect, 'Escape leaves the native geometry unchanged');
  assert.equal((await status()).cursor, 0);
  await dragWidget('body', 20, 14);
  await waitRect(movedRect, 'move the native field without resizing it');
  await until(() => evaluate(`${ui(corner)} && ${ui(corner)} !== window.pdfWidgetBeforeDrag`), 'mount the handles of the moved widget');
  await dragWidget('handle', 19, 12);
  await waitRect(grownRect, 'resize only the corner opposite the fixed origin');
  assert.equal(await field('overlap','Verified in the widget'), true);
  await shot('pdf-overlap-form-geometry');
  await record('transformed',2);
  await undo();
  await waitRect(movedRect, 'undo the native field resize');
  await undo();
  await waitRect(originalRect, 'undo the native field move');
  await redo();
  await waitRect(movedRect, 'redo the native field move');
  await redo();
  await waitRect(grownRect, 'redo the native field resize');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, 'pdf-overlap-form-transformed.pdf'));
  await reopenSavedOffice(fixture, 'canvas.pdf-page');
  await waitRect(grownRect, 'reopen the saved field position and size');
  assert.equal(await field('overlap','Verified in the widget'), true);
  await shot('pdf-overlap-form-geometry-reopened');
  await record('transformed-cold',0);
  await hit('edit the reopened copy for the pending-mark themes','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui('button.document-mode[aria-label="只读"]:not([aria-busy])')+')'),'wait for the editable revision before arming a protection tool');
  await hit('fit the reopened editable page','button[aria-label="适应整页"]');
  await hit('show protection tools',tab('保护'));
  await hit('draw a pending mark in a different physical area',command('标记待遮盖区域'));
  await until(()=>evaluate(`${ui('.pdf-document')}?.dataset.pdfDrawing==='redaction-area'`),'arm the current redaction canvas tool')
    .catch(async error=>{
      const state=await evaluate(`({tool:${ui('.pdf-document')}?.dataset.pdfTool, drawing:${ui('.pdf-document')}?.dataset.pdfDrawing,
        tab:${ui('.document-ribbon [role=tab][aria-selected=true]')}?.textContent,
        active:document.activeElement?.outerHTML.slice(0,150),
        issues:[...document.querySelectorAll('dialog[open],[role=alert]')].map(node=>node.textContent.slice(0,200))})`);
      throw new Error(error.message+' '+JSON.stringify(state),{cause:error});
    });
  const [start,end]=await until(()=>evaluate(`(() => {
    const stage=${ui(page(1))};
    const rect=stage?.getBoundingClientRect();
    if (!rect?.width) return;
    const points=[[.54,.45],[.72,.57]].map(([x,y])=>({x:rect.left+rect.width*x,y:rect.top+rect.height*y}));
    return points.every(({x,y})=>stage.contains(document.elementFromPoint(x,y))) && points;
  })()`),'both endpoints are on the currently mounted PDF page');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  const mark=page(1)+' .pdf-redaction-mark polygon';
  const points=await until(()=>evaluate(`${ui(mark)}?.getAttribute('points')`),'retain the actual geometry of the pending mark');
  const markColor=await style(mark,'stroke');
  await theme(openingTheme==='dark'?'light':'dark');
  assert.equal(await evaluate(`${ui(mark)}?.getAttribute('points')`),points);
  assert.notEqual(await style(mark,'stroke'),markColor);
  await shot('pdf-overlap-pending-mark-theme-preserves-native-range');
  await undo();
  await until(()=>evaluate('!'+ui(mark)),'undo the pending mark from the themed view');
  await theme(openingTheme);
  const beforeCrop=(await status()).cursor;
  await hit('switch this same sheet to page layout tools',tab('页面'));
  await hit('arm on-page cropping over the same overlap',command('在页上裁剪'));
  await until(()=>evaluate(`${ui('.pdf-document')}?.dataset.pdfDrawing==='crop-area'`),'give the same native position to the page crop tool');
  const [cropFrom,cropTo]=await until(()=>evaluate(`(() => {
    const sheet=${ui(page(1))}, b=sheet?.getBoundingClientRect();
    if(!b?.width) return;
    const marks=[[94/510,1-235/380],[.62,.73]].map(([x,y])=>({x:b.left+b.width*x,y:b.top+b.height*y}));
    return marks.every(({x,y})=>sheet.contains(document.elementFromPoint(x,y))) && marks;
  })()`),'use the same starting pixel as the overlapping text, link and field');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...cropFrom,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...cropTo,button:'left',buttons:1});
  await until(()=>evaluate('Boolean('+ui(page(1)+' .pdf-annotation-sketch[data-area=true]')+')'),'the crop tool alone handles the overlapping pointer action');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...cropTo,button:'left',clickCount:1});
  await until(()=>evaluate(`Boolean(${ui(page(1)+' .pdf-page-crop-controls')})
    && !${ui('.pdf-inline-text,.pdf-widget-transform,.pdf-selected-annotation')}`),'open crop controls with no old field, annotation or text editor');
  await shot('pdf-overlapping-point-routed-to-page-crop');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui('.pdf-page-crop')),'cancel the temporary crop and keep the source sheet');
  assert.equal((await status()).cursor,beforeCrop);
  await waitRect(grownRect,'cropping did not move or resize the overlapping Widget');
  console.log('Verified reading-link, native text, annotation, widget design, in-page fill, move and resize.');
}

export async function checkPdfModeDraftsDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const footer=label=>'button.document-mode[aria-label='+JSON.stringify(label)+']:not([aria-busy])';
  const mode=async(label,next)=>{
    await hit('find the mode control '+label,footer(label));
    await until(()=>evaluate('Boolean('+ui(footer(next))+')'),'finish switching to '+next);
  };
  const view=label=>until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==='+JSON.stringify(label)),'settle the '+label+' canvas');
  const field=widget(1,'Overlapping text field');
  const edit=page(1)+' .pdf-inline-text-input';
  const annotationText=page(1)+' .pdf-free-text-draft';
  const sketch=page(1)+' .pdf-annotation-sketch[data-area="true"]';
  const originalAnchor=()=>evaluate(`({text:${ui('.pdf-page-status')}.textContent,thumb:${ui('.office-nav [aria-current="page"]')}?.dataset.officePdfPage})`);
  const revision=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const cursor=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const nativeSource=async()=>(await revision()).pages[0].textItems.map(item=>item.text).join(' ');
  const annotationSource=async()=>(await revision()).pages[0].annotations;
  const fieldValue=async()=>(await revision()).formFields.find(item=>item.name==='overlap').value;
  const history=async(label,index)=>{
    await hit('history of a confirmed draft '+label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await until(async()=>await cursor()===index && await evaluate(ui(page(1)+' .pdf-surface')+'?.dataset.pdfRevision==="'+(await revision()).astRevision.revision+'"'),'redraw draft history '+index);
  };
  const expectedField='Field confirmed on mode exit';
  const colliding='Native draft confirmed';
  const expectedText='Paid in full';
  const finalText='Paid now';
  const expectedAnnotation='FreeText confirmed on mode exit';
  async function replace(selector,text) {
    await evaluate(ui(selector)+'.select()');
    await call('Input.insertText',{text});
    assert.equal(await evaluate(ui(selector)+'.value'),text);
  }
  const point=(x,y)=>until(()=>evaluate(`(() => {
    const stage=${ui(page(1))};const area=stage?.getBoundingClientRect();
    if(!area?.width) return;
    const x=area.left+area.width*${x}/510,y=area.top+area.height*(1-${y}/380);
    if(stage.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'resolve the actual paper point');
  const mouse=(type,at,count=1)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mouseReleased'?0:1,
    clickCount:type==='mouseMoved'?0:count});
  const picker=command('在页上添加批注');
  async function editNative() {
    const start=await point(94,235);
    for(const count of [1,2]) {
      await mouse('mousePressed',start,count);
      await mouse('mouseReleased',start,count);
    }
    await until(()=>evaluate('document.activeElement==='+ui(edit)),'activate the real editor for the overlapping source text');
  }
  async function sketchArea(label) {
    await hit('open the actual annotation menu',picker);
    await hit('start '+label,'[role=menuitemradio][aria-label='+JSON.stringify(label)+']');
    await until(()=>evaluate(`${ui('.pdf-document')}?.dataset.pdfDrawing==='annotation-area'`),'activate only the area tool');
    const from=await point(300,166),to=await point(425,111);
    await mouse('mousePressed',from);
    await mouse('mouseMoved',to);
    await until(()=>evaluate('Boolean('+ui(sketch)+')'),'show the uncommitted shape projection');
    return to;
  }

  await resize(1510,995);
  await openOffice(fixture,canvas(1));
  const id=await activeDocument();
  await hit('fit the same PDF anchor','button[aria-label="适应整页"]');
  const anchor=await originalAnchor();
  await mode('编辑','只读');
  await hit('show form modes',tab('填写并签名'));
  await hit('activate native field filling',command('填写字段'));
  await view('fill');
  await mouseClick(field);
  await until(()=>evaluate('document.activeElement==='+ui(field)),'focus the live widget before leaving edit mode');
  await replace(field,expectedField);
  assert.equal(await fieldValue(),'Original');
  assert.equal(await cursor(),0);
  await mode('只读','编辑');
  assert.equal(await activeDocument(),id);
  assert.deepEqual(await originalAnchor(),anchor);
  await until(async()=>await fieldValue()===expectedField,'the field is finalized once when leaving edit mode');
  assert.equal(await cursor(),1);
  await mode('编辑','只读');
  await view('fill');
  await until(()=>evaluate(`${ui(field)}?.value===${JSON.stringify(expectedField)}`),'restore the actual field with its committed value');
  await history('撤销',0);assert.equal(await fieldValue(),'Original');
  await history('重做',1);assert.equal(await fieldValue(),expectedField);
  await hit('select the native text tool',tab('编辑'));
  await view('content');
  await editNative();
  const invalid='Unmapped draft 🧪';
  const applyAndComment=async()=>{
    await mouseClick(tab('批注'));
    const confirm='.pdf-draft-switch[open] button[aria-label="应用改字并切换"]';
    await until(()=>evaluate('!!'+ui(confirm)),'choose how to handle the text draft');
    await mouseClick(confirm);
  };
  await replace(edit,invalid);
  await applyAndComment();
  await until(()=>evaluate(`${ui(edit)}?.value===${JSON.stringify(invalid)} && ${ui(edit)}?.getAttribute('aria-invalid')==='true'
    && document.activeElement===${ui(edit)}`),'keep invalid PDF text in its editor when another tool is requested');
  await view('content');
  assert.equal(await cursor(),1);
  // The field, native text and link intentionally occupy the same rectangle.
  // Extending the original run through it must not silently switch tools.
  await replace(edit,colliding);
  await applyAndComment();
  await until(()=>evaluate(`${ui(edit)}?.getAttribute('aria-invalid')==='true' &&
    /字符位置.*冲突/u.test(document.body.innerText) && document.activeElement===${ui(edit)}`),
    'report the native overlap before switching tools');
  await view('content');
  assert.equal(await cursor(),1);
  assert.equal((await nativeSource()).includes(colliding),false);
  await replace(edit,expectedText);
  assert.equal((await nativeSource()).includes(expectedText),false);
  await applyAndComment();
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="annotation" || '+ui(edit)+'?.getAttribute("aria-invalid")==="true"'),
    'commit the text or report the precise editing conflict');
  const invalidDraft=await evaluate('('+ui(edit)+'?.getAttribute("aria-invalid")==="true" ? '+ui(edit)+'?.title || document.body.innerText.slice(-450) : null)');
  assert.equal(invalidDraft,null,'Native text could not commit. '+invalidDraft);
  await view('annotation');
  await until(async()=> (await nativeSource()).includes(expectedText),'confirm the valid text draft before the annotation tool starts');
  await until(()=>evaluate('!'+ui(edit)+ ' && !'+ui('.pdf-text-block-transform')),'remove native text input and stale handles in the annotation tool');
  assert.equal(await cursor(),2);

  await history('撤销',1);assert.ok((await nativeSource()).includes('Same place'));
  await history('重做',2);assert.ok((await nativeSource()).includes(expectedText));
  await hit('return to native text before leaving via the footer',tab('编辑'));
  await view('content');
  await editNative();
  await replace(edit,finalText);
  await mode('只读','编辑');
  await until(async()=> (await nativeSource()).includes(finalText),'write the active native draft before entering reader mode');
  assert.equal(await cursor(),3);
  assert.deepEqual(await originalAnchor(),anchor);
  await mode('编辑','只读');
  await hit('open annotation tools on the same page',tab('批注'));
  await view('annotation');

  await history('撤销',2);assert.ok((await nativeSource()).includes(expectedText));
  await history('重做',3);assert.ok((await nativeSource()).includes(finalText));
  const oldAnnotations=(await annotationSource()).map(item=>item.id);
  await hit('arm shape placement before switching tab',command('在页上添加批注'));
  await hit('begin box placement','[role=menuitemradio][aria-label="矩形标注"]');
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="annotation-area"'),'drawing tool ready');
  await mouseClick(tab('编辑'));await view('content');
  assert.ok(await evaluate('!document.querySelector("[data-pdf-drawing],.pdf-annotation-sketch")'));
  assert.equal(await cursor(),3);
  assert.deepEqual((await annotationSource()).map(item=>item.id),oldAnnotations);
  await mouseClick(tab('批注'));await view('annotation');
  const untilRelease=await sketchArea('矩形标注');
  await shot('pdf-pending-shape-before-mode-exit');
  await mode('只读','编辑');
  await mouse('mouseReleased',untilRelease);
  await until(()=>evaluate('!'+ui(sketch)+' && !'+ui('[data-pdf-drawing]')),'drop the abandoned shape capture and tool on exit');
  assert.deepEqual((await annotationSource()).map(item=>item.id),oldAnnotations);
  assert.equal(await cursor(),3);
  assert.deepEqual(await originalAnchor(),anchor);
  await mode('编辑','只读');
  await view('annotation');
  const freeEnd=await sketchArea('文本框批注');
  await mouse('mouseReleased',freeEnd);
  await until(()=>evaluate('document.activeElement==='+ui(annotationText)),'focus the independent FreeText field');
  await call('Input.insertText',{text:expectedAnnotation});
  assert.equal((await annotationSource()).some(item=>item.contents===expectedAnnotation),false);
  await mode('只读','编辑');
  await until(async()=> (await annotationSource()).some(item=>item.subtype==='FreeText' && item.contents===expectedAnnotation),
    'leaving edit mode confirms the in-page FreeText appearance');
  assert.equal(await cursor(),4);
  assert.deepEqual(await originalAnchor(),anchor);
  await mode('编辑','只读');
  await history('撤销',3);assert.deepEqual((await annotationSource()).map(item=>item.id),oldAnnotations);
  await history('重做',4);assert.ok((await annotationSource()).some(item=>item.contents===expectedAnnotation));
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-drafts-mode-exit-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas(1));
  assert.equal(await fieldValue(),expectedField);
  assert.ok((await nativeSource()).includes(finalText));
  assert.ok((await annotationSource()).some(item=>item.subtype==='FreeText' && item.contents===expectedAnnotation));
  await shot('pdf-mode-transitions-reopened-with-native-content');
  console.log('Verified one transaction per active text or field draft, and cancellation of the unfinished rectangle on exit.');
}

export async function checkPdfClipboardRoutingDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const helper=process.env.MOKREW_PDF_MACOS_POINTER_HELPER;
  assert.ok(process.platform==='darwin' && helper,'the native macOS clipboard witness is available');
  const clipboard=spawn(helper,['--test-clipboard','Orig','witness'],{stdio:['pipe','pipe','inherit']});
  const done=once(clipboard,'close');
  const responses=createInterface({input:clipboard.stdout})[Symbol.asyncIterator]();
  const response=async expected=>{
    const next=await Promise.race([responses.next(),new Promise((_,reject)=>{
      setTimeout(()=>reject(new Error('The scoped clipboard witness did not respond')),5000).unref();
    })]);
    assert.equal(next.value,expected);
  };
  const expectCopy=async text=>{
    clipboard.stdin.write(text+'\n');
    await response('matched clipboard');
  };
  const key=async (key,code,keyCode,command,modifiers=0)=>{
    const event={key,code,windowsVirtualKeyCode:keyCode,modifiers};
    await call('Input.dispatchKeyEvent',{type:'keyDown',...event,...(command ? {commands:[command]} : {})});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...event});
  };
  const field=widget(1,'Overlapping text field'), annotation=page(1)+' .pdf-free-text-draft';
  const api=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const fieldValue=async()=>(await api()).formFields.find(item=>item.name==='overlap').value;
  const comments=async()=>(await api()).pages[0].annotations;
  const cursor=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const selectedRange=(input,from,to)=>evaluate(ui(input)+'.setSelectionRange('+from+','+to+')');
  const pointer=(type,point)=>call('Input.dispatchMouseEvent',type==='mouseMoved' ? {type,...point,buttons:1}
    : {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  try {
    await response('ready clipboard');
    await resize(1510,995);
    await openOffice(fixture,canvas(1));
    await hit('fit the live field and annotation witness','button[aria-label="适应整页"]');
    await hit('enter native editing','button.document-mode[aria-label="编辑"]');
    await hit('find the PDF widget filling tools',tab('填写并签名'));
    await hit('turn on widget filling',command('填写字段'));
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="fill"'),'enter the actual PDF Widget mode');
    await mouseClick(field);
    await until(()=>evaluate('document.activeElement==='+ui(field)),'deliver clipboard shortcuts to the actual widget input');
    await evaluate(`window.pdfClipboardWitness=[]; document.addEventListener('paste',event=>{
      const target=event.target;
      window.pdfClipboardWitness.push({trusted:event.isTrusted,text:event.clipboardData.getData('text/plain'),
        types:[...event.clipboardData.types],target:target.className});
    },true)`);
    await selectedRange(field,0,4);
    await key('c','KeyC',67,'copy',4);
    await expectCopy('Orig');
    await selectedRange(field,4,8);
    await key('v','KeyV',86,'paste',4);
    assert.equal(await evaluate(ui(field)+'.value'),'OrigOrig');
    assert.equal(await fieldValue(),'Original');
    assert.equal(await cursor(),0);
    await key('Tab','Tab',9);
    await until(async()=>await fieldValue()==='OrigOrig','commit the pasted field range once');
    assert.equal(await cursor(),1);

    await hit('switch to native annotation mode',tab('批注'));
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="annotation"'),'finish switching tools after the field revision');
    await hit('return to the original page after the field tab moves focus','.office-nav [data-office-pdf-page="1"]');
    await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith("1 /") && '+ui(canvas(1))+'?.width>0'),
      'bring the annotation page back into the viewport');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    await hit('find the actual annotation tools',command('在页上添加批注'));
    await hit('begin a new in-page FreeText annotation','[role=menuitemradio][aria-label="文本框批注"]');
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="annotation-area"'),'arm the FreeText drawing in the current viewport');
    const [from,to]=await until(()=>evaluate(`(() => {
      const paper=${ui(canvas(1))},stage=paper?.closest('.pdf-stage');
      if (!stage) return;
      const bounds=paper.getBoundingClientRect();
      const points=[[300,166],[425,111]].map(([x,y])=>({x:bounds.left+x*bounds.width/510,y:bounds.top+(1-y/380)*bounds.height}));
      if (points.every(({x,y})=>stage.contains(document.elementFromPoint(x,y)))) return points;
    })()`),'reach the real visible page after tabbing away from the field');
    await pointer('mousePressed',from);
    await pointer('mouseMoved',to);
    await until(()=>evaluate('Boolean('+ui(page(1)+' .pdf-annotation-sketch[data-area="true"]')+')'),'draw the actual annotation area before releasing');
    await pointer('mouseReleased',to);
    await until(()=>evaluate('document.activeElement==='+ui(annotation)),'focus the newly drawn in-page annotation');
    await call('Input.insertText',{text:'Review witness'});
    await selectedRange(annotation,7,14);
    await key('c','KeyC',67,'copy',4);
    await expectCopy('witness');
    await selectedRange(annotation,0,6);
    await key('v','KeyV',86,'paste',4);
    assert.equal(await evaluate(ui(annotation)+'.value'),'witness witness');
    const nativePastes=await evaluate('window.pdfClipboardWitness');
    assert.deepEqual(nativePastes.map(item=>[item.trusted,item.text,item.types]),[
      [true,'Orig',['text/plain']],[true,'witness',['text/plain']],
    ]);
    assert.notEqual(nativePastes[0].target,nativePastes[1].target);
    assert.equal(await cursor(),1);
    await key('Enter','Enter',13,undefined,4);
    await until(async()=> (await comments()).some(item=>item.subtype==='FreeText' && item.contents==='witness witness'),
      'write the true annotation appearance after the isolated paste');
    assert.equal(await cursor(),2);
    await hit('undo the annotation paste and creation as a single edit','.office-quick-actions button[aria-label="撤销"]:enabled');
    await until(async()=> !(await comments()).some(item=>item.contents==='witness witness'),'remove only the authored annotation');
    assert.equal(await fieldValue(),'OrigOrig');
    await hit('undo field input in isolation','.office-quick-actions button[aria-label="撤销"]:enabled');
    await until(async()=>await cursor()===0 && await fieldValue()==='Original','restore only the underlying field');
    await hit('redo field input in isolation','.office-quick-actions button[aria-label="重做"]:enabled');
    await until(async()=>await cursor()===1 && await fieldValue()==='OrigOrig','reapply the one field write');
    await hit('redo the annotation from its native contents','.office-quick-actions button[aria-label="重做"]:enabled');
    await until(async()=> (await comments()).some(item=>item.contents==='witness witness'),'restore the annotation and its text');
    await saveDocument();
    if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-clipboard-widget-and-annotation-reopened.pdf'));
    await reopenSavedOffice(fixture,canvas(1));
    assert.equal(await fieldValue(),'OrigOrig');
    assert.ok((await comments()).some(item=>item.contents==='witness witness'));
    const reopened=(await api()).pages[0];
    assert.ok(reopened.textItems.some(item=>item.text==='Same place'));
    assert.ok(reopened.annotations.some(item=>item.subtype==='Link' && item.contents==='To the second page'));
    await shot('pdf-clipboard-widget-and-annotation-reopened');
  } finally {
    clipboard.stdin.end('stop\n');
    const [exitCode]=await done;
    assert.equal(exitCode,0,'the clipboard witness restored the original contents');
  }
}

export async function checkPdfModeHoverDesktop({activeDocument,call,evaluate,hit,host,openOffice,resize,shot,toggleMax,ui,until}) {
  const outline='.pdf-canvas-hover';
  const readSelection=async()=>({selection:await evaluate(ui('.pdf-selection-status:not([hidden])')+'?.textContent'),
    cursor:(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor});
  const tool=kind=>until(()=>evaluate(`${ui('.pdf-document')}?.dataset.pdfTool===${JSON.stringify(kind)}`),'activate the '+kind+' pointer policy');
  const displayed=kind=>until(()=>evaluate('Boolean('+ui(outline+'[data-pdf-hover="'+kind+'"]')+')'),'show a thin '+kind+' hover outline');
  async function point(u,v) {
    return until(()=>evaluate(`(() => {
      const sheet=${ui(page(1))}, b=sheet?.getBoundingClientRect();
      if(!b?.width || !sheet.querySelector('canvas.pdf-page')) return;
      const x=b.left+b.width*${u},y=b.top+b.height*${v};
      if(sheet.contains(document.elementFromPoint(x,y))) return {x,y};
    })()`),'reach a visible point on the actual PDF');
  }
  const move=(point,buttons=0)=>call('Input.dispatchMouseEvent',{type:'mouseMoved',...point,button:buttons?'left':'none',buttons});
  const cursor=point=>evaluate(`getComputedStyle(document.elementFromPoint(${point.x},${point.y})).cursor`);
  async function enterEdit() {
    const control='button.document-mode[aria-label="编辑"]:not([aria-busy])';
    if(await evaluate('Boolean('+ui(control)+')')) await hit('enter editing in the same document',control);
    await until(()=>evaluate('Boolean('+ui('button.document-mode[aria-label="只读"]:not([aria-busy])')+')'),'settle the editable viewport');
  }
  await resize(1510,980);
  await openOffice(hoverImageFixture,canvas(1));
  await hit('fit the image and letter on screen','button[aria-label="适应整页"]');
  const photo=await point(85/520,1-210/370);
  assert.ok(['auto','default'].includes(await cursor(photo)));
  const letters=await until(()=>evaluate(`(() => {
    const spans=[...document.querySelectorAll(${JSON.stringify(page(1)+' .pdf-text span')})];
    return spans.some(span=>{const b=span.getBoundingClientRect();
      return b.width>0 && document.elementFromPoint(b.left+b.width/2,b.top+b.height/2)===span && getComputedStyle(span).cursor==='text';});
  })()`),'use an actual I-beam cursor over readable glyphs');
  assert.equal(letters,true);
  const readOnly=await readSelection();
  assert.equal(readOnly.cursor,0);
  assert.equal(await evaluate('Boolean('+ui('.pdf-image-transform,.pdf-text-block-transform')+')'),false);
  await enterEdit();
  await hit('show the native content tool',tab('编辑'));
  await tool('content');
  const target=await point(85/520,1-210/370);
  const nearby=await point(90/520,1-217/370);
  const empty=await point(.94,.91);
  const initial=await readSelection();
  await move(target);
  await displayed('image');
  assert.equal(await cursor(target),'move');
  await evaluate('window.pdfHoverWitness='+ui(outline));
  await move(nearby);
  assert.equal(await evaluate(ui(outline)+'===window.pdfHoverWitness'),true);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...target,button:'left',buttons:1,clickCount:1});
  await move(empty,1);
  await until(()=>evaluate(ui(outline)+'===window.pdfHoverWitness'),'freeze hovering over the same object during the pointer press');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...empty,button:'left',clickCount:1});
  await move(empty);
  await until(()=>evaluate('!'+ui(outline)),'clear the outline when moving away after the gesture');
  assert.equal((await readSelection()).cursor,initial.cursor);
  await move(target);
  await displayed('image');
  const imageStatus=await readSelection();
  await move(empty);
  await until(()=>evaluate('!'+ui(outline)),'remove the unselected image outline');
  assert.deepEqual(await readSelection(),imageStatus);

  await toggleMax(false);
  await openOffice(fixture,canvas(1));
  await hit('fit the overlapping page','button[aria-label="适应整页"]');
  await enterEdit();
  await hit('route the overlapping point to review mode',tab('批注'));
  await tool('annotation');
  const overlap=await point(94/510,1-235/380);
  const original=await readSelection();
  await move(overlap);
  await displayed('annotation');
  assert.equal(await cursor(overlap),'pointer');
  assert.deepEqual(await readSelection(),original);
  await shot('pdf-real-hover-annotation');
  await hit('switch the same location to field tools',tab('填写并签名'));
  await hit('activate field design',command('设计字段'));
  await tool('form');
  const fieldPoint=await point(94/510,1-235/380);
  await move(fieldPoint);
  await displayed('field');
  assert.equal(await cursor(fieldPoint),'pointer');
  assert.deepEqual(await readSelection(),original);
  await shot('pdf-real-hover-field-design');
  await hit('show in-page filling controls',command('填写字段'));
  await tool('fill');
  const fillPoint=await point(94/510,1-235/380);
  await move(fillPoint);
  const widgetFrame=page(1)+' .pdf-page-widget:hover:not(:focus-within)';
  await until(()=>evaluate(`${ui(widgetFrame)} && getComputedStyle(${ui(widgetFrame)}).outlineWidth==='1px'`),'show the field without stealing focus');
  assert.equal(await cursor(fillPoint),'text');
  assert.deepEqual(await readSelection(),original);
  await shot('pdf-real-hover-widget-ready-for-input');
  const u=94/510,v=1-235/380;
  for(const [degrees,x,y] of [[90,1-v,u],[180,1-u,1-v],[270,v,1-u],[0,u,v]]){
    await hit('go to view commands',tab('开始'));
    await hit('rotate the actual viewport',command('顺时针旋转视图'));
    await until(()=>evaluate(ui(page(1)+' .pdf-surface')+'?.style.transform.includes("rotate('+degrees+'deg)")'),'set '+degrees+' degrees');
    await hit('fit paper',command('适应整页'));
    for(const [name,kind,mode] of [['批注','annotation','annotation'],['填写并签名','field','form']]){
      await hit('switch to '+name,tab(name));
      if(mode==='form')await hit('choose field design',command('设计字段'));
      await tool(mode);
      await until(()=>evaluate(`new Promise(done=>{
        const sheet=${ui(page(1))};
        const viewport=sheet.closest('.pdf-document').getBoundingClientRect(),paper=sheet.getBoundingClientRect();
        if(paper.top<viewport.top-1 || paper.bottom>viewport.bottom+1 || paper.left<viewport.left-1 || paper.right>viewport.right+1)return done(false);
        const position=()=>JSON.stringify(sheet.getBoundingClientRect());
        const start=position();
        requestAnimationFrame(()=>requestAnimationFrame(()=>done(sheet.isConnected&&position()===start)));
      })`),'settle the rotated page before measuring the physical overlap');
      const pt=await point(x,y).catch(async e=>{
        console.log('overlap witness',degrees,mode,await evaluate(`(()=>{const p=${ui(page(1))},r=p?.getBoundingClientRect();return [r?.toJSON(),r&&document.elementFromPoint(r.x+${x}*r.width,r.y+${y}*r.height)?.outerHTML.slice(0,128)]})()`));
        await shot('pdf-L033-diagnostic');throw e;
      });
      await move({x:pt.x-2,y:pt.y});
      await move(pt);await displayed(kind);
      assert.equal(await cursor(pt),'pointer');
      assert.equal(await evaluate('getComputedStyle('+ui(outline)+').pointerEvents'),'none');
    }
    await hit('switch to fill at '+degrees+' degrees',command('填写字段'));
    await tool('fill');
    const pt=await point(x,y);await move(pt);
    const field=widget(1,'Overlapping text field');
    const next=widget(2,'Second page field');
    await until(()=>evaluate(ui(field)+'?.matches(":hover")'),'point inside the real rotated text field');
    assert.equal(await cursor(pt),'text');
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...pt,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await until(()=>evaluate('document.activeElement==='+ui(field)),'pointer to first widget');
    const tabStep=async(back,to)=>{
      for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Tab',code:'Tab',windowsVirtualKeyCode:9,modifiers:back?8:0});
      await until(()=>evaluate('document.activeElement==='+ui(to)),'move keyboard focus between overlapping fields');
    };
    await tabStep(false,next);await tabStep(true,field);
    assert.equal((await readSelection()).cursor,0);
    await shot('pdf-L033-widget-'+degrees);
  }
}

export async function checkPdfCompactDockDesktop({activeDocument,call,evaluate,host,mouseClick,openOffice,project,resize,shot,toggleMax,ui,until}) {
  const original=readFileSync(join(project,fixture));
  const cursor=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const pane='[data-window="editor"] .document-pane';
  const view='.document-pane .pdf-document';
  const reader='.document-reading-controls:not([hidden])';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']';
  const physical=selector=>evaluate(`(() => {
    const node=${ui(selector)};
    if (!node || node.closest('[inert],[hidden]') || node.disabled) return false;
    const rect=node.getBoundingClientRect();
    return rect.width>0 && node.contains(document.elementFromPoint(rect.left+rect.width/2,rect.top+rect.height/2));
  })()`);
  async function click(selector) {
    await until(()=>physical(selector),'reach the visible compact control '+selector);
    await mouseClick(selector);
  }
  async function chooseTab(label) {
    if (!await physical(tab(label))) {
      await click('.document-ribbon .office-tab-overflow');
      await click('[role=menuitem][aria-label='+JSON.stringify(label)+']');
    } else await click(tab(label));
    await until(()=>physical(tab(label)+'[aria-selected="true"]'),'keep the active PDF tab visible in the compact Dock');
  }
  async function chooseCommand(label,group) {
    if (await physical(command(label))) { await click(command(label)); return }
    const buttonInGroup='.document-ribbon .office-group-trigger[aria-label='+JSON.stringify(group)+']';
    if (await physical(buttonInGroup)) await click(buttonInGroup);
    else {
      await click('.document-ribbon .office-group-overflow:not([hidden])');
      await click('[role=menuitem][aria-label='+JSON.stringify(group)+']');
    }
    await click('.office-group-popup '+button(label));
  }
  async function drag(from,to) {
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
    if (to) await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...(to??from),button:'left',clickCount:1});
  }
  await resize(1280,900);
  await openOffice(fixture,canvas(1));
  const historyStart=await cursor();
  await toggleMax(false);
  const [start,end]=await until(()=>evaluate(`(() => {
    const editor=${ui('[data-window="editor"]')}?.getBoundingClientRect(), pane=${ui(pane)}?.getBoundingClientRect();
    if (!editor || !pane) return;
    const divider=[...document.querySelectorAll('.dock > .handle.right')].find(node=>{
      const rect=node.getBoundingClientRect();
      return Math.abs(rect.right-editor.left)<12 && rect.top<editor.bottom && rect.bottom>editor.top;
    });
    if (!divider) return;
    const rect=divider.getBoundingClientRect(), point={x:rect.x+rect.width/2,y:(rect.top+rect.bottom)/2};
    return document.elementFromPoint(point.x,point.y)===divider && [point,{x:point.x+pane.width-416,y:point.y}];
  })()`),'find the actual Dock divider for the PDF editor');
  await drag(start,end);
  await until(()=>evaluate(`(() => { const width=${ui(pane)}?.getBoundingClientRect().width; return width>=388 && width<=448; })()`),
    'resize the actual editor Dock to approximately 416 DIP');
  await click(reader+' '+button('适应整页'));
  assert.ok(await physical(reader+' input[aria-label="页码"]'));
  assert.ok(await physical(reader+' input[data-zoom]'));
  const selection=await until(()=>evaluate(`(() => {
    const stage=${ui(page(1))}, text=[...stage?.querySelectorAll('.pdf-text span')??[]].find(node=>node.textContent==='Payment review');
    if (!text) return;
    const range=document.createRange(); range.selectNodeContents(text);
    const rect=range.getBoundingClientRect(), y=rect.top+rect.height/2;
    const endpoints=[{x:rect.left+1,y},{x:rect.right-1,y}];
    return endpoints.every(({x,y})=>stage.contains(document.elementFromPoint(x,y))) && endpoints;
  })()`),'show the native reading text within the compact paper');
  await drag(...selection);
  await until(()=>evaluate(`getSelection().toString().includes('Payment review')`),'select actual reading text in the narrow Dock');
  await click('button.document-mode[aria-label="编辑"]');
  await until(()=>physical('button.document-mode[aria-label="只读"]:not([aria-busy])'),'keep the exit-edit control reachable');
  async function pick(tool,caption) {
    await until(()=>evaluate(`${ui(view)}?.dataset.pdfTool===${JSON.stringify(tool)}`),'switch the compact PDF canvas tool '+tool);
    const point=await until(()=>evaluate(`(() => {
      const stage=${ui(page(1))}, rect=stage?.getBoundingClientRect();
      if (!rect?.width) return;
      const x=rect.left+rect.width*94/510,y=rect.top+rect.height*145/380;
      return stage.contains(document.elementFromPoint(x,y)) && {x,y};
    })()`),'reach the same overlapping content in each narrow mode');
    await drag(point);
    await until(()=>evaluate(`${ui('.pdf-selection-status')}?.textContent===${JSON.stringify(caption)}`),'pick '+caption+' from the compact canvas');
  }
  await chooseTab('编辑');
  const verifyGroup=async (anchor,mode)=>{
    const label=await evaluate(ui(anchor)+'.getAttribute("aria-label")');
    assert.ok(label);
    await click(anchor);
    const popup='.office-group-popup[role=dialog]';
    await until(()=>evaluate('!!'+ui(popup+' .office-group-controls')+'?.offsetWidth'),'expand '+label);
    assert.equal(await evaluate(ui(popup)+'.getAttribute("aria-label")'),label);
    assert.equal(await evaluate('!!'+ui(popup+' .office-group-caption')),false);
    await shot('pdf-ribbon-'+mode);
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await until(()=>evaluate('!'+ui(popup)),'close '+label);
    console.log('PDF-UL01-009',mode,label);
  };
  await verifyGroup('.document-ribbon [data-office-group="compact"] .office-group-trigger','compact');
  await click('.document-ribbon .office-group-overflow:not([hidden])');
  await verifyGroup('[role=menu] [role=menuitem]','overflow');
  await pick('content','原生文字');
  await chooseTab('批注');
  await pick('annotation','批注');
  await chooseTab('填写并签名');
  await chooseCommand('设计字段','字段设计');
  await pick('form','表单字段');
  await click('.document-ribbon '+button('折叠功能区'));
  assert.ok(await physical('.document-ribbon '+button('展开功能区')));
  await click('.document-ribbon '+button('展开功能区'));
  assert.equal(await evaluate('!!'+ui('.document-ribbon .office-group-caption')),false);
  const size=await evaluate(`({pane:${ui(pane)}.getBoundingClientRect().width,
    row:${ui('.document-ribbon .office-ribbon-body')}.getBoundingClientRect().height})`);
  assert.ok(size.row>0 && size.row<70);
  await shot('pdf-compact-dock-416-form-and-ribbon');
  await toggleMax(true);
  assert.equal(await evaluate(`${ui('.pdf-selection-status')}?.textContent`),'表单字段');
  assert.ok(await evaluate(`${ui('.pdf-page-status')}?.textContent.startsWith('1 / 2')`));
  await chooseCommand('填写字段','现有表单');
  await until(()=>physical(widget(1,'Overlapping text field')),'keep the selected Widget usable in the expanded view');
  await click(widget(1,'Overlapping text field'));
  await until(()=>evaluate(`document.activeElement===${ui(widget(1,'Overlapping text field'))}`),'focus the actual form Widget');
  assert.equal(await cursor(),historyStart);
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  console.log('PDF-UL01-009 restored',JSON.stringify({...size,cursor:historyStart,unchanged:true}));
  console.log('Verified compact Dock reading selection, native editing, annotations, form design and restored field focus.');
}
