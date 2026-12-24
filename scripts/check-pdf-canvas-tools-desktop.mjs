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

const fixture = 'pdf-01-operations-report.pdf';
const stage = '.pdf-stage[data-page="1"]:not([hidden])';
const canvas = stage + ' canvas.pdf-page';
const zoom = 'button[aria-label="区域缩放"]';
const hand = 'button[aria-label="拖动画布"]';
const inline = stage + ' .pdf-inline-text[data-pdf-text-addition] .pdf-inline-text-input';

export const pdfCanvasToolsFixtures = [fixture];

export async function checkPdfCanvasToolsDesktop({ activeDocument, call, evaluate, hit, host, openOffice, project,
  reopenSavedOffice, resize, savedChecklistSamples, saveDocument, shot, ui, until,valueOf }) {
  const source = join(project, fixture);
  const original = readFileSync(source);
  const status = async () => host.runtime.dispatch('document.status', { id:await activeDocument() });
  const native = async () => (await host.runtime.dispatch('document.preview', { id:await activeDocument(), page:1,textHitGeometry:true })).content.pages[0];
  const level = () => evaluate('Number.parseInt(' + ui('.pdf-zoom-status') + '?.textContent,10)');
  const reading = '.document-reading-controls:not([hidden]) ';
  const point = (x, y) => evaluate(`(() => {
    const page=${ui(stage)};
    const rect=page.getBoundingClientRect();
    const point={x:rect.left+rect.width*${x},y:rect.top+rect.height*${y}};
    if(!page.contains(document.elementFromPoint(point.x,point.y))) throw new Error('The document page does not receive the pointer');
    return point;
  })()`);
  const pointer = (type, at) => call('Input.dispatchMouseEvent', type === 'mouseMoved'
    ? { type, ...at, buttons:1 } : { type, ...at, button:'left', buttons:type === 'mousePressed' ? 1 : 0, clickCount:1 });
  const key = async (key, code, windowsVirtualKeyCode) => {
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code,windowsVirtualKeyCode});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code,windowsVirtualKeyCode});
  };
  const pressed = (selector, state) => until(() => evaluate(ui(selector) + '?.getAttribute("aria-pressed") === ' + JSON.stringify(String(state))), 'PDF tool state changes');
  const draw = async (from,to) => {
    await pointer('mousePressed',from);
    await pointer('mouseMoved',to);
    await until(() => evaluate('Boolean(' + ui(stage + ' .pdf-annotation-sketch[data-area="true"]') + ')'), 'a temporary page rectangle follows the real pointer');
  };
  await resize(1490, 955);
  await openOffice(fixture,canvas);
  await hit('fit the PDF page before regional zoom',reading+'button[aria-label="适应整页"]');
  const initial = await level();
  const before = await status();
  await hit('start the previous hand tool',reading+hand);
  await hit('activate regional zoom',reading+zoom);
  await pressed(reading+zoom,true);
  const start = await point(.18,.18);
  const end = await point(.39,.39);
  await draw(start,end);
  await key('Escape','Escape',27);
  await pointer('mouseReleased',end);
  await pressed(reading+zoom,false);
  await pressed(reading+hand,true);
  assert.equal(await level(),initial);
  await hit('reopen the regional zoom tool',reading+zoom);
  await draw(start,end);
  await shot('pdf-region-zoom-dragging');
  await pointer('mouseReleased',end);
  await until(async () => await level() > initial + 20, 'zoom into the selected on-page measurements');
  await pressed(reading+zoom,false);
  assert.equal((await status()).cursor,before.cursor);
  assert.deepEqual(readFileSync(source),original);
  await shot('pdf-region-zoom-result');

  await hit('fit the page before placement',reading+'button[aria-label="适应整页"]');
  await hit('edit the PDF body','button.document-mode[aria-label="编辑"]');
  await hit('show native reading and boundary controls','.document-ribbon [role="tab"][aria-label="开始"]');
  const boundaries = '.document-ribbon button[aria-label="显示文字边界"]';
  await hit('show editable native text boundaries',boundaries);
  await pressed(boundaries,true);
  const candidate = stage + ' [data-pdf-inline-text-target]';
  await until(() => evaluate('getComputedStyle(' + ui(candidate) + ').outlineStyle === "dashed"'), 'the native candidate uses a dashed outline');
  const hovering = await evaluate(`(() => {
    const candidate=${ui(candidate)};
    candidate.scrollIntoView({block:'center',inline:'nearest'});
    const rect=candidate.getBoundingClientRect();
    return {x:rect.left+Math.min(6,rect.width/2),y:rect.top+rect.height/2};
  })()`);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...hovering});
  await until(() => evaluate('getComputedStyle(' + ui(candidate) + ').outlineStyle === "solid"'), 'hover temporarily uses a solid outline');
  assert.equal((await status()).cursor,before.cursor);
  await hit('hide the candidate boundaries',boundaries);
  await pressed(boundaries,false);
  await shot('pdf-text-boundary-toggle');
  await hit('show the PDF native text commands','.document-ribbon [role="tab"][aria-label="编辑"]');
  const place = '.document-ribbon button[aria-label="在页上添加文字"]';
  await hit('arm native PDF text placement',place);
  const click = await point(.18,.79);
  await pointer('mousePressed',click);
  await pointer('mouseReleased',click);
  await until(() => evaluate('document.activeElement === ' + ui(inline)), 'clicking the page opens an empty native text input');
  await key('Escape','Escape',27);
  await until(() => evaluate('!' + ui(inline)), 'cancel the blank text placement');
  assert.equal((await status()).cursor,before.cursor);

  await hit('start a new native PDF text box',place);
  const box = [await point(.42,.75), await point(.78,.82)];
  await draw(...box);
  await pointer('mouseReleased',box[1]);
  await until(() => evaluate('document.activeElement === ' + ui(inline)), 'the text input uses the drawn rectangle');
  assert.match(await evaluate(ui('.pdf-inline-text-dimensions')+'?.textContent'),/\d+(?:\.\d+)? × [1-9]\d+(?:\.\d+)? pt/u);
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:' ',code:'Space',windowsVirtualKeyCode:32,text:' ',unmodifiedText:' '});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:' ',code:'Space',windowsVirtualKeyCode:32});
  assert.equal(await evaluate(ui(inline)+'.value'),' ');
  assert.equal(await evaluate('Boolean('+ui('.pdf-document[data-pdf-pan]')+')'),false);
  await key('Backspace','Backspace',8);
  const replacement = 'Placed native text';
  const complete=replacement+'\nHere is line two';
  await call('Input.insertText',{text:complete});
  await until(() => evaluate('Boolean(' + ui(stage + ' canvas.pdf-inline-page-preview') + ')'), 'the real PDF renderer projects the addition');
  assert.equal((await status()).cursor,before.cursor);
  await shot('pdf-page-text-placement');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,modifiers:process.platform==='darwin'?4:2});
  const text = await until(async () => (await native()).textItems.find(run=>run.text===replacement), 'commit the native text at the drawn location');
  const page = await native();
  const drawn=page.textBlocks.find(item=>item.text===complete);
  assert.ok(drawn?.hasExplicitWidth && drawn.hasExplicitHeight);
  assert.ok(Math.abs(drawn.bounds[2]-drawn.bounds[0]-page.width*.36)<2);
  assert.ok(Math.abs(drawn.bounds[3]-drawn.bounds[1]-page.height*.07)<2);
  assert.ok(Math.abs(text.x - page.width * .42) < 1);
  assert.ok(Math.abs(text.y - (page.height * .25 - 12)) < 1);
  assert.equal((await status()).cursor,before.cursor+1);
  assert.equal(page.annotations.some(annotation=>annotation.contents===replacement),false);
  await hit('undo the native addition','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async () => !(await native()).textItems.some(run=>run.text===replacement), 'remove the native addition with undo');
  await hit('redo the native addition','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async () => (await native()).textItems.some(run=>run.text===replacement), 'redo the native text at the same position');
  await until(()=>evaluate(`[...document.querySelectorAll('${stage} [data-office-pdf-text]')].some(item=>item.textContent===${JSON.stringify(replacement)})`),
    'remount the redone native text before opening view settings');
  const contentTab='.document-ribbon [role=tab][aria-label="编辑"]';
  await hit('open the new PDF text-box geometry controls',contentTab);
  await hit('choose units for the visible text dimensions','.document-ribbon button[aria-label="尺寸与对齐设置"]:enabled');
  await valueOf('.form-popover select[aria-label="尺寸单位"]','mm');
  await hit('apply millimetres for this editing view','.form-popover button[type=submit]:enabled');
  await until(()=>evaluate('!'+ui('.form-popover')),'use the selected unit on the real PDF editing surface');
  const picked=await until(()=>evaluate(`(() => {
    const span=[...document.querySelectorAll('${stage} [data-office-pdf-text]')].find(item=>item.textContent===${JSON.stringify(replacement)});
    if(!span?.firstChild)return;span.scrollIntoView({block:'nearest',inline:'nearest'});
    const range=document.createRange();range.setStart(span.firstChild,1);range.setEnd(span.firstChild,2);
    const b=range.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    if(span.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'hit the newly written native text block');
  await pointer('mousePressed',picked);await pointer('mouseReleased',picked);
  const edge=await until(()=>evaluate(`(() => {
    const grip=${ui('.pdf-text-block-transform [data-pdf-text-block-handle="end"]')},b=grip?.getBoundingClientRect();if(!b?.width)return;
    const x=b.left+b.width/2,y=b.top+b.height/2;if(grip===document.elementFromPoint(x,y))return {x,y};
  })()`),'show the resize handle on the newly created native text block');
  const wider={x:edge.x+42,y:edge.y};
  await pointer('mousePressed',edge);await pointer('mouseMoved',wider);
  const hint=await until(()=>evaluate(`(() => {const content=${ui('.pdf-text-block-transform .pdf-image-angle:not([hidden])')}?.textContent;
    return content?.endsWith(' mm') && content;})()`),
    'show the effective box width and height in the selected unit during resize');
  assert.match(hint,/\d+(?:\.\d+)? × \d+(?:\.\d+)? mm$/u);
  await shot('pdf-new-native-text-block-geometry-in-millimetres');
  await pointer('mouseReleased',wider);
  const block=()=>native().then(page=>page.textBlocks?.find(item=>item.text===complete));
  const sized=await until(async()=>{const value=await block();return value?.bounds[2]>drawn.bounds[2]+1 && value},'commit the effective width of the newly placed text box').catch(async error=>{
    await shot('pdf-new-text-width-write-diagnostic');
    throw new Error(error.message+' '+JSON.stringify({cursor:(await status()).cursor,blocks:(await native()).textBlocks?.filter(item=>item.text.includes('Placed')),
      notice:await evaluate(ui('#notice')+'?.textContent'),frame:await evaluate(ui('.pdf-text-block-transform')+'?.dataset.pdfTextBlockDragging')}),{cause:error});
  });
  assert.equal((await native()).textItems.find(run=>run.text===replacement).x,text.x);
  await hit('undo the native width change','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>(await block())?.bounds[2]===drawn.bounds[2],'undo only the latest native geometry revision');
  await hit('redo the native width change','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> (await block())?.bounds[2]===sized.bounds[2],'redo the same text-box width');
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-placed-native-text.pdf'));
  await reopenSavedOffice(fixture,canvas);
  assert.equal((await native()).textItems.find(run=>run.text===replacement).x,text.x);
  assert.equal(await evaluate('Boolean(document.querySelector(".pdf-document[data-pdf-text-boundaries], [data-pdf-inline-text-target]"))'),false);
  await hit('inspect the reopened native text-box structure','button.document-mode[aria-label="编辑"]');
  const persisted=await until(block,'read the resized native text block after closing and reopening the document');
  assert.deepEqual(persisted.bounds,sized.bounds);
  console.log('Verified regional zoom, view-only cancellation, native text placement, undo and redo, and saved-file reopen.');
}
