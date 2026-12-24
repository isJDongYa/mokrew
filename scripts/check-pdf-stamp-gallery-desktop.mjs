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

const fixture = 'pdf-ui-overlap-routing-20261210.pdf';
export const pdfStampGalleryFixtures = [fixture];

export async function checkPdfStampGalleryDesktop({activeDocument,call,host,evaluate,hit,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf}) {
  const stage = '.pdf-stage[data-page="1"]:not([hidden])';
  const canvas = stage + ' canvas.pdf-page';
  const gallery = '.pdf-stamp-gallery';
  const ghost = stage + ' .pdf-stamp-ghost';
  const open = () => hit('open the native PDF stamp gallery','.document-ribbon button[aria-label="图章库"]:enabled');
  const place = () => hit('arm the selected standard stamp for page placement',gallery+' button[aria-label="在页上放置图章"]:enabled');
  const source=join(project,fixture);
  const original=readFileSync(source);
  const stamp=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].annotations
    .find(item=>item.subtype==='Stamp' && item.contents==='Acceptance stamp metadata');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const send=(type,at,modifiers=0)=>call('Input.dispatchMouseEvent',{type,...at,
    ...(type==='mouseMoved'?{}:{button:'left',clickCount:1}),buttons:type==='mousePressed'?1:0,modifiers});
  const point=(x,y)=>until(()=>evaluate(`(() => {
    const stage=${ui(stage)};
    if (!stage?.querySelector('canvas')) return;
    const box=stage.getBoundingClientRect(),x=box.left+box.width*${x}/510,y=box.top+box.height*(1-${y}/380);
    return stage.contains(document.elementFromPoint(x,y)) && {x,y};
  })()`),'locate an unobscured point on the PDF page');
  const undo=()=>hit('undo the last native stamp transaction','.office-quick-actions button[aria-label="撤销"]:enabled');
  const redo=()=>hit('redo the last native stamp transaction','.office-quick-actions button[aria-label="重做"]:enabled');
  await resize(1500,975);
  await openOffice(fixture,canvas);
  await hit('fit the original page','button[aria-label="适应整页"]');
  await hit('edit the actual PDF','button.document-mode[aria-label="编辑"]');
  await hit('open the comment ribbon','.document-ribbon [role=tab][aria-label="批注"]');
  await open();
  const previewSizes=await evaluate(`Array.from(document.querySelectorAll('.pdf-stamp-choice .pdf-stamp-sample'),node=>node.offsetHeight)`);
  assert.equal(previewSizes.length,27);
  assert.ok(previewSizes.every(value=>value===previewSizes[0] && value>20),JSON.stringify(previewSizes));
  const scroller=gallery+' .pdf-stamp-list',over=gallery+' [data-pdf-stamp="NotApproved"]';
  const hovered=await until(()=>evaluate(`(() => {const item=${ui(over)},b=item?.getBoundingClientRect();if(!b?.width)return;
    const x=b.left+b.width/2,y=b.top+b.height/2;return item.contains(document.elementFromPoint(x,y)) && {x,y};})()`),
    'reach a different visual stamp option before choosing it');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...hovered});
  await until(()=>evaluate(ui(over)+'?.matches(":hover") && '+ui(over)+'?.getAttribute("aria-pressed")==="false"'),
    'hover a visual sample while keeping the current selection on a different stamp');
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...hovered,deltaX:0,deltaY:250});
  await until(()=>evaluate(ui(scroller)+'?.scrollTop>50'),'scroll the built-in artwork independently inside the fixed-height gallery');
  assert.equal((await status()).cursor,0);
  await shot('pdf-stamp-gallery-scroll-and-transient-hover');
  await until(()=>evaluate(`Boolean(${ui('.pdf-stamp-choice[data-pdf-stamp="Approved"][aria-pressed="true"]')})`),'show the selected stamp even before filtering');
  await evaluate(`(() => {
    const search=${ui(gallery+' input[type=search]')};
    search.value='TOP';search.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  await valueOf(gallery+' select[aria-label="图章分类"]','access');
  const topSecret='.pdf-stamp-choice[data-pdf-stamp="TopSecret"]:not([hidden])';
  await hit('select Top Secret in the disclosure category',topSecret);
  assert.equal(await evaluate('document.querySelectorAll(".pdf-stamp-choice:not([hidden])").length'),1);
  assert.equal(await evaluate(ui(topSecret)+'.getAttribute("aria-pressed")'),'true');
  assert.equal((await status()).cursor,0);
  await shot('pdf-filtered-native-stamp-gallery');
  await place();
  await send('mouseMoved',await point(252,136));
  await until(()=>evaluate(`${ui(ghost)}?.textContent==='TOP SECRET'`),'show a standard stamp ghost before placing anything');
  const first=await evaluate(ui(ghost)+'.style.left');
  await send('mouseMoved',await point(274,141));
  await until(()=>evaluate(`${ui(ghost)}?.style.left!==${JSON.stringify(first)} && Boolean(${ui(ghost)})`),'move the temporary stamp with the actual cursor');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(ghost)+' && !'+ui('.pdf-document[data-pdf-drawing]')),'cancel the stamp placement and clear its overlay');
  await until(()=>evaluate(`(async()=>{
    await new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(done)));
    return !${ui('.office-group-popup')} && !${ui(gallery)};
  })()`),'cancel the gallery without leaving an obsolete folded group behind');
  assert.equal((await status()).cursor,0);
  await open();
  await until(()=>evaluate(`Boolean(${ui('.pdf-stamp-choice[data-pdf-stamp="TopSecret"][aria-pressed="true"]')})`),'remember the selected standard style');
  await valueOf(gallery+' input[aria-label="作者"]','PDF Desk');
  await valueOf(gallery+' input[aria-label="说明"]','Acceptance stamp metadata');
  const selectedTime=await evaluate(ui(gallery+' time')+'.dateTime');
  await place();
  const drop=await point(252,136);
  await send('mouseMoved',drop);
  await shot('pdf-native-stamp-placement-ghost');
  await send('mousePressed',drop);
  await send('mouseReleased',drop);
  const originalStamp=await until(stamp,'write the standard stamp appearance and metadata');
  assert.equal(originalStamp.iconName,'TopSecret');
  assert.equal(originalStamp.title,'PDF Desk');
  assert.equal(originalStamp.createdAt,'D:'+selectedTime.slice(0,19).replace(/[-:T]/gu,'')+"+00'00'");
  assert.equal(originalStamp.modifiedAt,originalStamp.createdAt);
  assert.equal(originalStamp.reviewDate.epochMs,Math.floor(Date.parse(selectedTime)/1000)*1000);
  assert.ok(originalStamp.rect.every((value,index)=>Math.abs(value-[252,136,402,176][index])<.15));
  assert.equal((await status()).cursor,1);
  const frame=stage+' .pdf-annotation-transform[data-pdf-stamp]';
  const right=frame+' button[data-pdf-image-corner="1,0.5"]';
  await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(frame+' button')}).length===8 && !${ui(ghost)}`),'select the persisted stamp with eight handles');
  const grip=await until(()=>evaluate(`(() => {
    const item=${ui(right)}; if (!item) return;
    const box=item.getBoundingClientRect(),x=box.left+box.width/2,y=box.top+box.height/2;
    return item.contains(document.elementFromPoint(x,y)) && {x,y};
  })()`),'locate the stamp right edge grip');
  await send('mousePressed',grip);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:grip.x+28,y:grip.y,button:'left',buttons:1});
  await until(()=>evaluate(`Boolean(${ui(frame+'[data-pdf-image-dragging]')})`),'show the resize without modifying the stamp dictionary');
  await send('mouseReleased',{...grip,x:grip.x+28});
  const sized=await until(async()=>{
    const entry=await stamp();
    return entry?.rect[2]>originalStamp.rect[2]+8 && entry;
  },'write resized stamp bounds without changing its dates and style');
  assert.deepEqual([sized.iconName,sized.title,sized.createdAt],[originalStamp.iconName,originalStamp.title,originalStamp.createdAt]);
  await undo();
  await until(async()=>JSON.stringify((await stamp())?.rect)===JSON.stringify(originalStamp.rect),'restore the original stamp box');
  await redo();
  await until(async()=>JSON.stringify((await stamp())?.rect)===JSON.stringify(sized.rect),'restore the resized stamp box');
  assert.deepEqual(readFileSync(source),original);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-stamp-gallery-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  const reopened=await stamp();
  assert.deepEqual([reopened.rect,reopened.iconName,reopened.title,reopened.createdAt],
    [sized.rect,sized.iconName,sized.title,sized.createdAt]);
  await shot('pdf-native-stamp-gallery-saved-reopened');
  console.log('Verified fixed-size standard stamp previews, search, filter, point ghost, cancellation, metadata, resize, history and reopened native stamp.');
}
