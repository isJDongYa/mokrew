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

const clipped='pdf-29-shared-image-and-soft-mask.pdf';
const shared='pdf-57-canal-shared-image-occurrences.pdf';
export const pdfObjectClippingFixtures=[clipped,shared];

export async function checkPdfObjectClippingDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf,waitForForm}) {
  const stage=page=>'.pdf-stage[data-page="'+page+'"]:not([hidden])';
  const canvas=page=>stage(page)+' canvas.pdf-page';
  const tab=caption=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(caption)+']';
  const button=caption=>'button[aria-label='+JSON.stringify(caption)+']';
  const ribbon=caption=>'.document-ribbon '+button(caption)+':enabled';
  const panel='.pdf-object-panel';
  const overlay='.pdf-object-clip-overlay';
  const pageValue='.document-reading-controls input[aria-label="页码"]';
  const data=async page=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page,textHitGeometry:true})).content.pages[0];
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  async function clickAt(page,x,y) {
    const at=await until(()=>evaluate('(() => {const page='+ui(stage(page))+';if(!page?.querySelector("canvas"))return;'
      +'const b=page.getBoundingClientRect(),x=b.left+b.width*'+x+',y=b.top+b.height*'+y+';'
      +'return page.contains(document.elementFromPoint(x,y)) && {x,y};})()'),'locate the exact PDF content point');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',clickCount:1});
  }
  const submit=async()=>{
    await hit('confirm the native PDF object property','.form-popover button[type=submit]');
    await waitForForm();
  };
  await resize(1680,1090);
  await openOffice(clipped,canvas(1));
  await hit('fit the source page','button[aria-label="适应整页"]');
  await valueOf(pageValue,'2');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith("2 / 5")'),'navigate to the source rotated page');
  await hit('edit the clipped native image','button.document-mode[aria-label="编辑"]');
  await hit('turn on content editing',tab('编辑'));
  const image=(await data(2)).images.find(item=>item.name==='Excerpt');
  assert.equal(image.hitClips.length,1);
  assert.equal(image.hitClips[0].rule,'nonzero');
  const unit=await data(2);
  assert.equal(unit.rotation,90);
  await clickAt(2,(480-48)/703,(150-21)/567);
  assert.equal(await evaluate('Boolean('+ui(stage(2)+' .pdf-image-transform')+')'),false);
  assert.ok(!await evaluate(ui('.pdf-selection-status')+'?.textContent.includes("图片")'));
  assert.equal((await status()).cursor,0);
  await clickAt(2,(480-48)/703,(380-21)/567);
  await until(()=>evaluate(ui('.pdf-selection-status')+'?.textContent.includes("图片")'),'select the actual visible part of the native image');
  await hit('open the PDF page object list',ribbon('页面对象'));
  await until(()=>evaluate(ui(panel+' .pdf-object-row[aria-current=true]')+'?.textContent.includes("Excerpt")'),
    'show the active image occurrence in the object list');
  await hit('show the actual clip and both bounds',panel+' '+button('显示裁切边界')+':enabled');
  const witness=await until(()=>evaluate('(() => {const svg='+ui(stage(2)+' '+overlay)+';if(!svg)return;'
    +'const original=svg.querySelector("[data-kind=original]"),visible=svg.querySelector("[data-kind=visible]");'
    +'return [Number(original.getAttribute("width"))*Number(original.getAttribute("height")),'
    +'Number(visible.getAttribute("width"))*Number(visible.getAttribute("height")),svg.querySelectorAll("path[data-kind=clip]").length];})()'),
    'paint the original image frame and the actual rotated clipping path');
  assert.ok(witness[0]>witness[1]*1.7);
  assert.equal(witness[2],1);
  await shot('pdf-object-original-visible-and-clipping-path');
  await hit('hide the temporary native clip outlines',panel+' '+button('显示裁切边界')+'[aria-pressed=true]');
  await until(()=>evaluate('!'+ui(overlay)),'clear the inspection-only outlines');
  assert.equal((await status()).cursor,0);
  await toggleMax(false);

  await openOffice(shared,canvas(1));
  await hit('fit the shared-resource page','button[aria-label="适应整页"]');
  if (await evaluate('Boolean('+ui('button.document-mode[aria-label="编辑"]')+')')) {
    await hit('enter the new PDF edit session','button.document-mode[aria-label="编辑"]');
  }
  await hit('select PDF content tools',tab('编辑'));
  await hit('show the two actual shared image instances',ribbon('页面对象'));
  const initial=(await data(1)).images;
  assert.equal(initial[0].resourceId,initial[1].resourceId);
  assert.notEqual(initial[0].occurrenceId,initial[1].occurrenceId);
  const second=panel+' .pdf-object-row[aria-label="Shared · 2"]';
  const locate=()=>hit('select just the second image occurrence',second);
  await locate();
  await until(()=>evaluate(ui(second)+'?.getAttribute("aria-current")==="true" && '+ui(second)+'?.textContent.includes("2 个实例")'),
    'identify the selected instance and the resource sharing in the object list');
  await shot('pdf-shared-image-resource-occurrence-list');
  await hit('open the selected image format controls',tab('图片格式'));
  await hit('change only the selected image crop',ribbon('裁切图片'));
  await valueOf('.form-popover input[aria-label="左侧 (%)"]','12');
  await submit();
  await until(async()=>Math.abs((await data(1)).images[1].editableCrop?.left-.12)<.001,'write crop geometry only to the selected occurrence');
  assert.equal((await status()).cursor,1);
  await locate();
  await hit('show the selected image geometry',tab('图片格式'));
  await hit('set the native image size',ribbon('图片位置与尺寸'));
  await valueOf('.form-popover input[aria-label="宽度"]','135');
  await submit();
  await until(async()=>Math.abs((await data(1)).images[1].editablePlacement.width-135)<.01,'write the image dimensions in its own transaction');
  assert.equal((await status()).cursor,2);
  assert.deepEqual((await data(1)).images[0].transform,initial[0].transform);
  const history=(label)=>hit(label,'.office-quick-actions '+button(label)+':enabled');
  await history('撤销');
  await until(async()=> (await data(1)).images[1].editablePlacement.width===100,'undo only the size change');
  assert.ok(Math.abs((await data(1)).images[1].editableCrop?.left-.12)<.001);
  await history('撤销');
  await until(async()=> !((await data(1)).images[1].editableCrop?.left),'undo the independent crop');
  await history('重做');
  await until(async()=>Math.abs((await data(1)).images[1].editableCrop?.left-.12)<.001,'redo only the crop');
  await history('重做');
  await until(async()=> (await data(1)).images[1].editablePlacement.width===135,'redo the chosen size change');
  const original=readFileSync(join(project,shared));
  await saveDocument();
  assert.deepEqual(readFileSync(join(project,shared)).subarray(0,original.length),original);
  if (savedChecklistSamples) copyFileSync(join(project,shared),join(savedChecklistSamples,'pdf-shared-image-crop-and-size-reopened.pdf'));
  await reopenSavedOffice(shared,canvas(1));
  const result=(await data(1)).images;
  assert.deepEqual(result[0].transform,initial[0].transform);
  assert.equal(result[1].editablePlacement.width,135);
  assert.ok(Math.abs(result[1].editableCrop.left-.12)<.001);
  await shot('pdf-shared-image-distinct-instance-reopened');
  console.log('Verified native geometric clipping, selection outlines, shared image occurrence location, independent crop and sizing, undo/redo and reopened file.');
}
