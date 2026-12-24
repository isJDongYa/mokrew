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
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

export const pdfCreationFixtures = [];
const canvas = '.pdf-stage[data-page="1"] canvas.pdf-page';
const button = label => `button[aria-label=${JSON.stringify(label)}]`;
const menuItem = label => `[role=menuitem][aria-label=${JSON.stringify(label)}]`;
const chooser = '.path-picker[open]';

export async function checkPdfCreationDesktop(context) {
  const { activeDocument, evaluate, hit, host, mediaFixture, passed, project,
    reopenSavedOffice, resize, savedChecklistSamples, saveDocument, shot, toggleMax, ui, until, valueOf, waitForForm } = context;
  const blank = 'desktop-new-a4.pdf';
  const converted = 'desktop-new-scan.pdf';
  const label = 'New native PDF text';
  const image = 'pdf-creation-intake.jpg';
  const imagePath = join(project,image);
  copyFileSync(join(mediaFixture,'__echoink_document_fixtures__','pdf','scan-23-images','01-intake-gray.jpg'),imagePath);
  const input = readFileSync(imagePath);
  const fileList = '.file-list';
  const openTreeMenu = async () => {
    await until(()=>evaluate(`Boolean(${ui(fileList)})`),'file tree is mounted');
    await evaluate(`${ui(fileList)}.dispatchEvent(new KeyboardEvent('keydown',{key:'F10',shiftKey:true,bubbles:true}))`);
  };
  const previews = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const fileInfo = name => execFileSync('pdfinfo',[join(project,name)],{encoding:'utf8'});
  const rendered = () => evaluate(`Boolean(${ui(canvas)}?.width > 200)`);
  const append = async () => {
    await hit('enter native PDF editing',button('编辑')+'.document-mode');
    await hit('switch to the edit tools','.document-ribbon [role=tab][aria-label="编辑"]');
    await hit('open the native text form','.document-ribbon '+button('添加文字'));
    await valueOf('.form-popover input[aria-label="文字"]',label);
    await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
    await waitForForm();
  };
  await resize(1530,960);
  await openTreeMenu();
  await hit('create a blank PDF from the shared file tree',menuItem('新建 PDF'));
  await valueOf('.form-popover input',blank.replace('.pdf',''));
  await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
  await until(async()=>{
    const notice = await evaluate(`document.querySelector('#notice')?.textContent || ''`);
    if (notice) throw new Error(notice);
    return existsSync(join(project,blank));
  },'write the native blank PDF from the Explorer');
  await until(async()=>await evaluate(`Boolean(${ui('.tab[data-active=true] .title[aria-label='+JSON.stringify(blank)+']')})`)
    && await rendered() && (await previews()).pages[0].textItems.length===0,'render the newly created blank document');
  assert.match(fileInfo(blank),/^Pages:\s+1$/m);
  assert.match(fileInfo(blank),/^Page size:\s+595\.276 x 841\.89 pts \(A4\)$/m);
  assert.deepEqual((await previews()).pages[0].textItems,[]);
  await shot('checklist-pdf-new-blank-a4');
  await toggleMax(true);
  await append();
  await saveDocument();
  await reopenSavedOffice(blank,canvas);
  assert.ok((await previews()).pages[0].textItems.some(item=>item.text===label));
  assert.match(fileInfo(blank),/^Pages:\s+1$/m);
  await shot('checklist-pdf-new-blank-native-edit-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,blank),join(savedChecklistSamples,blank));
  }
  passed('PDF-E030');
  await toggleMax(false);
  await openTreeMenu();
  await hit('start PDF creation from an image',menuItem('图像转 PDF'));
  const row = `${chooser} .path-picker-row[data-path=${JSON.stringify(imagePath)}]`;
  await hit('select the test1 scan image',row);
  await hit('confirm the selected image',chooser+' '+button('确认'));
  const compose = '.pdf-compose-dialog[open]';
  await until(()=>evaluate(`(() => { const image=${ui(compose+' .pdf-compose-paper img')}; return image?.complete && image.naturalWidth > 0 })()`),
    'decode the selected source image in the composer');
  await valueOf(compose+' input[aria-label="文件名"]',converted);
  await hit('create the real native scan PDF',compose+' '+button('生成并打开 PDF'));
  await until(()=>evaluate(`Boolean(${ui('.tab[data-active=true] .title[aria-label='+JSON.stringify(converted)+']')} && ${ui(canvas)})`),'render the generated image as a native PDF');
  await hit('enter scan PDF edit mode',button('编辑')+'.document-mode');
  await hit('save the generated PDF through the edit ribbon','.document-ribbon:not([hidden]) .office-quick-actions '+button('保存'));
  const saveAddress = chooser+' .path-picker-toolbar input';
  await until(()=>evaluate(`Boolean(${ui(saveAddress)})`),'open the generated PDF save destination chooser');
  await valueOf(saveAddress,project);
  await evaluate(`${ui(chooser+' .path-picker-toolbar')}.requestSubmit()`);
  await until(()=>evaluate(`${ui(saveAddress)}?.value===${JSON.stringify(project)} && ${ui(chooser+' .path-picker-list')}?.getAttribute('aria-busy')==='false'`),
    'select the active workspace as the save destination');
  await valueOf(chooser+' .path-picker-details input',converted);
  await hit('save the generated native PDF',chooser+' '+button('保存')+':not(:disabled)');
  await until(()=>existsSync(join(project,converted)),'save the generated scan to disk');
  assert.match(fileInfo(converted),/^Pages:\s+1$/m);
  assert.deepEqual(readFileSync(imagePath),input);
  const scanRow = `.file-row[aria-label=${JSON.stringify(converted)}]`;
  await openTreeMenu();
  await hit('refresh the file tree after saving the scan',menuItem('刷新'));
  await until(()=>evaluate(`Boolean(${ui(scanRow)})`),'saved scan shows in the tree');
  await toggleMax(true);
  await reopenSavedOffice(converted,canvas);
  assert.match((await previews()).pages[0].textItems.map(item=>item.text).join(''),/^$/u);
  const painted = await until(() => evaluate(`(() => {
    const canvas=${ui(canvas)}, pixels=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
    let count=0;
    for (let index=0;index<pixels.length;index+=16) if (pixels[index]<130) count++;
    return count;
  })()`), 'paint the reopened PDF from the saved image');
  assert.ok(painted>100);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,converted),join(savedChecklistSamples,converted));
  }
  await shot('checklist-pdf-new-image-reopened');
  passed('PDF-E031');
}
