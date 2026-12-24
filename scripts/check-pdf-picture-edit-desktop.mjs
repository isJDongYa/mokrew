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
import {exposePdfRibbonCommand} from './check-pdf-local-desktop.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const pdf = 'pdf-57-canal-shared-image-occurrences.pdf';
const replacement = 'picture-57-emerald-plum.png';
const addition = 'picture-57-clearwater.png';
export const pdfPictureEditFixtures = [pdf,replacement,addition];
const ribbon = '.document-ribbon:not([hidden])';
const btn = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const canvas = page => `.pdf-stage[data-page="${page}"]:not([hidden]) canvas.pdf-page`;
const blue = [19,93,195], orange = [237,142,52], green = [45,157,87], plum = [155,36,143], clear = [98,202,232];

const nestedFile='pdf-core-mokrew-k132-nested-shared-20261214-4b9f.pdf';
export const pdfNestedImageFixtures=[nestedFile,replacement];
export const checkPdfNestedImageDesktop=context=>exercisePictureEdit(context,nestedFile,true);
export const checkPdfPictureEditDesktop=context=>exercisePictureEdit(context,pdf,false);

async function exercisePictureEdit(context,pdf,nested) {
  const width=nested?360:520,height=nested?240:370;
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed, hit,
    valueOf, resize, project, savedChecklistSamples, ui, waitForForm, call } = context;
  const path = join(project,pdf);
  const before = readFileSync(path);
  const native = async page => (await host.runtime.dispatch('document.preview',{ id:await activeDocument(), page })).content.pages[0];
  const position = (page,x,y) => evaluate(`(() => {
    const area = ${ui(canvas(page))}?.getBoundingClientRect();
    return area && { x: area.left + area.width * ${x/width}, y: area.top + area.height * ${1-y/height} };
  })()`);
  const clickPoint = async (page,x,y) => {
    const where = await until(() => position(page,x,y), 'render the paper for actual image selection');
    await until(() => evaluate(`Boolean(document.elementFromPoint(${where.x},${where.y})?.closest('.pdf-stage[data-page="${page}"]'))`),
      'the physical paper receives the pointer');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...where});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...where,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...where,button:'left',buttons:0,clickCount:1});
  };
  const sample = (page,x,y) => evaluate(`(() => {
    const node = ${ui(canvas(page))};
    if (!node?.width || !node.height) return;
    const value = node.getContext('2d').getImageData(Math.floor(node.width * ${x/width}),Math.floor(node.height * ${1-y/height}),1,1).data;
    return [value[0],value[1],value[2]].map(n => Math.round((n * value[3] + 255*(255-value[3]))/255));
  })()`);
  const color = (page,x,y,wanted) => until(async () => {
    const found = await sample(page,x,y);
    return found?.every((value,index) => Math.abs(value-wanted[index])<9) && found;
  },`verify rendered pixel ${page}:${x},${y} ${wanted.join(',')}`);
  const tab = name => hit(name,ribbon + ' [role=tab][aria-label=' + JSON.stringify(name) + ']');
  const pickImage = async (x,y) => {
    await until(async () => {
      await clickPoint(1,x,y);
      return evaluate(ui('.pdf-selection-status:not([hidden])') + '?.textContent === "图片"');
    }, 'select the specific painted native image occurrence');
    await tab('图片格式');
    await until(() => evaluate(ui('.pdf-selection-status:not([hidden])') + '?.textContent === "图片"'),'show the current native image selection type');
  };
  const action = (caption) => hit(caption,ribbon + ' ' + btn(caption) + ':not(:disabled)');
  const imageActions = disabled => until(() => evaluate(`(() => {
    const controls = ['替换图片', '删除选中图片'].map(label =>
      document.querySelector(${JSON.stringify(ribbon)} + ' button[aria-label="' + label + '"]'));
    return controls.every(control => control?.disabled === ${disabled});
  })()`), disabled ? 'disable image commands without an image selection' : 'enable image commands for the selected image');
  const choose = async filename => {
    const picker = '.path-picker[open]';
    await hit(filename,picker + ' .path-picker-row[data-path=' + JSON.stringify(join(project,filename)) + ']');
    await hit('confirm the local image',picker + ' '+btn('确认')+':not(:disabled)');
    await until(() => evaluate('!' + ui(picker)), 'finish the local image selection');
  };
  const editForm = async (label,inputs) => {
    await action(label);
    for (const [caption,v] of inputs) await valueOf('.form-popover input[aria-label=' + JSON.stringify(caption) + ']',String(v));
    await evaluate(ui('.form-popover form')+'.requestSubmit()');
    await waitForForm();
  };
  const imageAt = (snap,x) => snap.images.find(image => Math.abs(image.editablePlacement?.x-x) < 1);
  await resize(1460,980);
  await openOffice(pdf,canvas(1));
  const reader = '.document-reading-controls:not([hidden])';
  await hit('fit the entire first plate',reader + ' ' + btn('适应整页'));
  if (nested) {
    const red=[255,0,0],white=[255,255,255];
    await color(1,200,120,red);
    await hit('enter editing mode','button.document-mode[aria-label="编辑"]');
    await tab('编辑');
    await clickPoint(1,249,120);
    await until(()=>evaluate(ui('.pdf-selection-status:not([hidden])')+'?.textContent !== "图片"'),'the clipped area cannot select the image');
    await pickImage(200,120);
    const id=await activeDocument();
    const get=()=>host.runtime.dispatch('document.status',{id});
    const initial=await get();
    const refs=async page=>(await native(page)).images.map(i=>i.resourceId.split(':').slice(1,3).join(' '));
    assert.deepEqual(await refs(1),['7 0','7 0','8 0']);
    await action('替换图片');
    await choose(replacement);
    const apply='.pdf-image-replacement[open] button[aria-label="应用图片替换"]:enabled';
    await until(()=>evaluate('Boolean('+ui(apply)+')'),'preview through the selected nested invocation');
    assert.deepEqual(await get(),initial);
    assert.deepEqual(readFileSync(path),before);
    await shot('nested-replacement-preview');
    await hit('confirm the selected nested image replacement',apply);
    await until(async()=>(await get()).revision>initial.revision,'one committed AST transaction');
    const verify=async()=>{
      await color(1,200,120,green);
      await color(1,240,120,plum);
      await color(1,50,120,red);
      await color(1,249,120,white);
      await color(1,20,20,[0,255,0]);
      assert.deepEqual(await refs(2),['7 0']);
    };
    await verify();
    const changed=await refs(1);
    assert.notEqual(changed[1],'7 0');
    assert.deepEqual([changed[0],changed[2]],['7 0','8 0']);
    await hit('undo nested image replacement','.office-quick-actions '+btn('撤销')+':enabled');
    await color(1,200,120,red);
    assert.deepEqual(await refs(1),['7 0','7 0','8 0']);
    await hit('redo nested image replacement','.office-quick-actions '+btn('重做')+':enabled');
    await verify();
    await saveDocument();
    assert.deepEqual(readFileSync(path).subarray(0,before.length),before);
    await reopenSavedOffice(pdf,canvas(1));
    await verify();
    assert.deepEqual(await refs(1),changed);
    await shot('nested-replacement-reopened');
    if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'nested-reopened.pdf'));
    passed('PDF-K-005 PDF-K-064 PDF-K-132');
    return;
  }
  await color(1,70,210,blue);
  await color(1,270,210,blue);
  await hit('enter PDF editing','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate(`Boolean(document.querySelector('.pdf-stage[data-page="1"] .pdf-text [data-office-pdf-text]'))`), 'mount the editable paper before clicking an image');
  await tab('编辑');
  await imageActions(true);
  await pickImage(280,208);
  await tab('编辑');
  await imageActions(false);
  await shot('checklist-pdf-image-actions-enabled');
  await clickPoint(1,347,42);
  await imageActions(true);
  await shot('checklist-pdf-image-actions-disabled');
  passed('PDF-U011');
  await pickImage(280,208);
  const clickedImage = await position(1,280,208);
  await until(() => evaluate(`(() => {
    const outline = ${ui('.pdf-stage[data-page="1"] .pdf-image-transform polygon')}?.getBoundingClientRect();
    return outline && outline.left < ${clickedImage.x} && outline.right > ${clickedImage.x}
      && outline.top < ${clickedImage.y} && outline.bottom > ${clickedImage.y};
  })()`), 'draw the selection frame over the specifically clicked occurrence of the shared image');
  const id = await activeDocument();
  const initialRevision = (await host.runtime.dispatch('document.status',{id})).revision;
  await action('替换图片');
  await choose(replacement);
  await hit('apply the rendered replacement while preserving the current size',
    '.pdf-image-replacement[open] button[aria-label="应用图片替换"]:enabled');
  try {
    await until(async () => (await host.runtime.dispatch('document.status',{id})).revision > initialRevision,
      'the selected image replacement reaches a new native document revision');
    await color(1,270,210,green);
  } catch (cause) {
    await shot('checklist-pdf-image-replacement-failure');
    const state = await host.runtime.dispatch('document.status',{id});
    const feedback = await evaluate(`[...document.querySelectorAll('[role=alert], .toast')].map(node => node.textContent)`);
    throw new Error(`Image replacement revision ${initialRevision} → ${state.revision}, pixel ${await sample(1,270,210)}, feedback ${JSON.stringify(feedback)}`, {cause});
  }
  await color(1,335,210,plum);
  await color(1,70,210,blue);
  await pickImage(286,208);
  await editForm('裁切图片',[['左侧 (%)',25]]);
  await color(1,258,210,[255,255,255]);
  await color(1,278,210,green);
  await pickImage(90,208);
  await action('水平翻转图片');
  await color(1,70,210,orange);
  await color(1,135,210,blue);
  await pickImage(90,208);
  await action('逆时针旋转图片');
  await until(async () => imageAt(await native(1),50)?.editablePlacement.rotation === 90,'write a new rotation in the native content CTM');
  await pickImage(100,210);
  await editForm('图片位置与尺寸',[['X',64],['Y',100]]);
  await until(async () => imageAt(await native(1),64)?.editablePlacement.y === 100,'move just the isolated image occurrence');

  await tab('编辑');
  await clickPoint(1,347,42);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  await until(() => evaluate('!'+ui('.pdf-selection-status:not([hidden])')),'update the insertion location from the first blank point');
  const insertAction=async label=>{
    await tab('编辑');
    await hit(label,await exposePdfRibbonCommand(context,label));
  };
  await insertAction('添加图片');
  await choose(addition);
  await color(1,365,75,clear);
  await tab('编辑');
  const ghost='.pdf-stage[data-page="1"] .pdf-image-placement-ghost';
  const place=async()=>{
    await insertAction('在页上放置图片');
    await choose(addition);
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="image-point"'),'arm the file-backed image placement');
    const point=await until(()=>position(1,348,344),'reach the native point for the image');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
    await until(()=>evaluate(`${ui(ghost)}?.naturalWidth===80 && ${ui(ghost)}?.getBoundingClientRect().width>0`),'paint the actual image ghost without editing the page');
    return point;
  };
  const revisionBeforePlacement=(await host.runtime.dispatch('document.status',{id})).revision;
  await place();
  const draftRatio=await evaluate(`(() => {const box=${ui(ghost)}.getBoundingClientRect();return box.width/box.height;})()`);
  assert.ok(Math.abs(draftRatio-1.6)<.005);
  await shot('checklist-pdf-57-place-image-ghost');
  await call('Input.dispatchKeyEvent',{type:'keyDown',code:'Escape',key:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchKeyEvent',{type:'keyUp',code:'Escape',key:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(ghost)),'cancel clears the ghost without writing an image');
  assert.equal((await host.runtime.dispatch('document.status',{id})).revision,revisionBeforePlacement);
  const destination=await place();
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...destination,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...destination,button:'left',clickCount:1});
  await color(1,370,275,clear);
  const placed=await until(async()=> (await native(1)).images.find(item=>Math.abs(item.editablePlacement?.x-340)<.3
    && Math.abs(item.editablePlacement?.y-231.5)<.3),'commit the clamped preview position and aspect ratio');
  assert.ok(Math.abs(placed.editablePlacement.width/placed.editablePlacement.height-1.6)<.005);
  await hit('undo the confirmed native image placement','.office-quick-actions '+btn('撤销')+':enabled');
  await until(async()=> !(await native(1)).images.some(item=>item.occurrenceId===placed.occurrenceId),'remove just the placed image within one transaction');
  await hit('redo the confirmed native image placement','.office-quick-actions '+btn('重做')+':enabled');
  await color(1,370,275,clear);
  const png=readFileSync(join(project,addition)).toString('base64');
  await evaluate(ui(canvas(1))+".scrollIntoView({block:'center',inline:'center'})");
  await evaluate(`(() => {
    const bytes=Uint8Array.from(atob(${JSON.stringify(png)}),c=>c.charCodeAt(0));
    const item=new ClipboardItem({'image/png':new Blob([bytes],{type:'image/png'})});
    Object.defineProperty(navigator.clipboard,'read',{value:async()=>[item],configurable:true});
  })()`);
  await insertAction('从剪贴板放置图片');
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="image-point"'),'start placement from a standard clipboard image item');
  const clipboardPoint=await until(async()=>{
    const point=await position(1,10,140);
    return point && await evaluate(`Boolean(document.elementFromPoint(${point.x},${point.y})?.closest('.pdf-stage[data-page="1"]'))`) && point;
  },'paper receives pointer at the clipboard insertion point').catch(async error=>{
    const point=await position(1,10,140);
    console.log('Placement',point,await evaluate(`document.elementFromPoint(${point.x},${point.y})?.className`));
    await shot('clipboard-location');
    throw error;
  });
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...clipboardPoint});
  await until(()=>evaluate(`${ui(ghost)}?.naturalWidth===80 && ${ui(ghost)}?.getBoundingClientRect().width>0`),
    'show the clipboard PNG at the actual pointer').catch(async error=>{
      await shot('missing-clipboard-ghost');
      console.log('Clipboard target',clipboardPoint,await evaluate(`(()=>{
        const target=document.elementFromPoint(${clipboardPoint.x},${clipboardPoint.y});
        const image=document.querySelector('.pdf-image-placement-ghost');
        return [target?.className, image?.naturalWidth, image?.getBoundingClientRect().toJSON()];
      })()`));
      throw error;
    });
  await shot('checklist-pdf-57-clipboard-image-ghost');
  await clickPoint(1,10,140);
  await color(1,25,68,clear);
  const clipboardImage=await until(async()=>imageAt(await native(1),10),'embed the clipboard item at the chosen point');
  await evaluate('delete navigator.clipboard.read');
  await pickImage(376,72);
  await action('删除选中图片');
  await color(1,365,75,[255,255,255]);
  await saveDocument();
  const saved = readFileSync(path);
  assert.deepEqual(saved.subarray(0,before.length),before);
  await reopenSavedOffice(pdf,'canvas.pdf-page');
  await color(1,258,210,[255,255,255]);
  await color(1,278,210,green);
  await color(1,335,210,plum);
  await color(1,370,275,clear);
  await color(1,25,68,clear);
  await color(1,365,75,[255,255,255]);
  const reopened = await native(1);
  assert.equal(reopened.images.length,4);
  assert.equal(imageAt(reopened,64).editablePlacement.flipX,true);
  assert.equal(imageAt(reopened,64).editablePlacement.rotation,90);
  assert.equal(imageAt(reopened,250).editableCrop.left,.25);
  assert.deepEqual(imageAt(reopened,340).editablePlacement,placed.editablePlacement);
  assert.deepEqual(imageAt(reopened,10).editablePlacement,clipboardImage.editablePlacement);
  await shot('checklist-pdf-57-native-images-reopened');
  await valueOf(reader+' input[type=number]','2');
  await color(2,70,210,blue);
  assert.equal((await native(2)).images[0].name,'Shared');
  await valueOf(reader+' input[type=number]','1');
  await color(1,278,210,green);
  await hit('edit the cropped image again','button.document-mode[aria-label="编辑"]');
  await pickImage(287,208);
  await action('图片对齐');
  await valueOf('.form-popover select[aria-label="相对页面对齐方式"]','right');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await color(1,278,210,[255,255,255]);
  const aligned = (await native(1)).images.find(image=>image.editableCrop?.left===.25);
  assert.ok(Math.abs(aligned.transform[0]+aligned.transform[4]-520)<1e-6);
  const y = aligned.editablePlacement.y+aligned.editablePlacement.height/2;
  const x = aligned.editablePlacement.x+aligned.editablePlacement.width*.36;
  await color(1,x,y,green);
  await pickImage(x,y);
  await editForm('图片不透明度',[['不透明度（%）',50]]);
  const halfGreen = green.map(value=>Math.round((value+255)/2));
  await color(1,x,y,halfGreen);
  await pickImage(x,y);
  await editForm('裁切图片',[['左侧 (%)',30]]);
  await color(1,x,y,halfGreen);
  await saveDocument();
  await reopenSavedOffice(pdf,canvas(1));
  await color(1,x,y,halfGreen);
  const opacityReopened = (await native(1)).images.find(image=>image.editableCrop?.left===.3);
  assert.equal(opacityReopened.opacity,.5);
  assert.ok(Math.abs(opacityReopened.transform[0]+opacityReopened.transform[4]-520)<1e-6);
  await valueOf(reader+' input[type=number]','2');
  await color(2,70,210,blue);
  assert.equal((await native(2)).images[0].opacity,1);
  await valueOf(reader+' input[type=number]','1');
  await color(1,x,y,halfGreen);
  await shot('checklist-pdf-57-image-page-alignment-and-opacity-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'pdf-57-native-images-desktop-reopened.pdf'));
  }
  passed('PDF-E006','PDF-E081','PDF-E082','PDF-E083','PDF-E084','PDF-E085','PDF-E086','PDF-E089');
  passed('PDF-E087','PDF-E088');
}

export async function checkPdfInPlacePictureEditingDesktop({host,activeDocument,openOffice,saveDocument,reopenSavedOffice,evaluate,
  until,shot,hit,call,ui,resize,valueOf,project,savedChecklistSamples},workbench) {
  const path=join(project,pdf),original=readFileSync(path);
  const squareImage='pdf-picture-fit-square.png';
  copyFileSync(join(project,'files','monalisa-500x500.png'),join(project,squareImage));
  const view='.pdf-stage[data-page="1"]:not([hidden])';
  const dialog='.pdf-image-replacement[open]';
  const preview=dialog+' img.pdf-image-replacement-preview:not([hidden])';
  const crop=view+' .pdf-image-crop-editor';
  const trim=label=>'.pdf-image-crop-actions '+btn(label);
  const protectedImages=async()=>{
    const page=async number=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:number})).content.pages[0];
    const [first,second]=await Promise.all([page(1),page(2)]);
    return [first.images[0],second.images[0]].map(image=>[image.name,image.transform,image.editableCrop,image.opacity]);
  };
  const image=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].images[1];
  const stage=()=>evaluate(ui(view)+'.getBoundingClientRect().toJSON()');
  const point=async(x,y)=>{
    const b=await stage();return {x:b.left+b.width*x/520,y:b.top+b.height*(1-y/370)};
  };
  const cursor=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const key=async(value,code)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:value,code:value,windowsVirtualKeyCode:code});
  };
  const mouse=(type,position,button='left')=>call('Input.dispatchMouseEvent',{type,...position,button,
    buttons:type==='mouseReleased'?0:button==='right'?2:1,clickCount:type==='mouseMoved'?0:1});
  const clickPaper=async(x,y,button='left')=>{
    const position=await until(async()=>{
      const first=await point(x,y);
      if(!await evaluate('!!document.elementFromPoint('+first.x+','+first.y+')?.closest('+JSON.stringify(view)+')'))return;
      await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
      const next=await point(x,y);
      return first.x===next.x && first.y===next.y && next;
    },'wait for the live PDF image point after page layout');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...position});
    await mouse('mousePressed',position,button);await mouse('mouseReleased',position,button);
  };
  async function replace() {
    await clickPaper(286,206,'right');
    await hit('open the right-click replacement command for the actual image','[role=menuitem][aria-label="替换图片"]:enabled')
      .catch(async error=>{await shot('pdf-image-replacement-menu-failure');throw error});
    const picker='.path-picker[open]';
    await hit('choose the differently proportioned replacement image on disk',picker+' .path-picker-row[data-path='+JSON.stringify(join(project,squareImage))+']');
    await hit('confirm the chosen image',picker+' '+btn('确认')+':enabled');
    await until(()=>evaluate(ui(preview)+'?.naturalWidth>0'),'render the original-size replacement before writing to the PDF');
  }
  async function chooseFit(value) {
    await valueOf(dialog+' select[aria-label="替换适配"]',value);
    return until(()=>evaluate(`!${ui(dialog)}?.hasAttribute('aria-busy') && ${ui(preview)}?.naturalWidth>0 && ${ui(preview)}.src`),
      'render the full PDF preview for '+value);
  }
  if(workbench)await resize(1460,980);
  else await resize(1590,1020);
  await openOffice(pdf,canvas(1));
  await hit('fit the actual image page','button[aria-label="适应整页"]');
  await hit('enter native PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('show the PDF editing tools',ribbon+' [role=tab][aria-label="编辑"]');
  const unaffected=await protectedImages(), baseline=await image();
  await workbench?.checkSize();
  await workbench?.record('before-crop',undefined,{unaffected,baseline});
  await replace();
  const keep=await evaluate(ui(preview)+'.src');
  const fit=await chooseFit('contain'),fill=await chooseFit('cover');
  assert.equal(new Set([keep,fit,fill]).size,3);
  assert.equal(await cursor(),0);
  await shot('pdf-replacement-cover-preview-on-the-actual-page');
  await hit('cancel the actual replacement preview',dialog+' '+btn('取消'));
  await until(()=>evaluate('!'+ui(dialog)),'close the real replacement dialog');
  assert.deepEqual(await image(),baseline);
  await replace();
  await chooseFit('cover');
  await hit('commit the selected fill strategy',dialog+' '+btn('应用图片替换')+':enabled');
  const filled=await until(async()=>{const candidate=await image();return candidate.name!==baseline.name && candidate},'write only the selected native occurrence');
  assert.ok(Object.values(filled.editableCrop).some(value=>value>0));
  assert.deepEqual(await protectedImages(),unaffected);

  const resizeCrop=async()=>{
    await clickPaper(287,206);
    await until(()=>evaluate(ui('.pdf-selection-status:not([hidden])')+'?.textContent==="图片"'),
      'select the replaced image on the physical page').catch(async error=>{
      await shot('pdf-uncropped-image-selection');
      throw error;
    });
    if(workbench)await workbench.crop();
    else{
      await hit('show the picture-format editing tools',ribbon+' [role=tab][aria-label="图片格式"]');
      await hit('open the live image crop overlay',ribbon+' '+btn('在页上裁剪图片')+':enabled');
    }
    const grasp=crop+' [data-pdf-crop-grip="0,0.5"]';
    await until(()=>evaluate('Boolean('+ui(grasp)+')'),'draw eight crop grips around the current visible image');
    const at=await evaluate(`(() => {const b=${ui(grasp)}.getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2}})()`);
    const target=await evaluate(`document.elementFromPoint(${at.x},${at.y})?.closest('[data-pdf-crop-grip]')?.getAttribute('data-pdf-crop-grip')`);
    if (target!=='0,0.5') console.log('crop-grip-hit',at,await evaluate(`document.elementsFromPoint(${at.x},${at.y}).slice(0,5).map(n=>n.outerHTML.slice(0,140))`));
    assert.equal(target,'0,0.5','left crop edge is a reachable hit target');
    const moved={...at,x:at.x+20*(await stage()).width/520};
    const prior=await evaluate(ui(crop+' .pdf-image-crop-window')+'.getAttribute("points")');
    await mouse('mousePressed',at);
    await mouse('mouseMoved',moved);
    await mouse('mouseReleased',moved);
    await until(()=>evaluate(ui(crop+' .pdf-image-crop-window')+'?.getAttribute("points")!=='+JSON.stringify(prior)),
      'shrink the native crop window using its visible paper-edge handle');
  };
  await resizeCrop();
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(crop)),'remove the edited crop sketch on Escape');
  assert.equal(await cursor(),1);
  assert.deepEqual((await image()).editableCrop,filled.editableCrop);
  assert.deepEqual(await protectedImages(),unaffected);
  await workbench?.record('cancel-crop',undefined,{filled});

  await resizeCrop();
  const outline=crop+' .pdf-image-crop-window';
  const backdrop=crop+' image';
  const beforeDrag=await evaluate(`({clip:${ui(outline)}.getAttribute('points'),image:${ui(backdrop)}.getAttribute('transform')})`);
  const middle=await point(306,210),finish=await point(316,210);
  await mouse('mousePressed',middle);
  await mouse('mouseMoved',finish);
  await mouse('mouseReleased',finish);
  await until(()=>evaluate(`${ui(backdrop)}?.getAttribute('transform')!==${JSON.stringify(beforeDrag.image)}
    && ${ui(outline)}?.getAttribute('points')===${JSON.stringify(beforeDrag.clip)}`),
    'shift the real bitmap inside the stationary visible crop');
  assert.equal(await cursor(),1);
  await shot('pdf-image-crop-frame-mask-and-offset-on-paper');
  await workbench?.record('move-within-crop',finish,{beforeDrag});
  await hit('apply the live crop and offset together',trim('应用图片裁剪'));
  const clipped=await until(async()=>{const candidate=await image();return (await cursor())===2 && candidate.transform[4]>filled.transform[4]+8 && candidate},
    'persist both the image offset and its crop in one transaction');
  await hit('undo the image crop and offset','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>JSON.stringify((await image()).transform)===JSON.stringify(filled.transform),'undo both crop changes together');
  await hit('redo the image crop and offset','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>JSON.stringify((await image()).transform)===JSON.stringify(clipped.transform),'redo the same original image operator');
  assert.deepEqual(readFileSync(path),original);
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'pdf-57-image-cover-and-crop-reopened.pdf'));
  await workbench?.restore();
  await reopenSavedOffice(pdf,canvas(1));
  await workbench?.checkSize();
  const reopened=await image();
  assert.deepEqual(reopened.transform,clipped.transform);
  assert.deepEqual(reopened.editableCrop,clipped.editableCrop);
  assert.deepEqual(await protectedImages(),unaffected);
  await workbench?.record('reopened-crop',undefined,{reopened,unchanged:await protectedImages()});
  await shot('pdf-reopened-native-cover-and-interactive-crop');
}
