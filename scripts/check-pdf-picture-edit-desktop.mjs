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

export async function checkPdfPictureEditDesktop(context) {
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed, hit,
    valueOf, resize, project, savedChecklistSamples, ui, waitForForm, call } = context;
  const path = join(project,pdf);
  const before = readFileSync(path);
  const native = async page => (await host.runtime.dispatch('document.preview',{ id:await activeDocument(), page })).content.pages[0];
  const position = (page,x,y) => evaluate(`(() => {
    const area = ${ui(canvas(page))}?.getBoundingClientRect();
    return area && { x: area.left + area.width * ${x/520}, y: area.top + area.height * ${1-y/370} };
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
    const value = node.getContext('2d').getImageData(Math.floor(node.width * ${x/520}),Math.floor(node.height * ${1-y/370}),1,1).data;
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
  await action('添加图片');
  await choose(addition);
  await color(1,365,75,clear);
  await tab('编辑');
  await clickPoint(1,348,252);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  await action('添加图片');
  await choose(addition);
  await color(1,370,275,clear);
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
  await color(1,365,75,[255,255,255]);
  const reopened = await native(1);
  assert.equal(reopened.images.length,3);
  assert.equal(imageAt(reopened,64).editablePlacement.flipX,true);
  assert.equal(imageAt(reopened,64).editablePlacement.rotation,90);
  assert.equal(imageAt(reopened,250).editableCrop.left,.25);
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
