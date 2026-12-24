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

const file = 'pdf-51-harbor-tag-table-controls.pdf';
const rasterFile = 'pdf-52-harbor-pdfraster-strips.pdf';
export const pdfTagEditingFixtures = [file, rasterFile];
const paper = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
const ribbon = '.document-ribbon:not([hidden]) ';
const form = '.form-popover';

export async function checkPdfTagEditingDesktop({openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot,
  passed, hit, valueOf, toggleMax, resize, project, savedChecklistSamples, host, call, mouseClick, ui, waitForForm}) {
  const snapshot = async () => (await host.runtime.dispatch('document.preview',{ id:await activeDocument(), page:1 })).content;
  const button = caption => 'button[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)';
  const command = caption => hit('choose ' + caption, ribbon + button(caption));
  const tab = caption => hit('open tab ' + caption,ribbon + '[role=tab][aria-label=' + JSON.stringify(caption) + ']');
  const menu = caption => hit('select ' + caption,'[role=menuitem][aria-label=' + JSON.stringify(caption) + ']');
  const set = (caption,value,tag='input') => valueOf(form + ' ' + tag + '[aria-label=' + JSON.stringify(caption) + ']',value);
  const submit = async () => {
    await hit('commit native tagged PDF edit',form + ' button[type=submit]');
    await waitForForm();
  };
  const pixel = (x,y) => evaluate(`(() => {
    const canvas = ${ui(paper)};
    if (!canvas?.width) return null;
    return Array.from(canvas.getContext('2d').getImageData(Math.round(canvas.width * ${x}), Math.round(canvas.height * ${y}), 1, 1).data);
  })()`);
  const decorativePaint = () => until(async () => {
    const color = await pixel(.68,.475);
    return color?.[3] === 255 && color[0] > color[1] && color[1] > color[2] ? color : false;
  },'paint the original orange decorative seal');
  const edit = async () => {
    const {document}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    if (document.mode!=='edit') await hit('switch PDF to editor',button('编辑') + '.document-mode');
  };

  await resize(1500,950);
  await openOffice(file,paper);
  const originalSeal = await decorativePaint();
  const original = await snapshot();
  const originalField = original.formFields.find(field => field.name === 'manifestRef');
  const originalCell = original.logicalStructure.elements.find(item => item.title === 'Mass value');
  assert.equal(originalField.alternateName,undefined);
  assert.deepEqual(originalCell.attributes[0].values.Headers,['batch-key']);
  await edit();
  await tab('编辑');
  await command('指定表格标题单元格');
  await menu('TD · Mass value · #17:0');
  await set('TH · Batch heading · #14:0','no','select');
  await set('TH · Mass heading · #15:0','yes','select');
  await submit();
  await until(async () => (await snapshot()).logicalStructure.elements.find(item=>item.id===originalCell.id).attributes[0].values.Headers[0] === 'header-15-0',
    'the table cell references the newly indexed native header');

  await tab('填写并签名');
  await command('编辑字段说明');
  await menu('manifestRef');
  await set('字段说明','港口货单核验编号');
  await submit();
  await until(async () => (await snapshot()).formFields.find(field => field.id === originalField.id).alternateName === '港口货单核验编号',
    'author a native field alternate name');
  await command('填写字段');
  const accessibilityNamed = async () => {
    const { nodes } = await call('Accessibility.getFullAXTree');
    return nodes.some(node => node.role?.value === 'textbox' && node.name?.value === '港口货单核验编号');
  };
  await until(accessibilityNamed,'the actual accessibility tree exposes the PDF field description');
  await shot('checklist-pdf-51-accessible-field');

  await tab('编辑');
  const text = '.pdf-stage[data-page="1"] [data-office-pdf-text][data-test-structure-paint]';
  await until(() => evaluate(`(() => {
    const node = [...document.querySelectorAll('.pdf-stage[data-page="1"] [data-office-pdf-text]')]
      .find(node => node.textContent === 'Unassigned structure text');
    if (!node) return false;
    node.dataset.testStructurePaint = '';
    return true;
  })()`),'find an editable untagged native paint');
  await mouseClick(text);
  await command('给所选内容加标签');
  await submit();
  await until(async () => (await snapshot()).pages[0].markedContent.some(item => item.mcid === 5 && item.elementIds.length === 1),
    'preview sees a new MCID owned by a structure element');

  await decorativePaint();
  const point = await until(() => evaluate(`(() => {
    const canvas = ${ui(paper)};
    if (!canvas?.width) return null;
    const rect = canvas.getBoundingClientRect();
    const x = Math.round(rect.x + rect.width * .68);
    const y = Math.round(rect.y + rect.height * .475);
    return document.elementFromPoint(x,y)?.closest('.pdf-stage') === canvas.closest('.pdf-stage') ? { x, y } : null;
  })()`), 'render the decorative seal and expose its canvas hit target after the previous edit');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',buttons:0,clickCount:1});
  await command('标记为装饰');
  await until(async () => (await snapshot()).pages[0].markedContent.some(item => item.artifact && item.properties.Type === '/Layout'),
    'preview recognizes the native Artifact around the selected drawing');
  await saveDocument();
  await reopenSavedOffice(file,paper);
  const reopened = await snapshot();
  assert.deepEqual(await decorativePaint(),originalSeal);
  assert.equal(reopened.formFields.find(field=>field.id===originalField.id).alternateName,'港口货单核验编号');
  assert.deepEqual(reopened.logicalStructure.elements.find(item=>item.id===originalCell.id).attributes[0].values.Headers,['header-15-0']);
  assert.equal(reopened.logicalStructure.idTree.entries.find(item=>item.key==='header-15-0').elementRef,'15:0');
  assert.ok(reopened.pages[0].markedContent.some(item=>item.artifact && item.properties.Type==='/Layout'));
  assert.ok(reopened.pages[0].markedContent.some(item=>item.mcid===5 && item.elementIds.length===1));
  await edit();
  await tab('填写并签名');
  await command('填写字段');
  await until(accessibilityNamed,'accessible form naming survives closing and reopening the file');
  await shot('checklist-pdf-51-tagged-content-native-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{ recursive:true });
    copyFileSync(join(project,file),join(savedChecklistSamples,'pdf-51-desktop-native-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-E249','PDF-E253','PDF-E254','PDF-E255');

  await openOffice(rasterFile,paper);
  const blue = await until(async () => {
    const color = await pixel(.20,.24);
    return color?.[3] === 255 && color[2] > color[1] && color[1] > color[0] ? color : false;
  }, 'paint the calibrated top raster strip');
  const orange = await until(async () => {
    const color = await pixel(.20,.74);
    return color?.[3] === 255 && color[0] > color[1] && color[1] > color[2] ? color : false;
  }, 'paint the calibrated bottom raster strip');
  await edit();
  await tab('编辑');
  await command('格式声明与输出意图');
  const details = '.pdf-catalog-details[open]';
  await until(() => evaluate(`(() => {
    const node = ${ui(details)};
    return !!node && ['PDF/R-1','栅格条带','strip0','strip1','ICCBased','72 × 48 px'].every(term => node.textContent.includes(term));
  })()`), 'show ICC profiles and placed raster strip configuration');
  await shot('checklist-pdf-52-calibrated-raster-strips');
  await hit('close profile details',details + ' ' + button('关闭'));
  await command('文档语言');
  await set('语言标记','en-US');
  await submit();
  await saveDocument();
  await reopenSavedOffice(rasterFile,paper);
  await until(async() => JSON.stringify(await pixel(.20,.24)) === JSON.stringify(blue)
    && JSON.stringify(await pixel(.20,.74)) === JSON.stringify(orange),'both original raster strips paint identically after native save and re-open');
  const savedRaster = await snapshot();
  assert.equal(savedRaster.documentLanguage,'en-US');
  assert.deepEqual(savedRaster.profileDeclarations,[]);
  await shot('checklist-pdf-52-raster-strips-native-reopened');
  if (savedChecklistSamples) copyFileSync(join(project,rasterFile),join(savedChecklistSamples,'pdf-52-desktop-native-reopened.pdf'));
  await toggleMax(false);
  passed('PDF-V038');
}
