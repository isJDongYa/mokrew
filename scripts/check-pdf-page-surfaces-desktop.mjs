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
import { exposePdfRibbonCommand } from './check-pdf-local-desktop.mjs';
import { press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const pdf = 'pdf-49-canal-map-background-and-image-watermark.pdf';
const background = 'surface-49-canal-blueprint.png';
const mark = 'surface-49-registrar-mark.png';
export const pdfPageSurfaceFixtures = [pdf, background, mark];
const paper = page => '.pdf-stage[data-page="' + page + '"]:not([hidden]) canvas.pdf-page';
const ribbon = '.document-ribbon:not([hidden])';
const button = caption => 'button[aria-label=' + JSON.stringify(caption) + ']';
const colors = { color: [232,217,188], black: [0,0,0], white: [255,255,255], fadedRed: [228,163,149] };

export async function checkPdfPageSurfacesDesktop(context) {
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed,
    hit, valueOf, resize, project, savedChecklistSamples, ui, waitForForm } = context;
  const original = readFileSync(join(project,pdf));
  const hitTool = async label => {
    await press(context, await exposePdfRibbonCommand(context, label));
    await until(() => evaluate('!!' + ui('.form-popover input[aria-label="起始页"]')), label + ' page range');
  };
  const form = (label,value) => valueOf('.form-popover input[aria-label=' + JSON.stringify(label) + ']',String(value));
  const range = async (first,last) => {
    await form('起始页',first);
    await form('结束页',last);
  };
  const apply = async () => {
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  };
  const styles = async (begin,end,hex) => {
    await hitTool('背景颜色');
    await range(begin,end);
    await form('颜色',hex);
    await form('预览页',end);
    await hit('preview the native background before changing the file','.pdf-decoration-form '+button('预览实际页面'));
    await until(()=>evaluate(`${ui('.pdf-decoration-draft:not([hidden])')}?.naturalWidth>0`),'paint the proposed page background at its own orientation');
    await apply();
  };
  const image = async (label, filename, first,last,opacity) => {
    await hitTool(label);
    await range(first,last);
    if (opacity !== undefined) await form('不透明度（%）',opacity);
    await apply();
    const picker = '.path-picker[open]';
    const row = picker + ' .path-picker-row[data-path=' + JSON.stringify(join(project,filename)) + ']';
    await hit('选择' + filename,row);
    await hit('确认图片选择',picker + ' ' + button('确认') + ':not(:disabled)');
    await until(() => evaluate('!' + ui(picker)), '确认选择窗口已经关闭');
    await until(()=>evaluate(`${ui('.pdf-decoration-draft:not([hidden])')}?.naturalWidth>0`),'compose the selected image on the actual source page before applying');
    await shot(label==='图片水印'?'pdf-image-watermark-preview':'pdf-rotated-background-preview');
    await apply();
  };
  const actual = (page,x,y) => evaluate(`(() => {
    const canvas = ${ui(paper(page))};
    if (!canvas?.width || !canvas.height) return null;
    const channels = [...canvas.getContext('2d').getImageData(Math.floor(canvas.width * ${x}), Math.floor(canvas.height * ${y}), 1, 1).data];
    return channels.slice(0,3).map(value => Math.round((value * channels[3] + 255 * (255 - channels[3])) / 255));
  })()`);
  const pixel = (page,x,y,expected, tolerance = 8) => until(async () => {
    const value = await actual(page,x,y);
    return value?.every((component,index) => Math.abs(component-expected[index]) <= tolerance) && value;
  }, '检查第 ' + page + ' 页的像素 (' + [x,y] + ') ' + expected.join('/'));
  const projection = async number => (await host.runtime.dispatch('document.preview', { id:await activeDocument(), page:number })).content;
  const goto = async number => {
    await valueOf('.document-reading-controls:not([hidden]) input[type=number]',String(number));
    await until(() => evaluate('Boolean(' + ui(paper(number)) + ')'), 'paint physical page ' + number);
  };
  await resize(1510,960);
  await openOffice(pdf,paper(1));
  await pixel(1,.08,.1,colors.white);
  await pixel(1,.13,.31,colors.black);
  const originalText = (await projection(1)).pages[0].textItems.map(item => item.text);
  assert.ok(originalText.some(text => text.includes('mark stays native')));
  await hit('enter PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('open Page ribbon', ribbon + ' [role=tab][aria-label="页面"]');
  await styles(1,2,'#d5ecf6');
  await pixel(1,.08,.1,[213,236,246]);
  await styles(1,2,'#e8d9bc');
  await pixel(1,.08,.1,colors.color);
  await image('背景图片',background,2,2);
  assert.equal((await projection(2)).pageSizes[1].rotation,90);
  await image('图片水印',mark,1,1,35);
  await pixel(1,.5,.5,colors.fadedRed);
  await pixel(1,.13,.31,colors.black);
  await hit('组织页面','.pdf-organize-tools ' + button('组织页面'));
  await hit('选择第 3 页','.office-nav [data-office-pdf-page="3"]');
  await hit('删除选中的第 3 页','.pdf-organize-actions ' + button('删除选中页') + ':not(:disabled)');
  await hit('confirm the reviewed selection','[role=menuitem][aria-label="删除 1 个选中页"]');
  await until(async () => (await projection(1)).pageCount === 2, 'the original third page is removed from the active page tree');
  await saveDocument();
  const saved = readFileSync(join(project,pdf));
  assert.deepEqual(saved.subarray(0,original.length),original);
  assert.match(saved.subarray(original.length).toString('latin1'),/\/MokrewPageBackground true/);
  assert.match(saved.subarray(original.length).toString('latin1'),/\/ca 0.35\b/);
  await reopenSavedOffice(pdf,'canvas.pdf-page');
  await goto(1);
  await pixel(1,.08,.1,colors.color);
  await pixel(1,.5,.5,colors.fadedRed);
  await pixel(1,.13,.31,colors.black);
  assert.deepEqual((await projection(1)).pages[0].textItems.map(item => item.text), originalText);
  await shot('checklist-pdf-49-reopened-colored-background-and-watermark');
  await goto(2);
  const corners = await Promise.all([[.1,.1],[.9,.1],[.1,.9],[.9,.9]].map(([x,y]) => actual(2,x,y)));
  const expected = [[250,184,185],[135,200,136],[128,185,211]];
  assert.ok(expected.every(color => corners.some(pixel => pixel?.every((value,index) => Math.abs(value-color[index]) < 8))),JSON.stringify(corners));
  assert.equal((await projection(2)).pageCount,2);
  assert.deepEqual((await projection(2)).pageSizes[1].mediaBox,[15,10,340,330]);
  await shot('checklist-pdf-49-reopened-rotated-native-image-background');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,pdf),join(savedChecklistSamples,'pdf-49-native-page-surfaces-desktop-reopened.pdf'));
  }
  passed('PDF-E111','PDF-E127','PDF-E128','PDF-E129');
}
