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
import { copyFileSync, existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { pptxPrintFixtures } from './check-pptx-print-desktop.mjs';
export { pptxPrintFixtures };

const [fixture] = pptxPrintFixtures;
const dialog = '.office-slide-print-preview[open]';
const papers = dialog + ' .office-slide-print-paper';
const printer = dialog + ' select[aria-label="打印机"]';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';

export async function checkPptxPrintDeviceDesktop(context) {
  const { activeDocument, evaluate, hit, host, mouseClick, openOffice, passed, project, resize, savedChecklistSamples,
    shot, tree, ui, until, valueOf } = context;
  const spool = process.env.MOKREW_PPTX_PRINT_SPOOL;
  assert.ok(spool && process.env.CUPS_SERVER?.startsWith('127.0.0.1:'), 'print only to the isolated loopback IPP test device');
  const chosen = 'mokrew_virtual_bravo';
  const output = join(spool,chosen + '.pdf');
  assert.equal(existsSync(output),false);
  const source = readFileSync(join(project,fixture));
  await resize(1560,960);
  await openOffice(fixture,'.document-body .slide-surface');
  const id = await activeDocument();
  const initial = await host.runtime.dispatch('document.status',{id});
  const presentation = (await host.runtime.dispatch('document.preview',{id})).content.presentation;
  await mouseClick('.document-reading-controls:not([hidden]) ' + button('打印预览'));
  await until(() => evaluate(`Boolean(${ui(printer + ':not([hidden])')})`),'offer the selected native printer in the presentation print view');
  assert.deepEqual(await evaluate(`Array.from(${ui(printer)}.options, item => item.value)`),['','mokrew_virtual_alpha',chosen]);
  await valueOf(dialog + ' select[aria-label="打印内容"]','handouts3');
  await valueOf(dialog + ' input[aria-label="选择要打印的幻灯片"]','2–6');
  await valueOf(printer,chosen);
  const plan = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(papers)}),page => ({
    slides:Array.from(page.querySelectorAll('[data-print-source-slide]'),slide => Number(slide.dataset.printSourceSlide)),
    text:page.textContent, width:page.getBoundingClientRect().width, height:page.getBoundingClientRect().height,
  }))`);
  assert.deepEqual(plan.map(page => page.slides),[[2,3,5],[6]]);
  assert.equal(plan.length,2);
  await shot('pptx-120-selected-physical-print-queue-and-range');
  await mouseClick(dialog + ' ' + button('打印'));
  await until(() => existsSync(output), 'send the exact PPTX handout to the selected native spool queue',25_000);
  assert.equal(existsSync(join(spool,'mokrew_virtual_alpha.pdf')),false);
  await until(() => evaluate(`!${ui('.slide-print-export')} && Boolean(${ui(dialog)})`),'clear the print document after the native job returns');
  const pdfModule = join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js');
  const { parsePdfDocumentModel } = await import(pathToFileURL(pdfModule));
  const pdf = parsePdfDocumentModel(readFileSync(output));
  const boxes = pdf.getPages().map(page => page.mediaBox.map(value => Math.round(value * 10) / 10));
  assert.equal(boxes.length,2);
  assert.deepEqual(boxes[0],boxes[1]);
  assert.ok(Math.abs(boxes[0][2] - 540) < 1 && Math.abs(boxes[0][3] - 720) < 1, JSON.stringify(boxes));
  const destination = savedChecklistSamples ?? spool;
  const images = join(destination,'pptx-120-printed-handout');
  execFileSync('pdftoppm',['-cropbox','-r','96','-png',output,images]);
  const printed = [1,2].map(index => readFileSync(images + '-' + index + '.png'));
  assert.notDeepEqual(printed[0],printed[1]);
  const info = execFileSync('pdfinfo',['-box',output],{ encoding:'utf8' });
  const originalJob = readFileSync(output);
  const pageFour = presentation.slides[3];
  assert.equal(pageFour.hidden,true);
  await valueOf(dialog + ' select[aria-label="打印内容"]','slides');
  await valueOf(dialog + ' input[aria-label="选择要打印的幻灯片"]','4');
  const hidden = dialog + ' input[aria-label="打印隐藏幻灯片"]';
  await mouseClick(hidden);
  const landscape = await evaluate(`(() => {
    const page = ${ui(papers)};
    const {width,height} = page.getBoundingClientRect();
    return { page:Number(page.dataset.printSourceSlide),width,height };
  })()`);
  assert.equal(landscape.page,4);
  assert.ok(landscape.width > landscape.height);
  await valueOf(printer,'mokrew_virtual_alpha');
  await mouseClick(dialog + ' ' + button('打印'));
  const fullSlideOutput = join(spool,'mokrew_virtual_alpha.pdf');
  await until(() => existsSync(fullSlideOutput),'deliver the explicitly opted-in hidden slide to the other native display-sized queue',25_000);
  const landscapeBoxes = parsePdfDocumentModel(readFileSync(fullSlideOutput)).getPages().map(page => page.mediaBox);
  assert.equal(landscapeBoxes.length,1);
  const [left,top,right,bottom] = landscapeBoxes[0];
  const {width,height} = presentation.slideSize;
  assert.ok(Math.abs(right-left-width/12700) < 1 && Math.abs(bottom-top-height/12700) < 1, JSON.stringify(landscapeBoxes));
  assert.deepEqual(readFileSync(output),originalJob);
  await until(() => evaluate(`!${ui('.slide-print-export')}`),'clear the second native print export surface');
  await hit('close the presentation print view',dialog + ' ' + button('关闭'));
  assert.equal((await host.runtime.dispatch('document.status',{id})).revision,initial.revision);
  assert.deepEqual(readFileSync(join(project,fixture)),source);
  if (savedChecklistSamples) {
    copyFileSync(output,join(savedChecklistSamples,'pptx-120-native-printer.pdf'));
    copyFileSync(fullSlideOutput,join(savedChecklistSamples,'pptx-120-native-printer-hidden-landscape.pdf'));
    writeFileSync(join(savedChecklistSamples,'pptx-120-native-printer-proof.json'),JSON.stringify({
      queue:chosen, plan, boxes, info, landscape, landscapeBoxes, unchangedRevision:initial.revision,
    },null,2)+'\n');
  }
  passed('PPTX-120 actual native PPTX handout spooled to the explicitly chosen isolated IPP queue with the correct number of sheets');
}
