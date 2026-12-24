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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

const report = 'pdf-01-operations-report.pdf';
const rotated = 'pdf-ui-visual-native-backgrounds-20261210.pdf';
export const pdfSearchFixtures = [report,rotated];

export async function checkPdfSearchDesktop({ activeDocument,call,evaluate,hit,host,openOffice,project,resize,shot,toggleMax,ui,until }) {
  const find = '.document-reading-controls input[type=search]';
  const canvas = '.pdf-stage:not([hidden]) canvas.pdf-page';
  const source = '.document-search-source[data-text-source="native"]:not([hidden])';
  const count = '.pdf-find-navigation:not([hidden]) .pdf-find-count';
  const next = '.pdf-find-navigation button[aria-label="下一处匹配"]';
  const previous = '.pdf-find-navigation button[aria-label="上一处匹配"]';
  const clear = '.pdf-find-navigation button[aria-label="清除 PDF 查找"]';
  const page = number => `.pdf-stage[data-page="${number}"]`;
  const original = readFileSync(join(project,report));
  async function key(key,code,windowsVirtualKeyCode) {
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code,windowsVirtualKeyCode});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code,windowsVirtualKeyCode});
  }
  async function query(value) {
    await until(()=>evaluate(`Boolean(${ui(find)})`),'find the reader search input');
    await evaluate(ui(find)+'.focus(); '+ui(find)+'.select()');
    await call('Input.insertText',{text:value});
    await key('Enter','Enter',13);
  }
  const verify = (caption,number,selection) => until(()=>evaluate(`${ui(count)}?.textContent===${JSON.stringify(caption)}
    && Boolean(${ui(source)}) && Boolean(${ui(page(number)+' .pdf-active-search > i')})
    && (!${JSON.stringify(selection??'')} || window.getSelection().toString().toLowerCase()===${JSON.stringify(selection??'')})`),
    'paint the exact occurrence '+caption+' on page '+number);

  await resize(1450,930);
  await openOffice(report,canvas);
  await query('RECORD');
  await verify('1 / 10',1,'record');
  await hit('jump to the previous occurrence on an offscreen page',previous);
  await verify('10 / 10',10,'record');
  await until(()=>evaluate(ui(page(10))+'?.dataset.pdfSearchHits === "2"'),'paint both hits in the previously unrendered page');
  await shot('pdf-search-offscreen-and-active');
  await hit('return to the source reading position','button[aria-label="返回上一位置"]:enabled');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith("1 / 10")'),'restore the source of the distant match');
  await hit('wrap the occurrence cursor back to the first result',next);
  await verify('1 / 10',1,'record');
  await hit('move one occurrence forward',next);
  await verify('2 / 10',2,'record');
  await hit('reach the first occurrence on page 3',next);
  await verify('3 / 10',3,'record');
  const first = await evaluate(ui(page(3)+' .pdf-active-search')+'.innerHTML');
  await hit('reach a distinct occurrence on the same page',next);
  await verify('4 / 10',3,'record');
  assert.notEqual(await evaluate(ui(page(3)+' .pdf-active-search')+'.innerHTML'),first);
  await query('series. The monitoring');
  await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(page(1)+' .pdf-active-search > i')}).length >= 2`),
    'a phrase that crosses native lines uses separate painted rectangles');
  await shot('pdf-search-across-lines');
  await query('North Pier');
  await verify('1 / 2',4,'north pier');
  await hit('locate the repeated phrase on the other table page',next);
  await verify('2 / 2',8,'north pier');
  await hit('clear query and visible result overlays',clear);
  assert.equal(await evaluate('Boolean(document.querySelector(".pdf-active-search,[data-pdf-search-hits]"))'),false);
  assert.equal(await evaluate('CSS.highlights.get("mokrew-pdf-find")?.size ?? 0'),0);
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
  assert.deepEqual(readFileSync(join(project,report)),original);

  await toggleMax(false);
  await openOffice(rotated,canvas);
  await query('Turn type');
  await verify('1 / 1',1,'turn type');
  await shot('pdf-search-rotated-glyphs');
  await evaluate(ui(find)+'.focus()');
  await key('Escape','Escape',27);
  assert.equal(await evaluate('Boolean('+ui(count)+') || Boolean(document.querySelector(".pdf-active-search"))'),false);
  console.log('Verified native match counts, multiple matches per page, distant hits, cross-line phrases, table reading order, rotated glyphs and cleanup.');
}
