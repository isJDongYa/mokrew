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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

const name = 'pptx-17-master-layout-design.pptx';
export const pptxSplitButtonFixtures = [name];
const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const split = '.office-slide-insert-split';
const control = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const main = split + ' ' + control('新建幻灯片');
const arrow = split + ' ' + control('新建幻灯片选项');
const gallery = '.office-slide-layout-picker';

export async function checkPptxSplitButtonDesktop(context) {
  const { call, evaluate, hit, mouseClick, mousePoint, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const g = pptxGuideDesktopDriver(context);
  const choice = path => gallery + ' [data-layout-part=' + JSON.stringify(path) + ']';
  const find = selector => evaluate('Boolean(' + ui(selector) + ')');
  const focus = selector => evaluate(ui(selector) + '.focus({preventScroll:true})');
  const isFocused = selector => evaluate('document.activeElement === ' + ui(selector));
  const pressSpace = async () => {
    await call('Input.dispatchKeyEvent', { type:'keyDown', key:' ', code:'Space', windowsVirtualKeyCode:32, text:' ' });
    await call('Input.dispatchKeyEvent', { type:'keyUp', key:' ', code:'Space', windowsVirtualKeyCode:32 });
  };
  const go = number => mouseClick('.office-nav [data-slide-number="' + number + '"]');
  const size = () => evaluate(ui('.document-pane[data-office-format="pptx"]') + '.getBoundingClientRect().width');
  const state = async () => {
    const { cursor, revision } = await g.status();
    return { cursor, revision, ids: (await g.deck()).slides.map(page => page.id) };
  };
  const colors = () => evaluate('[' + ui(main) + ',' + ui(arrow) + '].map(node => getComputedStyle(node).backgroundColor)');
  async function closeOptions() {
    await g.cancel();
    await until(async () => !await find(gallery) && await isFocused(arrow), 'close only the options and restore focus to its arrow');
    assert.equal(await evaluate(ui(arrow) + '.getAttribute("aria-expanded")'), 'false');
  }
  async function inserted(layout, count, index = 1) {
    const slide = await until(async () => {
      const { slides } = await g.deck();
      return slides.length === count && slides[index]?.layout.partPath === layout && slides[index];
    }, 'insert a real page in the selected layout at position ' + (index + 1));
    await until(() => evaluate(ui(page(index + 1)) + '?.dataset.slideId === ' + JSON.stringify(slide.id)),
      'select and render the newly inserted page');
    return slide;
  }

  await resize(1580,960);
  await g.open(name);
  await g.tab('开始');
  await applyLiveWorkbenchTheme(context, 'dark');
  const initial = await state();
  const source = await g.deck();
  const layout = source.layouts.find(item => item.name === 'Calibration worksheet');
  assert.ok(layout);
  assert.ok(source.slides.every(page => page.layout.partPath !== layout.partPath));
  const original = unzipSync(readFileSync(join(project, name)));

  const primaryPoint = await mousePoint(main);
  const arrowPoint = await mousePoint(arrow);
  const moved = point => call('Input.dispatchMouseEvent', { type:'mouseMoved', ...point });
  await moved({ x: primaryPoint.x, y: primaryPoint.y + 52 });
  const idle = await colors();
  await moved(primaryPoint);
  const mainHover = await until(async () => {
    const live = await colors();
    return live[0] !== idle[0] && live[1] === idle[1] && live;
  }, 'hover only the primary half');
  await g.mouse('mousePressed', primaryPoint);
  const mainPressed = await until(async () => {
    const live = await colors();
    return live[0] !== mainHover[0] && live[1] === idle[1] && live;
  }, 'press only the primary half');
  await moved({ x: primaryPoint.x, y: primaryPoint.y + 52 });
  await g.mouse('mouseReleased', { x: primaryPoint.x, y: primaryPoint.y + 52 });
  assert.deepEqual(await state(), initial);
  await moved(arrowPoint);
  const arrowHover = await until(async () => {
    const live = await colors();
    return live[1] !== idle[1] && live[0] === idle[0] && live;
  }, 'hover only the options half');
  await g.mouse('mousePressed', arrowPoint);
  const arrowPressed = await until(async () => {
    const live = await colors();
    return live[1] !== arrowHover[1] && live[0] === idle[0] && live;
  }, 'press only the options half');
  await g.mouse('mouseReleased', arrowPoint);
  await g.wait(gallery, 'open the layout choices without making a page');
  assert.equal(await evaluate(ui(arrow) + '.getAttribute("aria-expanded")'), 'true');
  assert.equal(await evaluate(ui(main) + '.matches(":active")'), false);
  assert.deepEqual(await state(), initial);
  await shot('pptx-ui-015-options-open-dark');
  await closeOptions();
  assert.deepEqual(await state(), initial);

  await mouseClick(arrow);
  if (await evaluate(`${ui(choice(layout.partPath))}?.hidden === true`)) {
    await mouseClick(gallery + ' button[aria-label="展开更多样式"]');
  }
  await g.wait(choice(layout.partPath), 'show the real selected layout from the other master');
  await evaluate(`${ui(choice(layout.partPath))}.scrollIntoView({ block:'nearest' })`);
  await mouseClick(choice(layout.partPath));
  const first = await inserted(layout.partPath, source.slides.length + 1);
  assert.equal(first.master.partPath, layout.master.partPath);
  assert.equal((await state()).cursor, initial.cursor + 1);
  await go(1);
  await g.wait(page(1), 'return to the original page with a different active layout');
  await mouseClick(arrow);
  await g.wait(choice(layout.partPath) + '[aria-current=true]', 'mark the remembered layout independently of the current page');
  await closeOptions();
  await mouseClick(main);
  const repeated = await inserted(layout.partPath, source.slides.length + 2);
  assert.notEqual(repeated.id, first.id);
  assert.equal(repeated.master.partPath, first.master.partPath);
  assert.deepEqual(repeated.elements.map(shape => shape.placeholder), first.elements.map(shape => shape.placeholder));
  assert.equal((await state()).cursor, initial.cursor + 2);
  assert.equal(await find(gallery), false);
  await g.history('撤销');
  await until(async () => (await state()).ids.length === initial.ids.length + 1, 'undo only the primary insertion');
  await g.history('重做');
  await until(async () => (await state()).ids.includes(repeated.id), 'redo with the same native slide and layout');
  for (let remaining = 1; remaining >= 0; remaining--) {
    await g.history('撤销');
    await until(async () => (await state()).ids.length === initial.ids.length + remaining, 'release the layout references');
  }

  await g.tab('视图');
  await g.tool('幻灯片母版');
  const masterItem = '.office-master-nav [data-master-part=' + JSON.stringify(layout.partPath) + ']';
  await hit('choose the previously used native layout', masterItem);
  await g.wait(masterItem + '[aria-current=page]', 'activate the layout that now has no slide references');
  await g.tool('删除版式');
  await until(async () => !(await g.deck()).layouts.some(item => item.partPath === layout.partPath), 'remove the unused layout');
  await g.tool('关闭母版视图');
  await g.tab('开始');
  await g.wait(main + ':disabled', 'disable only the recalled command for the deleted layout');
  assert.equal(await evaluate(ui(arrow) + '.disabled'), false);
  await shot('pptx-ui-015-primary-disabled');

  await applyLiveWorkbenchTheme(context, 'light');
  await resize(1280,900);
  await toggleMax(false);
  const narrowWidth = await until(async () => {
    const width = await size();
    return width >= 385 && width <= 450 && width;
  }, 'show the same presentation in its narrow editor Dock');
  const beforeNarrow = await state();
  await g.nextFrame();
  await focus(arrow);
  assert.equal(await isFocused(arrow), true);
  await pressSpace();
  await g.wait(gallery, 'open the available options with the keyboard in a narrow Dock');
  assert.equal(await evaluate(ui(arrow) + '.getAttribute("aria-expanded")'), 'true');
  assert.equal(await find(choice(layout.partPath)), false);
  assert.deepEqual(await state(), beforeNarrow);
  await shot('pptx-ui-015-options-open-narrow-light');
  await closeOptions();

  await toggleMax(true);
  await resize(1580,960);
  await g.history('撤销');
  await g.wait(main + ':not(:disabled)', 'restore the native layout and re-enable the main command');
  await until(async () => (await g.deck()).layouts.some(item => item.partPath === layout.partPath), 'restore the deleted native layout');
  await go(1);
  await g.wait(page(1), 'make the first original slide the insertion anchor');
  await g.nextFrame();
  const beforeFinal = await state();
  assert.deepEqual(beforeFinal.ids, initial.ids);
  await focus(main);
  assert.equal(await isFocused(main), true);
  await pressSpace();
  const final = await inserted(layout.partPath, source.slides.length + 1).catch(async error => {
    const { slides } = await g.deck();
    const after = slides.map(({ id, layout }) => ({ id, layout:layout.partPath }));
    const notice = await evaluate('document.querySelector("#notice")?.textContent');
    const command = await evaluate(ui(main) + '?.outerHTML');
    throw new Error(error.message + ' · ' + JSON.stringify({ beforeFinal, after, notice, command }), { cause:error });
  });
  assert.deepEqual(final.elements.map(shape => shape.placeholder), first.elements.map(shape => shape.placeholder));

  await saveDocument();
  const path = join(project,name);
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples,'pptx-ui-015-repeated-layout-reopened.pptx'));
  const edited = unzipSync(readFileSync(path));
  for (const part of Object.keys(original).filter(part => /^ppt\/(?:slideMasters|slideLayouts|theme)\//u.test(part))) {
    assert.deepEqual(edited[part], original[part], part);
  }
  await reopenSavedOffice(name, page(1));
  await g.edit();
  const reopened = (await g.deck()).slides[1];
  assert.equal(reopened.id, final.id);
  assert.equal(reopened.layout.partPath, layout.partPath);
  assert.equal(reopened.master.partPath, layout.master.partPath);
  const rel = 'ppt/slides/_rels/' + basename(reopened.partPath) + '.rels';
  assert.ok(Buffer.from(edited[rel]).toString().includes(basename(layout.partPath)));
  await go(2);
  await g.wait(page(2),'show the reopened inserted slide');
  await g.tab('放映');
  await g.tool('从当前页放映');
  const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface[data-slide-id=' + JSON.stringify(reopened.id) + ']';
  await g.wait(stage, 'show the reloaded native layout at its correct slideshow position');
  await shot('pptx-ui-015-repeated-layout-in-actual-show');
  await g.cancel();
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pptx-ui-015-split-button-proof.json'),JSON.stringify({
    states:{idle,mainHover,mainPressed,arrowHover,arrowPressed}, narrowWidth, initial, beforeNarrow,
    first:first.id, repeated:repeated.id, reopened:reopened.id, layout:layout.partPath, master:layout.master.partPath, rel,
  },null,2)+'\n');
  passed('PPTX-UI-015 independent pointer and keyboard states, disabled remembered choice, undo redo and cold playback');
}
