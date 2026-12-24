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
import { copyFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const layers = 'pptx-02-shapes-groups-and-layering.pptx';
const ink = 'pptx-68-editable-ink-and-show-annotations.pptx';
const readingOrder = 'pptx-27-decorative-reading-order-and-group-layers.pptx';
export const pptxDrawingOrderFixtures = [layers, ink, readingOrder];
const page = '.office-center .document-body [data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
const shape = id => page + ' [data-slide-shape="' + id + '"]';
const light = [220, 239, 235];
const bronze = [231, 189, 128];

export async function checkPptxDrawingOrderDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf } = context;
  const enterEdit = () => hit('edit the native PowerPoint drawing', button('编辑') + '.document-mode');
  const view = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const canvasIds = () => evaluate(`[...${ui(page)}.children].flatMap(node => node.dataset.slideTextObject?.startsWith('slide:')
    ? [node.dataset.slideTextObject.slice(6)] : [])`);
  const waitOrder = expected => until(async () => {
    const model = await view();
    if (model.slides[0].elements.map(item => item.id).join(',') !== expected) return false;
    return (await canvasIds()).join(',') === expected;
  }, 'publish the same new order in the AST and the painted canvas');
  const saveWitness = (name, suffix) => {
    if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, suffix + '.pptx'));
  };

  async function waitPaint(expected) {
    const slideSize = (await view()).slideSize;
    const relative = { x: 3_820_000 / slideSize.width, y: 4_200_000 / slideSize.height };
    const context = createCanvas(1, 1).getContext('2d');
    let sample;
    try {
      await until(async () => {
        const at = await evaluate(`(() => {
          const rect = ${ui(page)}.getBoundingClientRect();
          const x = rect.left + rect.width * ${relative.x};
          const y = rect.top + rect.height * ${relative.y};
          return { x, y, width: innerWidth, height: innerHeight };
        })()`);
        // Capture the compositor output before mapping CSS coordinates to physical pixels.
        const capture = await call('Page.captureScreenshot', { format: 'png' });
        const image = await loadImage(Buffer.from(capture.data, 'base64'));
        const x = Math.floor(at.x * image.width / at.width), y = Math.floor(at.y * image.height / at.height);
        assert.ok(x >= 0 && x < image.width && y >= 0 && y < image.height, JSON.stringify(at));
        context.clearRect(0, 0, 1, 1);
        context.drawImage(image, x, y, 1, 1, 0, 0, 1, 1);
        const rgba = [...context.getImageData(0, 0, 1, 1).data];
        sample = { at, x, y, width: image.width, height: image.height, rgba };
        return rgba[3] === 255 && expected.every((color, index) => Math.abs(rgba[index] - color) <= 3);
      }, 'paint the physically topmost shape at the overlap');
    } catch (cause) {
      await shot('pptx-order-overlap-failure');
      throw new Error('Expected overlap '+expected+' at '+JSON.stringify(sample), { cause });
    }
    return sample.rgba.slice(0, 3);
  }

  async function move(id, action) {
    await hit('select the drawing to move', shape(id));
    await hit('display object formatting', ribbon + ' [data-office-tab=shape]');
    await hit('show the four native layer changes', ribbon + ' ' + button('图层顺序'));
    await hit(action, '[role="menuitem"][aria-label=' + JSON.stringify(action) + ']');
  }

  async function readingLabels(selector = page) {
    const { root } = await call('DOM.getDocument', { depth: 0 });
    const { nodeId } = await call('DOM.querySelector', { nodeId: root.nodeId, selector });
    const { node } = await call('DOM.describeNode', { nodeId });
    const { nodes } = await call('Accessibility.getFullAXTree');
    const index = new Map(nodes.map(item => [item.nodeId, item]));
    function gather(item) {
      if (!item) return [];
      const audible = !item.ignored && ['StaticText', 'image', 'link'].includes(item.role?.value);
      return [...(audible && item.name?.value ? [item.name.value] : []),
        ...(item.childIds ?? []).flatMap(child => gather(index.get(child)))];
    }
    return gather(nodes.find(item => item.backendDOMNodeId === node.backendNodeId));
  }

  await resize(1640, 980);
  await openOffice(layers, page);
  const cases = [
    ['上移一层','9,2,3,4,6,5,7,8',light,'up','PPTX-E104'],
    ['下移一层','9,2,3,4,5,6,7,8',bronze,'down','PPTX-E105'],
    ['置于顶层','9,2,3,4,6,7,8,5',light,'front','PPTX-E106'],
    ['置于底层','5,9,2,3,4,6,7,8',bronze,'back','PPTX-E107'],
  ];
  const results = [];
  for (const [caption, order, color, name, item] of cases) {
    await enterEdit();
    const before=(await canvasIds()).join(',');
    await move('5', caption);
    await waitOrder(order);
    await hit('undo '+caption,'.office-quick-actions '+button('撤销')+':not(:disabled)');
    await waitOrder(before);
    await hit('redo '+caption,'.office-quick-actions '+button('重做')+':not(:disabled)');
    await waitOrder(order);
    await saveDocument();
    await reopenSavedOffice(layers, page);
    await waitOrder(order);
    results.push({ item, order, pixel: await waitPaint(color) });
    await shot('pptx-02-drawing-order-' + name + '-reopened');
    saveWitness(layers, 'pptx-02-drawing-order-' + name + '-desktop');
    passed(item);
  }
  await toggleMax(false);

  await openOffice(ink, page);
  await enterEdit();
  await move('4', '置于顶层');
  const inkOrder = '8,2,3,5,6,7,70,4';
  await waitOrder(inkOrder);
  await saveDocument();
  await reopenSavedOffice(ink, page);
  await waitOrder(inkOrder);
  const stroke = ui(page + ' [data-slide-text-object="slide:70"] svg path, ' + page + ' [data-slide-text-object="slide:70"] svg polyline');
  await until(() => evaluate('Boolean(' + stroke + ')'), 'render the original native ink after reordering its wrapper');
  await shot('pptx-68-drawing-order-ink-wrapper-reopened');
  saveWitness(ink, 'pptx-68-drawing-order-ink-wrapper-desktop');
  passed('PPTX-E515');
  await toggleMax(false);

  await openOffice(readingOrder, page);
  const route = 'Main concourse route guide with an inset key for Gate A.';
  const closure = 'Temporary closure overlay: South crossing closed.';
  await call('Accessibility.enable');
  const accessibleOrder = async () => (await readingLabels()).filter(label => label === route || label === closure);
  await until(async () => (await accessibleOrder()).join() === [route, closure].join(), 'read the original accessibility tree order');
  await enterEdit();
  await hit('display the review ribbon', tab('审阅'));
  await hit('open assistive reading order', ribbon + ' ' + button('阅读顺序'));
  const group = '[data-slide-object="22"][data-slide-reading-order]';
  await hit('bring the overlay before the previous readable group', group + ' ' + button('提到前面朗读'));
  const order = '66,29,99,22,43,23,59';
  await waitOrder(order);
  await saveDocument();
  await reopenSavedOffice(readingOrder, page);
  await waitOrder(order);
  await until(async () => (await accessibleOrder()).join() === [closure, route].join(), 'read the saved accessibility tree order');
  const accessible = await accessibleOrder();
  const pageTwo = '.office-center .document-body .slide-surface[data-document-page="2"]:not([hidden])';
  const link = pageTwo + ' [data-slide-text-object="slide:58"]';
  await valueOf('.slide-picker', '2');
  const keyboard = await until(() => evaluate(`(() => {
    const target = ${ui(link)};
    if (!target) return;
    target.focus({preventScroll:true});
    return { focused: document.activeElement === target, tabIndex: target.tabIndex, label: target.getAttribute('aria-label') };
  })()`), 'reach the informative linked illustration on page two');
  assert.equal(keyboard.focused, true);
  assert.equal(keyboard.tabIndex, 0);
  assert.match(keyboard.label, /Gate A picture legend/u);
  assert.ok((await readingLabels(pageTwo)).some(label => label.includes('Gate A picture legend')));
  for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 });
  await until(() => evaluate(ui('.slide-picker') + '?.value === "3"'), 'activate the authored link with a real keyboard event');
  await valueOf('.slide-picker', '1');
  await until(async () => (await accessibleOrder()).join() === [closure, route].join(), 'return to the reopened order on the original slide');
  await enterEdit();
  await hit('display the reopened review ribbon', tab('审阅'));
  await hit('open the saved reading order', ribbon + ' ' + button('阅读顺序'));
  const spoken = await evaluate(`[...document.querySelectorAll('[data-slide-reading-order]')]
    .filter(row=>row.dataset.slideReadingOrder).map(row=>row.dataset.slideObject).join(',')`);
  assert.equal(spoken, '66,29,22,43,59');
  await shot('pptx-27-drawing-order-reading-pane-reopened');
  saveWitness(readingOrder, 'pptx-27-drawing-order-reading-pane-desktop');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-drawing-order-observations.json'),
    JSON.stringify({ layers: results, inkOrder, spoken, accessible, keyboard }, null, 2) + '\n');
  passed('PPTX-E207');
  await toggleMax(false);
}
