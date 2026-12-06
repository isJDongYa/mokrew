import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const source = 'pptx-19-object-clipboard-and-trigger.pptx';
const target = 'pptx-18-canvas-geometry-and-groups.pptx';
const chartSource = 'pptx-07-tables-and-charts.pptx';
const painter = 'pptx-20-object-painters-and-drawing.pptx';
export const pptxClipboardFixtures = [source, target, chartSource, painter];
const names = ['Transfer trigger', 'Transfer destination', 'Transfer path', 'Transfer diagram'];
const surface = '.document-body .slide-surface:not([hidden])';
const paper = page => surface + '[data-document-page=' + JSON.stringify(String(page)) + ']';
const drawing = (page, id) => paper(page) + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const ribbon = '.document-ribbon:not([hidden]) ';
const cue = id => '.office-slideshow[open] [data-presentation-shape=' + JSON.stringify(id) + ']';

export async function checkPptxClipboardDesktop(context) {
  const { activeDocument, call, evaluate, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const deck = async () => (await host.runtime.dispatch('document.preview',
    { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const read = name => readFileSync(join(project, name));
  const visible = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    if (!node?.getClientRects().length) return false;
    const box = node.getBoundingClientRect();
    return Boolean(node.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2)));
  })()`);
  const pointer = async (selector, label) => {
    await until(() => visible(selector), label);
    await mouseClick(selector);
  };
  const control = label => pointer(ribbon + button(label), 'click ' + label);
  const tab = label => pointer(ribbon + '[role=tab][aria-label=' + JSON.stringify(label) + ']', 'show ' + label);
  const edit = () => pointer(button('编辑') + '.document-mode', 'enter editable presentation');
  const nav = async page => {
    const selector = '.office-nav .office-nav-item[data-slide-number=' + JSON.stringify(String(page)) + ']';
    await pointer(selector, 'navigate to visible slide ' + page);
    await until(() => evaluate('Boolean(' + ui(selector + '[aria-current=page]') + ')'), 'make slide current ' + page);
  };
  const select = async (page, items) => {
    await tab('视图');
    await control('选择窗格');
    for (const [index, item] of items.entries()) {
      const row = '.office-properties:not([hidden]) [data-slide-object=' + JSON.stringify(item.id) + '] ' + button(item.name);
      await until(() => visible(row), 'select source drawing ' + item.id);
      const position = await mousePoint(row);
      const modifiers = index > 0 ? 8 : 0;
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...position, button: 'left', buttons: 1, clickCount: 1, modifiers });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...position, button: 'left', clickCount: 1, modifiers });
    }
    await pointer('.office-properties:not([hidden]) ' + button('关闭窗格'), 'close the drawing selector');
    await tab('开始');
    const selected = items.map(item => drawing(page, item.id));
    await until(() => evaluate(`${JSON.stringify(selected)}.every(selector =>
      document.querySelector(selector)?.classList.contains('office-active-object'))`), 'select every source identity on the actual page');
  };
  const copy = async () => {
    await control('复制');
    await until(() => visible(ribbon + button('粘贴')), 'publish the source clipboard before leaving the slide');
  };
  const paste = () => control('粘贴');
  const pictureReady = id => until(() => evaluate(`${ui(drawing(2, id) + ' img')}?.naturalWidth === 288`),
    'paint the copied original bitmap from its staged or reopened resource');
  const items = slide => names.map(name => slide.elements.find(item => item.name === name));
  const copiedItems = async () => {
    try {
      return await until(async () => {
        const page = (await deck()).slides[1];
        const copied = items(page);
        if (copied.some(item => !item)) return;
        return await evaluate(`${JSON.stringify(copied.map(item => drawing(2, item.id)))}.every(selector => document.querySelector(selector)?.getClientRects().length)`)
          ? { page, copied } : undefined;
      }, 'paint all copied native shapes on the destination slide');
    } catch (error) {
      const page = (await deck()).slides[1];
      const state = await evaluate(`({ message: document.querySelector('#status')?.innerText,
        notices: [...document.querySelectorAll('[role=alert]')].map(node => node.innerText) })`);
      await shot('checklist-pptx-clipboard-diagnostic');
      throw new Error(JSON.stringify({ shapes: page.elements.map(item => [item.id, item.name]), ...state }), { cause: error });
    }
  };
  const showEffect = async ({ copied }) => {
    const [trigger, imageTarget] = copied;
    await tab('放映');
    await control('从当前页放映');
    await until(() => evaluate(`${ui(cue(trigger.id))}?.getAttribute('role') === 'button'
        && ${ui(cue(imageTarget.id))}?.style.opacity === '0'`), 'wait for the newly pasted trigger and hidden destination');
    await pointer(cue(trigger.id), 'trigger the pasted target by clicking the remapped drawing');
    await until(() => evaluate(`${ui(cue(imageTarget.id))}?.getAnimations().some(animation =>
      animation.effect.getTiming().duration === 725 && animation.effect.getTiming().delay === 150)`),
      'start the pasted animation with the recorded duration and delay');
    await until(() => evaluate(`Number(getComputedStyle(${ui(cue(imageTarget.id))}).opacity) > .99`),
      'finish the pasted trigger animation visibly');
    await shot('checklist-pptx-clipboard-trigger-cold');
    await pointer('.office-slideshow[open] ' + button('关闭'), 'close the slideshow');
  };
  const check = ({ page, copied }) => {
    const [trigger, receiver, connector, bitmap] = copied;
    assert.deepEqual(connector.startConnection, { shapeId: trigger.id, index: 1 });
    assert.deepEqual(connector.endConnection, { shapeId: receiver.id, index: 3 });
    assert.equal(bitmap.clickAction.target, 'https://example.org/dispatch');
    const timing = page.animations.find(effect => effect.targetShapeId === receiver.id);
    assert.deepEqual([timing.trigger, timing.triggerShapeId, timing.durationMs, timing.delayMs], ['shapeClick', trigger.id, 725, 150]);
    return { copied: copied.map(item => item.id), endpoints: [connector.startConnection, connector.endConnection], timing,
      picture: { resource: bitmap.resourceId, link: bitmap.clickAction.target } };
  };
  const onlyDestination = (origin, revised, sourcePart) => {
    const before = unzipSync(origin), after = unzipSync(revised);
    assert.deepEqual(after[sourcePart], before[sourcePart]);
  };
  const chartPainted = (page, id) => until(() => evaluate(`(() => {
    const canvas = ${ui(drawing(page, id) + ' canvas.office-chart')};
    if (!canvas?.width || !canvas.height) return false;
    const pixels = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data;
    const colors = new Set();
    for (let index = 0; index < pixels.length && colors.size < 12; index += 104) {
      if (pixels[index + 3]) colors.add([pixels[index], pixels[index + 1], pixels[index + 2]].join(','));
    }
    return colors.size >= 12;
  })()`), 'paint the pasted native chart with nonempty series pixels');

  await resize(1560, 950);
  await openOffice(source, paper(1));
  await edit();
  const sourceBytes = read(source);
  const sourcePage = (await deck()).slides[0];
  await select(1, items(sourcePage));
  await copy();
  await nav(2);
  await paste();
  const within = await copiedItems();
  const sameLive = check(within);
  await pictureReady(within.copied[3].id);
  assert.deepEqual(read(source), sourceBytes);
  await shot('checklist-pptx-clipboard-same-live');
  await saveDocument();
  const withinSaved = read(source);
  onlyDestination(sourceBytes, withinSaved, sourcePage.partPath);
  await reopenSavedOffice(source, surface);
  await edit();
  await nav(2);
  const withinCold = await copiedItems();
  assert.deepEqual(check(withinCold), sameLive);
  await pictureReady(withinCold.copied[3].id);
  await shot('checklist-pptx-clipboard-same-cold');
  await toggleMax(false);

  await openOffice(target, surface);
  await edit();
  await nav(2);
  const foreignBytes = read(target);
  const foreignOrigin = (await deck()).slides[0].partPath;
  await tab('开始');
  await paste();
  const across = await copiedItems();
  const crossLive = check(across);
  await pictureReady(across.copied[3].id);
  assert.deepEqual(read(target), foreignBytes);
  await shot('checklist-pptx-clipboard-cross-live');
  await saveDocument();
  const acrossSaved = read(target);
  onlyDestination(foreignBytes, acrossSaved, foreignOrigin);
  await reopenSavedOffice(target, surface);
  await edit();
  await nav(2);
  const acrossCold = await copiedItems();
  assert.deepEqual(check(acrossCold), crossLive);
  await pictureReady(acrossCold.copied[3].id);
  await shot('checklist-pptx-clipboard-cross-cold');
  await showEffect(acrossCold);
  await toggleMax(false);

  await openOffice(chartSource, surface);
  await edit();
  const chartModel = await deck();
  const initialChartIndex = chartModel.slides.findIndex(page => page.elements.some(item => item.type === 'chart'));
  const initialChart = chartModel.slides[initialChartIndex].elements.find(item => item.type === 'chart');
  await nav(initialChartIndex + 1);
  await chartPainted(initialChartIndex + 1, initialChart.id);
  await select(initialChartIndex + 1, [initialChart]);
  await copy();
  await toggleMax(false);
  await openOffice(target, surface);
  await nav(2);
  await tab('开始');
  await paste();
  const latestChart = () => (deck().then(model => model.slides[1].elements.find(item => item.type === 'chart' && item.partPath !== initialChart.partPath)));
  const chart = await until(latestChart, 'commit a transferred native chart without flattening to an image');
  assert.deepEqual(chart.series, initialChart.series);
  assert.equal(chart.editableData, true);
  await chartPainted(2, chart.id);
  await shot('checklist-pptx-clipboard-chart-live');
  await saveDocument();
  const chartSaved = read(target);
  await reopenSavedOffice(target, surface);
  await edit();
  await nav(2);
  const chartCold = await until(latestChart, 'recover the transferred native chart after opening persisted bytes');
  assert.deepEqual(chartCold.series, chart.series);
  await chartPainted(2, chartCold.id);
  await shot('checklist-pptx-clipboard-chart-cold');
  await toggleMax(false);

  await openOffice(painter, paper(1));
  await edit();
  const originalPainter = read(painter);
  const [paintingSource, paintingTarget] = (await deck()).slides;
  const authored = paintingSource.elements.find(item => item.name === 'Release design');
  const receiving = paintingTarget.elements.find(item => item.name === 'Receiving target');
  await nav(1);
  await select(1, [authored]);
  await tab('动画');
  if (await visible(ribbon + button('动画刷'))) await control('动画刷');
  else {
    await pointer('button.office-group-trigger[aria-label="对象动画"]', 'open the compact object animation controls');
    await pointer('.office-group-popup ' + button('动画刷'), 'activate the native animation brush');
  }
  await until(() => evaluate('Boolean(' + ui('.document-body[data-slide-brush="animation"]') + ')'), 'arm the animation brush');
  await nav(2);
  await pointer(drawing(2, receiving.id), 'paint the original native timing onto the receiving shape');
  const brush = await until(async () => {
    const latest = (await deck()).slides[1].animations;
    const copied = latest.find(item => item.targetShapeId === receiving.id && item.durationMs === 860 && item.delayMs === 120);
    return copied && latest;
  }, 'observe the source effect and duration in the current AST before save');
  assert.deepEqual(brush[1], paintingTarget.animations[1]);
  assert.deepEqual(read(painter), originalPainter);
  await shot('checklist-pptx-animation-painter-live');
  await saveDocument();
  const painterSaved = read(painter);
  onlyDestination(originalPainter, painterSaved, paintingSource.partPath);
  await reopenSavedOffice(painter, surface);
  await edit();
  await nav(2);
  const brushCold = (await deck()).slides[1].animations;
  assert.deepEqual(brushCold, brush);
  await tab('放映');
  await control('从当前页放映');
  await until(() => evaluate(`${ui(cue(receiving.id))}?.style.opacity === '0'`), 'wait for the painted entrance after cold opening');
  await pointer('.office-slideshow[open] ' + button('下一页'), 'perform the first cue of the saved painted animation');
  await until(() => evaluate(`${ui(cue(receiving.id))}?.getAnimations().some(item => item.effect.getTiming().duration === 860
    && item.effect.getTiming().delay === 120)`), 'see the cold animation run with 860ms duration and 120ms delay');
  await until(() => evaluate(`Number(getComputedStyle(${ui(cue(receiving.id))}).opacity) > .99`), 'see the cold animation finish');
  await shot('checklist-pptx-animation-painter-cold');
  await pointer('.office-slideshow[open] ' + button('关闭'), 'close the painted slideshow');
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-19-paste-next-page-desktop-cold.pptx'), withinSaved);
    writeFileSync(join(savedChecklistSamples, 'pptx-19-cross-file-paste-desktop-cold.pptx'), acrossSaved);
    writeFileSync(join(savedChecklistSamples, 'pptx-07-chart-paste-desktop-cold.pptx'), chartSaved);
    writeFileSync(join(savedChecklistSamples, 'pptx-20-animation-painter-desktop-cold.pptx'), painterSaved);
    writeFileSync(join(savedChecklistSamples, 'clipboard-proof.json'), JSON.stringify({
      sameLive, sameCold: check(withinCold), crossLive, crossCold: check(acrossCold),
      chart: { id: chart.id, series: chart.series.length, workbook: chart.sourceWorkbook.partPath, coldId: chartCold.id },
      brush, brushCold,
    }, null, 2) + '\n');
  }
  passed('PPTX-E119', 'PPTX-E120', 'PPTX-E122', 'PPTX-E123', 'PPTX-E124');
}
