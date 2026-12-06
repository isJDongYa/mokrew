import assert from 'node:assert/strict';

const drawings = 'pptx-18-canvas-geometry-and-groups.pptx';
const operations = 'pptx-01-operations-briefing.pptx';
const guides = 'pptx-10-saved-view-and-guides.pptx';
export const pptxDirectEditingFixtures = [drawings, operations, guides];

export async function checkPptxDirectEditingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mousePoint, openOffice, reopenSavedOffice, resize,
    saveDocument, shot, toggleMax, ui, until, passed } = context;
  const page = (index = 1) => `.document-body .slide-surface[data-document-page="${index}"]:not([hidden])`;
  const shape = (id, index = 1) => page(index) + ` [data-slide-shape="${id}"]`;
  const nav = index => `.office-nav [data-slide-number="${index}"]`;
  const menu = name => `[role=menuitem][aria-label="${name}"]`;
  const ribbon = '.document-ribbon:not([hidden])';
  const quick = '.office-slide-quick-tools';
  const editing = '.document-mode[aria-label="编辑"]';
  const shown = (selector, label) => until(() => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`), label);
  const preview = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const object = async (id, index = 1) => (await preview()).slides[index - 1].elements.find(item => item.id === id);
  const clickOn = async (selector, options = {}) => {
    const { button = 'left', modifiers = 0 } = options;
    const point = await mousePoint(selector);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button, buttons: button === 'left' ? 1 : 2, clickCount: 1, modifiers });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button, clickCount: 1, modifiers });
  };
  const key = async (key, windowsVirtualKeyCode) => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, code: key, windowsVirtualKeyCode });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, code: key, windowsVirtualKeyCode });
  };
  const drag = async (selector, dx, dy, observe) => {
    const start = await mousePoint(selector);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
    for (const step of [.25, .5, .75, 1]) {
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: start.x + dx * step, y: start.y + dy * step, buttons: 1 });
    }
    await observe?.();
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: start.x + dx, y: start.y + dy, button: 'left', clickCount: 1 });
  };
  const edit = async () => {
    await hit('enter editing from the default reader', editing);
    await shown(page() + ' [data-slide-shape]', 'editable drawing layer');
  };
  const go = async index => {
    await hit('navigate to slide ' + index, nav(index));
    await shown(page(index) + '[data-document-revision]', 'current slide canvas is rendered');
  };
  const positionChanges = (before, after) => [after.x - before.x, after.y - before.y];
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');

  await resize(1620, 970);
  await openOffice(drawings, page());
  await shown('.document-reading-controls:not([hidden])', 'PPTX opens in the reader');
  assert.equal(await evaluate(`Boolean(${ui(page() + ' [data-slide-shape]')})`), false);
  await edit();
  await clickOn(shape('4'));
  await shown(quick + ' button[aria-label="图层顺序"]', 'selected object shows a workbench popup');
  await clickOn(shape('4'), { button: 'right' });
  await shown(menu('编辑文字'), 'right-click has object editing commands');
  await shown(menu('添加到会话'), 'right-click retains the workbench reference action');
  await key('Escape', 27);
  await clickOn(shape('5'), { modifiers: 8 });
  await shown(quick + ' button[aria-label="对齐对象"]', 'multiple selected shapes show the arrange toolbar');
  const original = [(await object('4')).bounds, (await object('5')).bounds];
  await drag(shape('4'), 46, 55);
  await until(async () => (await object('5')).bounds.y !== original[1].y, 'the other selected shape moves in the same drag');
  const moved = [(await object('4')).bounds, (await object('5')).bounds];
  assert.deepEqual(positionChanges(original[0], moved[0]), positionChanges(original[1], moved[1]));
  await settle();

  await clickOn(shape('4'));
  const peerX = (await object('5')).bounds.x;
  const pageWidth = await evaluate(ui(page()) + '.getBoundingClientRect().width');
  const delta = (peerX - moved[0].x) / (await preview()).slideSize.width * pageWidth;
  await drag(shape('4'), delta + 2, 0, () => shown(page() + ' .office-slide-smart-guide[data-orientation="vertical"]',
    'alignment guide appears while dragging near another shape'));
  await until(async () => (await object('4')).bounds.x === peerX, 'drag snaps to the other shape edge');
  await settle();

  await clickOn(shape('4'));
  const rotate = shape('4') + ' button.office-slide-rotate-handle';
  await shown(rotate, 'selected shape has a rotation handle');
  await drag(rotate, 43, 14);
  const rotated = await until(async () => {
    const angle = (await object('4')).rotation;
    return Math.abs(angle) > 10 && angle < 180 ? angle : undefined;
  }, 'rotation changes the native transform');
  await settle();

  await hit('reselect the rotated text shape', shape('4'));
  await evaluate(ui(shape('4')) + '.focus()');
  await key('F2', 113);
  const inline = shape('4') + ' textarea.document-inline-input';
  await shown(inline, 'shape enters inline editing');
  await evaluate(ui(inline) + '.setSelectionRange(0, 6)');
  await shown(quick + ' button[aria-label="斜体"]', 'text selection shows inline formatting');
  await hit('apply italic to the selected text', quick + ' button[aria-label="斜体"]');
  await until(async () => (await object('4')).textBody.paragraphs[0].runs.some(run => run.text === 'Intake' && run.italic),
    'format modifies only the selected native runs');
  await saveDocument();
  await reopenSavedOffice(drawings, page());
  assert.equal((await object('4')).rotation, rotated);
  assert.equal((await object('5')).bounds.y, moved[1].y);
  assert.ok((await object('4')).textBody.paragraphs[0].runs.some(run => run.text === 'Intake' && run.italic));
  await toggleMax(false);

  await openOffice(operations, page());
  await edit();
  await go(3);
  const table = (await preview()).slides[2].elements.find(item => item.type === 'table');
  const border = (axis, index) => shape(table.id, 3) + ` button[data-table-edge="${axis}"][data-index="${index}"]`;
  await shown(border('column', 0), 'table column border can be dragged');
  await drag(border('column', 0), 35, 0);
  const resizedColumns = await until(async () => {
    const next = await object(table.id, 3);
    return next.columns[0].width > table.columns[0].width ? next : undefined;
  }, 'table column is resized by dragging its internal edge');
  assert.equal(resizedColumns.columns[0].width + resizedColumns.columns[1].width, table.columns[0].width + table.columns[1].width);
  assert.equal(resizedColumns.bounds.x, table.bounds.x);
  await settle();
  await drag(border('row', 0), 0, 17);
  const resizedRows = await until(async () => {
    const next = await object(table.id, 3);
    return next.rows[0].height > table.rows[0].height ? next : undefined;
  }, 'table row is resized by dragging its internal edge');
  assert.equal(resizedRows.rows[1].height, table.rows[1].height);
  assert.ok(resizedRows.bounds.height > table.bounds.height);

  await go(9);
  const picture = (await preview()).slides[8].elements.find(item => item.type === 'image');
  await clickOn(shape(picture.id, 9));
  const crop = quick + ' [aria-label="在画布上裁剪"]';
  await shown(crop, 'picture toolbar exposes cropping');
  await clickOn(crop);
  const left = shape(picture.id, 9) + ' .office-slide-crop-handle[data-x="left"][data-y="center"]';
  await shown(left, 'picture shows a crop frame');
  await shot('pptx-direct-editing-crop-start');
  await drag(left, 46, 0);
  await shot('pptx-direct-editing-crop-preview');
  assert.deepEqual((await object(picture.id, 9)).crop, picture.crop);
  const applyCrop = quick + ' button[aria-label="应用裁剪"]';
  await shown(applyCrop, 'apply crop remains available after dragging');
  await clickOn(applyCrop);
  const cropped = await until(async () => {
    const next = await object(picture.id, 9);
    return next.crop?.left > (picture.crop?.left ?? 0) ? next : undefined;
  }, 'canvas crop writes the native clip');
  assert.ok(cropped.bounds.width < picture.bounds.width);
  const { revision } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
  await until(() => evaluate(`${ui(page(9))}?.dataset.documentRevision === ${JSON.stringify(String(revision))}`),
    'the editor renders the cropped revision before navigating');

  await clickOn(nav(2));
  await clickOn(nav(4), { modifiers: 8 });
  await shown(nav(2) + '[aria-pressed="true"]', 'first slide in thumbnail selection');
  await shown(nav(3) + '[aria-pressed="true"]', 'range includes the intermediate thumbnail');
  await clickOn(nav(4), { button: 'right' });
  assert.equal(await evaluate(`Array.from(document.querySelectorAll('.office-nav [aria-pressed="true"][data-slide-number]'),
    row => Number(row.dataset.slideNumber)).join(',')`), '2,3,4');
  const hideSlides = menu('隐藏幻灯片') + ':not(:disabled)';
  await shown(hideSlides, 'context menu can hide the whole thumbnail selection');
  await clickOn(hideSlides);
  await until(async () => {
    const message = await evaluate("document.querySelector('#notice')?.textContent?.trim()");
    assert.ok(!message, message);
    return (await preview()).slides.slice(1, 4).every(slide => slide.hidden);
  }, 'hide the selected slides together');
  assert.equal((await preview()).slides[0].hidden, false);
  await saveDocument();
  await reopenSavedOffice(operations, page());
  const savedPicture = await object(picture.id, 9);
  assert.deepEqual(savedPicture.crop, cropped.crop);
  assert.deepEqual(savedPicture.bounds, cropped.bounds);
  assert.equal(savedPicture.locks?.noChangeAspect, picture.locks?.noChangeAspect);
  assert.deepEqual((await object(table.id, 3)).rows.map(row => row.height), resizedRows.rows.map(row => row.height));
  assert.ok((await preview()).slides.slice(1, 4).every(slide => slide.hidden));
  await toggleMax(false);

  await openOffice(guides, page());
  await edit();
  if (!(await preview()).viewProperties.showGuides) {
    await hit('open view controls', ribbon + ' [role=tab][aria-label="视图"]');
    await hit('show the guide lines', ribbon + ' button[aria-label="显示参考线"]');
  }
  const guide = page() + ' .office-slide-guide-drag[data-orientation="vertical"]';
  await shown(guide, 'the authored vertical guide can be dragged');
  const oldGuide = (await preview()).viewProperties.guides.find(guide => guide.orientation === 'vertical').position;
  await drag(guide, 33, 0);
  const nextGuide = await until(async () => (await preview()).viewProperties.guides.find(guide => guide.orientation === 'vertical'
    && guide.position > oldGuide), 'the reference line keeps its dragged position');
  await saveDocument();
  await reopenSavedOffice(guides, page());
  assert.ok((await preview()).viewProperties.guides.some(guide => guide.orientation === 'vertical' && guide.position === nextGuide.position));
  passed('PPTX direct slide editing gestures and shortcuts');
}
