import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const name = 'pdf-47-viewport-physical-scale.pdf';
const reader = '.document-reading-controls:not([hidden])';
const viewport = '.document-body.pdf-document';
const ribbon = '.document-ribbon:not([hidden])';
const pageField = reader + ' input[type=number]';
const scaleField = reader + ' input[data-zoom]';
const page = number => `${viewport} .pdf-stage[data-page="${number}"]:not([hidden])`;
const paper = number => page(number) + ' canvas.pdf-page';
const textWitness = 'C. Engineering sheet at UserUnit 2';
export const pdfViewportFixtures = [name];

export async function checkPdfViewportDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, valueOf, resize, project, savedChecklistSamples, host, call, ui, mouseClick } = context;
  const path = join(project, name);
  const original = readFileSync(path);
  const mode = label => hit(label + ' PDF', 'button.document-mode[aria-label=' + JSON.stringify(label) + ']');
  const tool = label => hit(label, reader + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const native = async number => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), page: number })).content;
  const rect = selector => evaluate(ui(selector) + '?.getBoundingClientRect().toJSON()');
  const settled = label => until(() => evaluate(ui('.pdf-page-status') + '?.textContent.includes(' + JSON.stringify(label) + ')'), 'show the physical page and logical label for ' + label);
  const goto = async number => {
    await valueOf(pageField, String(number));
    await settled('SHEET-' + (number + 6));
    await until(() => evaluate('Boolean(' + ui(paper(number)) + ')'), 'render physical page ' + number);
  };
  const closeTo = (actual, expected, tolerance = 2) => Math.abs(actual - expected) <= tolerance;
  const theme = async label => {
    await hit('open management center', '#activity button[aria-label="管理中心"]');
    const preferences = '.management-home button[aria-label="设置"]';
    if (await evaluate('Boolean(' + ui(preferences) + ')')) await hit('open preferences', preferences);
    await hit('show general appearance options', '.settings-tabs button[aria-label="常规"]');
    await hit(label, '.theme-options button[aria-label=' + JSON.stringify(label) + ']');
    await hit('save the local test preferences', '.management-footer .primary-button');
    await hit('return to the PDF', '.management-header button[aria-label="关闭管理中心"]');
    await until(() => evaluate('Boolean(' + ui(paper(1)) + ')'), 'paint the PDF after the theme change');
  };
  function pixels(number, positions) {
    return evaluate(`(() => {
      const canvas = ${ui(paper(number))};
      const image = canvas.getContext('2d');
      return ${JSON.stringify(positions)}.map(([x,y]) =>
        Array.from(image.getImageData(Math.round(canvas.width*x),Math.round(canvas.height*y),1,1).data));
    })()`);
  }
  const anchor = () => evaluate(`(() => {
    const view = ${ui(viewport)};
    const bounds = view.getBoundingClientRect();
    const page = ${ui(page(3))}.getBoundingClientRect();
    return { x: (bounds.left + view.clientWidth/2 - page.left)/page.width, y: (bounds.top + 8 - page.top)/page.height,
      left: view.scrollLeft, top: view.scrollTop, width: view.clientWidth, height: view.clientHeight };
  })()`);

  await resize(1536, 950);
  await openOffice(name, paper(1));
  await settled('SHEET-7');
  await tool('适应宽度');
  const width = await evaluate(ui(viewport) + '.clientWidth');
  const fittedWidths = [(await rect(page(1))).width, (await rect(page(2))).width];
  assert.ok(fittedWidths.every(paper => closeTo(paper, width - 24, 4)), JSON.stringify({ width, fittedWidths }));
  await tool('适应整页');
  const fitted = await rect(page(1));
  assert.ok(fitted.height <= (await rect(viewport)).height && fitted.height > (await rect(viewport)).height - 36);
  await tool('原始大小');
  const physical = await rect(page(1));
  assert.ok(closeTo(physical.width, 240 * 4 / 3));
  assert.ok(closeTo(physical.height, 400 * 4 / 3));
  assert.equal(await evaluate(ui('.pdf-zoom-status') + '.textContent'), '100%');
  assert.equal(await evaluate(ui('.pdf-page-status') + '.textContent'), '1 / 3 · SHEET-7');
  const samples = await pixels(1, [[.02,.02],[.15,.15]]);
  assert.deepEqual(samples[0], [255,255,255,255], 'the page crop clips the colored outer media border');
  assert.ok(samples[1].every((channel, index) => closeTo(channel, [46,130,189,255][index], 3)), JSON.stringify(samples));
  await theme('浅色');
  const light = await pixels(1, [[.15,.15]]);
  await theme('深色');
  assert.equal(await evaluate('document.documentElement.dataset.theme'), 'dark');
  assert.deepEqual(await pixels(1, [[.15,.15]]), light);
  assert.equal(await evaluate('getComputedStyle(' + ui(paper(1)) + ').filter'), 'none');
  await shot('checklist-pdf-47-crop-and-paper-color');
  passed('PDF-R012','PDF-R013','PDF-R014','PDF-R026','PDF-R027','PDF-R034','PDF-R037','PDF-V119');

  await goto(2);
  const rotated = await rect(page(2));
  assert.ok(closeTo(rotated.width, 320 * 4 / 3) && closeTo(rotated.height, 540 * 4 / 3));
  await goto(3);
  const engineering = await native(3);
  assert.equal(engineering.pageSizes[2].userUnit, 2);
  assert.ok(closeTo((await rect(page(3))).width, 800 * 4 / 3));
  assert.ok(closeTo((await rect(page(3))).height, 1000 * 4 / 3));
  await tool('单页查看');
  await valueOf(scaleField, '200');
  await until(() => evaluate(ui('.pdf-zoom-status') + '.textContent === "200%"'), 'report custom zoom in the footer');
  assert.ok(closeTo((await rect(page(3))).width, 800 * 4 / 3 * 2));
  await tool('拖动画布');
  const area = await rect(viewport);
  const beforePan = await anchor();
  const start = { x: Math.round(area.left + area.width / 2), y: Math.round(area.top + area.height / 2) };
  await until(() => evaluate(`Boolean(document.elementFromPoint(${start.x},${start.y})?.closest('.pdf-document[data-pdf-pan] .pdf-stage[data-page="3"]'))`), 'the zoomed paper receives hand-tool input');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...start });
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button:'left', buttons:1, clickCount:1 });
  await until(() => evaluate("Boolean(document.querySelector('.pdf-document[data-pdf-panning]'))"), 'capture the actual hand-tool pointer');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: start.x - 96, y: start.y - 170, button:'left', buttons:1 });
  const panned = await until(async () => {
    const next = await anchor();
    return next.left > beforePan.left + 70 && next.top > beforePan.top + 140 && next;
  }, 'pan the actual paper in both directions');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: start.x - 96, y: start.y - 170, button:'left', buttons:0, clickCount:1 });
  await tool('拖动画布');
  await valueOf(scaleField, '250');
  await until(() => evaluate(ui('.pdf-zoom-status') + '?.textContent === "250%"'), 'apply the new zoom factor');
  const zoomed = await anchor();
  assert.ok(closeTo(zoomed.x, panned.x, .025) && closeTo(zoomed.y, panned.y, .025), JSON.stringify({ panned, zoomed }));
  await resize(1190, 850);
  const dock = await until(async () => {
    const now = await anchor();
    return now.width < zoomed.width && closeTo(now.x, panned.x, .025) && closeTo(now.y, panned.y, .025) && now;
  }, 'resize the PDF dock and keep its current page coordinates');
  await tool('连续查看');
  await settled('SHEET-9');
  const continuous = await anchor();
  assert.ok(closeTo(continuous.x, dock.x, .025) && closeTo(continuous.y, dock.y, .025), JSON.stringify({ dock, continuous }));
  await tool('顺时针旋转视图');
  await until(() => evaluate(ui(page(3) + ' .pdf-surface') + '?.style.transform.includes("rotate(90deg)")'), 'rotate the presentation surface while keeping the PDF source');
  assert.ok(closeTo((await rect(page(3))).width, 1000 * 4 / 3 * 2.5));
  assert.equal((await native(3)).pageSizes[2].rotation, 0);
  assert.deepEqual(readFileSync(path), original, 'reader rotation and zoom leave the source file intact');
  await tool('逆时针旋转视图');
  await until(() => evaluate(ui(page(3) + ' .pdf-surface') + '?.style.transform.includes("rotate(0deg)")'), 'restore source orientation');
  await tool('适应整页');
  await goto(1);
  await shot('checklist-pdf-47-physical-mixed-page-views');
  passed('PDF-R015','PDF-R016','PDF-R017','PDF-R018','PDF-R019','PDF-R033','PDF-R036','PDF-V128','PDF-V129','PDF-V138');

  await mode('编辑');
  const glyph = page(3) + ' .pdf-text [data-office-pdf-text]';
  await hit('jump to the third editable thumbnail', '.office-nav [data-office-pdf-page="3"]');
  const title = glyph + ':first-child';
  await until(() => evaluate(ui(title) + '?.textContent.includes(' + JSON.stringify(textWitness) + ')'), 'render the real title as a selectable native span');
  await mouseClick(title);
  await until(() => evaluate(ui(title) + '?.classList.contains("office-active-object")'), 'select the existing native PDF text block');
  await mode('只读');
  await settled('SHEET-7');
  assert.equal(await evaluate(ui(pageField) + '?.value'), '1');
  await mode('编辑');
  await settled('SHEET-9');
  await until(() => evaluate(ui(title) + '?.classList.contains("office-active-object")'), 'restore the previously selected native text during a second edit session');
  passed('PDF-E002','PDF-E003','PDF-E036');

  await hit('open the Page ribbon', ribbon + ' [role=tab][aria-label="页面"]');
  await hit('edit the native crop boundary', ribbon + ' button[aria-label="裁剪页面"]');
  await evaluate(`(() => { const input = ${ui('.form-popover input[aria-label="右"]')};
    input.value = '408'; input.form.requestSubmit(); })()`);
  await until(async () => (await native(3)).pageSizes[2].cropBox[2] === 408, 'the native reader immediately reloads the modified CropBox');
  await until(() => evaluate('Boolean(' + ui('.pdf-dirty-status:not([hidden])') + ')'), 'show the unsaved native edit in the status bar');
  await saveDocument();
  await reopenSavedOffice(name, '.pdf-stage canvas.pdf-page');
  assert.deepEqual((await native(3)).pageSizes[2].cropBox, [28,40,408,540]);
  await goto(3);
  await tool('原始大小');
  await until(async () => closeTo((await rect(page(3))).width, 760 * 4 / 3), 'reopened raster uses the saved crop and unchanged UserUnit');
  assert.deepEqual((await native(3)).pageSizes[2].mediaBox, [10,20,540,600]);
  assert.equal((await native(3)).pageSizes[2].rotation, 0);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{ recursive:true });
    copyFileSync(path,join(savedChecklistSamples,'pdf-47-native-crop-desktop-reopened.pdf'));
  }
  await shot('checklist-pdf-47-reopened-crop-and-label');
  passed('PDF-E011','PDF-E028');
}
