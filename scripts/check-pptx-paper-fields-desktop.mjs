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
import { copyFileSync, mkdirSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-57-handout-paper-slide-fields-and-notes.pptx';
export const pptxPaperFixtures = [name];
const revision = 'Intake meeting notes from the paper editor.\nRecord A & B before noon.';
const footer = 'Field office A & B';

export async function checkPptxPaperFieldsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot, toggleMax,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const shape = paper(2) + ' [data-slide-text-object="slide:99"]';
  const action = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const tab = label => hit('open ribbon tab ' + label, '.document-ribbon:not([hidden]) [role=tab][aria-label=' + JSON.stringify(label) + ']');
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const select = page => hit('select slide ' + page, '.office-nav [data-slide-number="' + page + '"]');
  const editor = async () => {
    await hit('enter presentation editor', 'button.document-mode[aria-label="编辑"]');
    await until(() => evaluate(`Boolean(${ui('.slide-status-tools:not([hidden]) .slide-zoom-controls')})`),
      'mount the editable presentation and its view controls');
  };
  const size = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    if (!node) return;
    const { width, height } = node.getBoundingClientRect();
    return [width, height];
  })()`);
  const footerType = (slide, kind) => slide.elements.find(node => node.placeholder?.type === kind);
  const readyDialog = '.office-slide-notes-page[open]';
  const noteInput = readyDialog + ' .office-slide-notes-page-text';
  const needsText = (selector, target) => until(() => evaluate(`${ui(selector)}?.textContent.includes(${JSON.stringify(target)})`),
    'visible native field ' + target);
  const output = savedChecklistSamples ?? join(project, 'exported');
  mkdirSync(output, { recursive: true });
  const file = join(project, name);
  const before = unzipSync(readFileSync(file));

  await resize(1580, 990);
  await openOffice(name, paper(1));
  await editor();
  await tab('视图');
  await select(2);
  const widthInput = '.slide-status-tools:not([hidden]) .slide-zoom-controls input[data-zoom]';
  const zoom = async value => {
    await until(() => evaluate('Boolean(' + ui(widthInput) + ')'), 'visible editor zoom field');
    await evaluate(`(() => {
      const control = ${ui(widthInput)};
      control.value = ${JSON.stringify(String(value) + '%')};
      control.dispatchEvent(new Event('change', { bubbles: true }));
      control.blur();
    })()`);
  };
  const viewportSnapshot = () => evaluate(`({
    active: document.querySelector('.office-nav [aria-current=page]')?.dataset.slideNumber,
    viewport: Object.fromEntries(Object.entries(localStorage).filter(([key]) =>
      key.includes(':document-slide:') && (key.endsWith(':viewport') || key.endsWith(':slide-zoom')))),
    master: document.querySelector('[data-master-canvas]')?.dataset.masterCanvas,
    pages: [...document.querySelectorAll('.document-body [data-document-page]')].map(page =>
      [page.dataset.documentPage, page.dataset.slideId, page.textContent.slice(0,120)])
  })`);
  const geometry = (await deck()).slides[1].elements.find(item => item.name === 'Ink validation geometry').bounds;
  await zoom(75);
  const small = await until(() => size(shape), 'object bounds at the edit preview zoom');
  await zoom(100);
  await until(async () => {
    const large = await size(shape);
    return large && Math.abs(large[0] / small[0] - 4 / 3) < .015 && Math.abs(large[1] / small[1] - 4 / 3) < .015;
  }, 'zooming from 75% to 100% visibly scales the untouched object in both axes');
  assert.deepEqual((await deck()).slides[1].elements.find(item => item.name === 'Ink validation geometry').bounds, geometry);
  await shot('checklist-pptx-57-shape-zoom');

  await hit('open notes paper', action('备注页'));
  await until(() => evaluate('Boolean(' + ui(noteInput) + ') && Boolean(' + ui(readyDialog + ' .slide-surface .slide-surface') + ')'),
    'notes page renders slide thumbnail alongside editable native note body');
  await needsText(readyDialog + ' .office-slide-print-paper > .slide-shape [data-slide-field="slidenum"]', '8');
  assert.ok((await evaluate(`${ui(noteInput)}.value`)).trim());
  await evaluate(`${ui(noteInput)}.focus(); ${ui(noteInput)}.select()`);
  await call('Input.insertText', { text: revision });
  await shot('checklist-pptx-57-native-notes-paper');
  await hit('apply notes in the paper editor', readyDialog + ' button[aria-label="应用备注"]');
  await until(async () => (await deck()).slides[1].notes.text === revision, 'notes body updates the native source');
  await until(() => evaluate('!' + ui(readyDialog)), 'the notes apply has refreshed the editor and closed the modal');
  await tab('插入');
  await hit('insert a dynamic per-slide page number', action('幻灯片页码'));
  await until(async () => footerType((await deck()).slides[1], 'sldNum')?.text === '8', 'native number includes the deck start number');
  await needsText(paper(2) + ' [data-slide-field="slidenum"]', '8');
  await hit('add a targeted footer', action('设置页脚'));
  await evaluate(`(() => {
    const field = ${ui('.form-popover form input[aria-label="页脚文字"]')};
    field.value = ${JSON.stringify(footer)};
    field.form.requestSubmit();
  })()`);
  await waitForForm();
  await needsText(paper(2), footer);
  await shot('checklist-pptx-57-slide-number-and-footer');

  await tab('视图');
  await hit('open handout master', action('讲义母版'));
  const master = '[data-master-canvas="handout"]';
  const orientation = '.document-ribbon:not([hidden]) select[aria-label="纸面方向"]';
  await until(() => evaluate(`${ui(orientation)}?.value === 'portrait'`), 'paper control reflects the authored portrait notes size');
  await evaluate(`${ui(orientation)}.value = 'landscape'; ${ui(orientation)}.dispatchEvent(new Event('change', { bubbles: true }))`);
  await until(async () => {
    const bounds = await size(master);
    return bounds && Math.abs(bounds[0] / bounds[1] - 4 / 3) < .015 && (await deck()).notesSize.width === 9144000;
  }, 'handout master visibly rotates to landscape using the native paper size');
  await shot('checklist-pptx-57-landscape-handout');
  await hit('close handout master', action('关闭母版视图'));
  await saveDocument();

  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(saved['ppt/slides/slide1.xml'], before['ppt/slides/slide1.xml']);
  assert.match(Buffer.from(saved['ppt/presentation.xml']).toString(), /<p:notesSz cx="9144000" cy="6858000"/u);
  assert.match(Buffer.from(saved['ppt/slides/slide2.xml']).toString(), /type="slidenum"><a:t>8<\/a:t>/u);
  assert.match(Buffer.from(saved['ppt/slides/slide2.xml']).toString(), /Field office A &amp; B/u);
  assert.match(Buffer.from(saved['ppt/notesSlides/notesSlide2.xml']).toString(), /Record A &amp; B before noon/u);
  if (savedChecklistSamples) copyFileSync(file, join(output, 'pptx-57-paper-fields-desktop-reopened.pptx'));

  await reopenSavedOffice(name, '.document-body .slide-surface:not([hidden])');
  await select(2);
  await needsText(paper(2), footer);
  await needsText(paper(2) + ' [data-slide-field="slidenum"]', '8');
  const reopened = await deck();
  assert.equal(reopened.slides[1].notes.text, revision);
  assert.deepEqual(reopened.notesSize, { width: 9144000, height: 6858000 });
  assert.equal(footerType(reopened.slides[0], 'ftr'), undefined);
  assert.equal(footerType(reopened.slides[0], 'sldNum'), undefined);
  await editor();
  await tab('视图');
  await select(2);
  await until(() => size(shape), 'the second slide is active in the reopened editor before switching views');
  const origin = await viewportSnapshot();
  assert.equal(origin.active, '2');
  await hit('reopen actual handout master', action('讲义母版'));
  await until(async () => {
    const bounds = await size(master);
    return bounds && Math.abs(bounds[0] / bounds[1] - 4 / 3) < .015 && await evaluate(`${ui(orientation)}?.value === 'landscape'`);
  }, 'saved slide file reopens the rendered landscape handout canvas');
  await shot('checklist-pptx-57-landscape-handout-reopened');
  const masterView = await viewportSnapshot();
  await hit('close reopened handout master', action('关闭母版视图'));
  try {
    await until(() => size(shape), 'the selected slide canvas is restored after closing the handout master');
  } catch (cause) {
    throw new Error('The handout view went from ' + JSON.stringify({ origin, masterView, current: await viewportSnapshot() }), { cause });
  }
  await tab('工具');
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: output });
  let png, docx;
  try {
    await hit('export actual current slide as PNG', action('导出当前幻灯片图像'));
    png = await until(() => readdirSync(output).find(path => /\.png$/u.test(path)), 'PNG file is downloaded');
    await hit('save notes and page outline to DOCX', action('导出备注和页面摘要'));
    docx = await until(() => readdirSync(output).find(path => /-notes\.docx$/u.test(path)), 'editable DOCX outline is downloaded');
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const raster = await loadImage(readFileSync(join(output, png)));
  assert.deepEqual([raster.width, raster.height], [1280, 720]);
  const canvas = createCanvas(raster.width, raster.height);
  const context2d = canvas.getContext('2d');
  context2d.drawImage(raster, 0, 0);
  const point = context2d.getImageData(Math.floor((geometry.x + geometry.width / 2) / 9525),
    Math.floor((geometry.y + geometry.height / 2) / 9525), 1, 1).data;
  assert.deepEqual([...point], [217, 88, 50, 255], 'actual exported bitmap paints the native reddish object');
  const document = unzipSync(readFileSync(join(output, docx)));
  const body = Buffer.from(document['word/document.xml']).toString();
  assert.match(body, /<w:pStyle w:val="Heading2"\/>/u);
  assert.match(body, /Log the debris depth|Local placeholder position|Harbor|Intake/u);
  assert.match(body, /Record A &amp; B before noon/u);
  copyFileSync(join(output, docx), join(project, 'paper-notes-reopened.docx'));
  await toggleMax(false);
  await until(() => evaluate('Boolean(' + ui('.file-panel .file-list') + ')'), 'project file tree is shown');
  await evaluate(`document.querySelector('.file-panel .file-list').dispatchEvent(new KeyboardEvent('keydown',
    { key: 'ContextMenu', bubbles: true }))`);
  await hit('refresh the project tree after the download', '[role=menuitem][aria-label="刷新"]');
  await openOffice('paper-notes-reopened.docx', '.office-page');
  await needsText('.document-body', 'Record A & B before noon.');
  await shot('checklist-pptx-57-notes-export-reopened-docx');
  passed('PPTX-E078', 'PPTX-E340', 'PPTX-E341', 'PPTX-E342', 'PPTX-E343', 'PPTX-E349', 'PPTX-E351');
}
