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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const custom = 'pptx-05-hidden-slides-and-notes.pptx';
const review = 'pptx-52-native-review-anchors.pptx';
const show = '.office-slideshow[open]';
const ribbon = '.document-ribbon:not([hidden])';
const pane = '.office-properties:not([hidden])';
const page = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const title = 'Picture size and selection';
const revised = 'Picture review for the copied drawing';
export const pptxSlideRelationshipFixtures = [custom, review];

export async function checkPptxSlideRelationshipsDesktop(context) {
  const { host, activeDocument, openOffice, reopenSavedOffice, saveDocument, evaluate, valueOf, ui, hit, toggleMax,
    resize, until, shot, waitForForm, savedChecklistSamples, project, passed } = context;
  const wait = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const seen = (selector, text) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'render ' + text);
  const edit = async () => {
    const state = await host.runtime.dispatch('document.status', { id: await activeDocument() });
    if (state.mode !== 'edit') await hit('enter native presentation edit mode', '.document-mode[aria-label="编辑"]');
    await wait(ribbon, 'native editing ribbon appears');
  };
  const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
  const toPage = index => hit('open native page ' + index, '.office-nav [data-slide-number="' + index + '"]');
  const view = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const capture = (file, artifact) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, artifact));
  };
  await resize(1580, 975);
  await openOffice(custom, page(1));
  await seen(page(1), 'Section A opening');
  const authored = (await view()).customShows.find(item => item.name === 'Short briefing');
  assert.deepEqual(authored.slideIds, ['256', '259', '260']);
  await edit();
  await hit('show Slide Show commands', tab('放映'));
  await hit('name a custom show including the hidden native slide', ribbon + ' button[aria-label="新建放映方案"]');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const fields = [...form.querySelectorAll('input')];
    fields[0].value = 'Safety appendix';
    fields[1].value = '5, 3, 1';
    form.requestSubmit();
  })()`);
  await until(async () => (await view()).customShows.some(item => item.name === 'Safety appendix'), 'add the explicit custom show to the native AST');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(custom, page(1));
  await edit();
  await hit('show the saved custom show commands', tab('放映'));
  await hit('run the default visible show', ribbon + ' button[aria-label="从头放映"]');
  const stage = show + ' .office-slideshow-stage';
  const picker = show + ' select[aria-label="跳转幻灯片"]';
  const storyPages = () => evaluate('Array.from(' + ui(picker) + '.options).map(option=>Number(option.text.split(" · ")[0]))');
  await seen(stage, 'Section A opening');
  assert.deepEqual(await storyPages(), [1, 2, 4, 5]);
  await hit('end the default slideshow', show + ' button[aria-label="关闭"]');
  await hit('open the custom show list', ribbon + ' button[aria-label="放映指定方案"]');
  await hit('play the native Safety appendix sequence', '[role=menuitem][aria-label="Safety appendix"]');
  await seen(stage, 'Section B final');
  assert.deepEqual(await storyPages(), [5, 3, 1]);
  await hit('display the explicitly selected hidden slide', show + ' button[aria-label="下一页"]');
  await seen(stage, 'Hidden verification slide');
  await shot('checklist-pptx-v137-explicit-hidden-slide');
  await hit('continue the saved custom sequence', show + ' button[aria-label="下一页"]');
  await seen(stage, 'Section A opening');
  await hit('end the saved custom show', show + ' button[aria-label="关闭"]');
  await until(() => evaluate('!' + ui(show)), 'close the initial custom show before changing the active slide');
  const hiddenXml = unzipSync(readFileSync(join(project, custom)))['ppt/slides/slide3.xml'];
  assert.match(Buffer.from(hiddenXml).toString(), /<p:sld\b[^>]*\bshow="0"/u);
  capture(custom, 'pptx-05-hidden-custom-show-desktop-reopened.pptx');
  passed('PPTX-V137');
  await toPage(4);
  await seen(page(4), 'Section B opening');
  await hit('show the native Home slide actions', tab('开始'));
  const deleteSlide = ribbon + ' button[aria-label="删除幻灯片"]:not(:disabled)';
  await until(() => evaluate(ui('.office-nav [data-slide-number="4"]') + '?.getAttribute("aria-current") === "page"'),
    'settle on the selected native page before deleting it');
  const beforeDelete = (await view()).slides.map(slide => slide.id);
  await hit('delete the true page participating in the custom show', deleteSlide);
  try {
    await until(async () => (await view()).slides.length === beforeDelete.length - 1,
      'delete the selected native slide from the document AST');
  } catch (error) {
    const notice = await evaluate(ui('#notice') + '?.textContent');
    throw new Error(error.message + ' (' + notice + ')', { cause: error });
  }
  const afterDelete = await view();
  assert.deepEqual(beforeDelete.filter(id => !afterDelete.slides.some(slide => slide.id === id)), ['259']);
  assert.deepEqual(afterDelete.customShows.find(item => item.name === 'Short briefing').slideIds, ['256', '260']);
  await saveDocument();
  await reopenSavedOffice(custom, page(1));
  await edit();
  await hit('open the saved Slide Show tools', tab('放映'));
  await hit('show the file’s saved custom shows', 'button[aria-label="放映指定方案"]:not(:disabled)');
  await hit('launch the preserved custom show', '[role=menuitem][aria-label="Short briefing"]');
  await seen(show + ' .office-slideshow-stage', 'Section A opening');
  assert.equal(await evaluate(ui(show + ' .office-slideshow-controls > span') + '.textContent'), '1 / 2');
  await hit('display the next surviving native slide', show + ' button[aria-label="下一页"]');
  await seen(show + ' .office-slideshow-stage', 'Section B final');
  assert.equal(await evaluate(ui(show + ' .office-slideshow-controls > span') + '.textContent'), '2 / 2');
  assert.equal(await evaluate(ui(show + ' select[aria-label="跳转幻灯片"]') + '.options.length'), 2);
  await shot('checklist-pptx-v009-pruned-native-show-order');
  await hit('close the saved custom show', show + ' button[aria-label="关闭"]');
  await until(() => evaluate('!' + ui(show)), 'return to the saved presentation editor');
  assert.equal(unzipSync(readFileSync(join(project, custom)))['ppt/slides/slide4.xml'], undefined);
  capture(custom, 'pptx-05-custom-show-pruned-native-reopen.pptx');
  passed('PPTX-V009');
  await toggleMax(false);

  await openOffice(review, page(1));
  await edit();
  await toPage(2);
  await seen(page(2), title);
  const initial = (await view()).slides[1];
  const oldThread = initial.modernComments[0];
  await hit('open the edit actions on the original page', tab('开始'));
  await hit('edit the source page without saving it first', ribbon + ' button[aria-label="替换文字"]');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const [from,to] = form.querySelectorAll('input');
    from.value = ${JSON.stringify(title)};
    to.value = ${JSON.stringify(revised)};
    form.requestSubmit();
  })()`);
  await waitForForm();
  await seen(page(2), revised);
  await hit('open the native slide insertion actions', tab('插入'));
  await hit('copy the still-dirty native page and its scoped relationships', ribbon + ' button[aria-label="复制幻灯片"]:not(:disabled)');
  await toPage(3);
  await seen(page(3), revised);
  const copy = (await view()).slides[2];
  const copiedThread = copy.modernComments[0];
  assert.deepEqual(copiedThread.anchor, { ...oldThread.anchor, slideId: copy.id });
  assert.notEqual(copiedThread.id, oldThread.id);
  await saveDocument();
  await reopenSavedOffice(review, page(1));
  await edit();
  await toPage(3);
  await seen(page(3), revised);
  await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(page(3) + ' img')})).some(image => image.naturalWidth > 0)`),
    'render the source embedded picture from the new slide relationships');
  await hit('open Review on the copied slide', tab('审阅'));
  await hit('show its authored comment pane', ribbon + ' button[aria-label="批注窗格"]');
  const copyKey = copy.id + ':modern:' + copiedThread.id;
  const card = pane + ' [data-slide-comment=' + JSON.stringify(copyKey) + ']';
  await seen(card, oldThread.text);
  await seen(card, oldThread.replies[0].text);
  await hit('locate the duplicated comment’s independent drawing', card + ' button[aria-label="定位批注"]');
  const anchor = page(3) + ' [data-slide-shape=' + JSON.stringify(oldThread.anchor.shapeId) + '].office-active-object';
  await seen(anchor, revised);
  await shot('checklist-pptx-v010-copied-native-comment-and-image');
  const materialized = (await view()).slides[2];
  assert.deepEqual(materialized.modernComments[0].anchor, copiedThread.anchor);
  assert.equal(materialized.modernComments[0].id, copiedThread.id);
  const modernPart = materialized.modernComments[0].partPath;
  await hit('open the native presentation package after saving the copy', ribbon + ' .office-file-menu');
  await hit('launch the package relationships inspector', '[role=menuitem][aria-label="检查演示文稿封装"]');
  const inspect = '.presentation-package-dialog[open]';
  await hit('show physical relationships', inspect + ' [data-presentation-package-section=relationships]');
  await valueOf(inspect + ' input[type=search]', modernPart);
  await hit('locate the copied comment’s exact relationship target', inspect + ' button[aria-label="查找"]');
  await seen(inspect + ' [data-package-field="resolvedTarget"]', modernPart);
  await shot('checklist-pptx-v010-resolved-independent-package-target');
  await hit('close the package inspector', inspect + ' button[aria-label="关闭"]');
  capture(review, 'pptx-52-copy-native-relationships-reopened.pptx');
  passed('PPTX-V010');
  await toggleMax(false);
}
