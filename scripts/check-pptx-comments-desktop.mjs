import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const fixture = 'pptx-52-native-review-anchors.pptx';
const first = '.slide-surface[data-document-page="1"]';
const second = '.slide-surface[data-document-page="2"]';
const pane = '.office-properties:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const legacy = pane + ' .slide-comment-card[data-slide-comment-kind=legacy]';
const modern = pane + ' .slide-comment-card[data-slide-comment-kind=modern]';
const authored = 'Check the heading on the transfer drawing.';
const reply = 'The dispatch team verified the drawing heading.';
const pageComment = 'Review the transport plan on this page.';
const objectComment = 'Confirm this label against the delivery record.';
const response = 'The drawing matches the signed dispatch copy.';

export const pptxCommentsFixtures = [fixture];

export async function checkPptxCommentsDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, host, ui, waitForForm } = context;
  const seen = (selector, phrase) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(phrase) + ')'), 'render ' + phrase);
  const filter = pane + ' select[aria-label="按作者筛选"]';
  const count = selector => evaluate('document.querySelectorAll(' + JSON.stringify(selector) + ').length');
  const cardFor = async phrase => {
    const key = await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(pane + ' .slide-comment-card')}))
      .find(card=>card.querySelector(':scope > .word-comment-text')?.textContent === ${JSON.stringify(phrase)})?.dataset.slideComment`),
      'find the real comment card for ' + phrase);
    return pane + ' .slide-comment-card[data-slide-comment=' + JSON.stringify(key) + ']';
  };
  const editReview = async () => {
    await hit('open the presentation edit mode', '.document-mode[aria-label="编辑"]');
    await hit('open the presentation Review tools', ribbon + ' [role=tab][aria-label="审阅"]');
    if (!(await evaluate('Boolean(' + ui(filter) + ')'))) await hit('show the presentation comments pane', ribbon + ' button[aria-label="批注窗格"]');
    await until(() => evaluate('Boolean(' + ui(filter) + ')'), 'paint the presentation comment filter');
  };
  const photo = site => until(() => evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(site + ' img')
    + ')).some(img => img.naturalWidth > 0 && img.getBoundingClientRect().width > 0)'), 'paint the selected native slide image');
  const comment = async (button, text, caption) => {
    await until(() => evaluate('Boolean(' + ui(button) + ')'), 'find the comment authoring button');
    await evaluate(ui(button) + '.scrollIntoView({block:"nearest"});' + ui(button) + '.click()');
    await until(() => evaluate('Boolean(' + ui('.form-popover textarea[aria-label="批注内容"]') + ')'), 'focus the native comment composer');
    await valueOf('.form-popover textarea[aria-label="批注内容"]', text);
    await hit(caption, '.form-popover button[type=submit]');
    await waitForForm();
  };
  const savedCopy = name => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, fixture), join(savedChecklistSamples, name));
  };
  const chooseSlide = async (index) => {
    const row = '.office-nav [data-slide-number=' + JSON.stringify(String(index)) + ']';
    await hit('go to slide ' + index, row);
    await until(() => evaluate('Boolean(' + ui(row + '[aria-current="page"]') + ')'), 'select slide ' + index);
  };
  const activeObject = second + ' [data-slide-shape="2"].office-active-object';
  const currentModel = async () => ((await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content).presentation;

  await resize(1500, 940);
  await openOffice(fixture, first);
  await seen(first, 'Embedded artwork and links');
  await photo(first);
  await hit('show authored comments in read mode', '.document-reading-controls button[aria-label="批注窗格"]');
  await seen(pane, 'Confirm the gauge reference before dispatch.');
  await seen(pane, 'Check the tide window before loading.');
  await seen(pane, 'Mira Quay');
  await seen(pane, 'Jun Narrows');
  await seen(pane, reply);
  assert.equal(await count(legacy), 2);
  assert.equal(await count(modern), 2);
  assert.equal(await count(pane + ' button[aria-label="删除批注"]'), 0);
  await shot('checklist-pptx-52-read-legacy-and-threaded-comments');
  await editReview();
  const showReview = ribbon + ' button[aria-label="批注窗格"]';
  await hit('collapse the right-side presentation review pane', showReview);
  await until(() => evaluate('!' + ui(pane)), 'hide the right review sidebar');
  await hit('open the right-side comments pane from Review', showReview);
  await seen(pane, 'Check the tide window before loading.');
  passed('PPTX-E038');
  await valueOf(filter, 'modern:{67D18DC0-BD0A-4EF5-9E89-41A2410AA181}');
  await until(async () => await count(modern) === 1 && await count(legacy) === 0, 'filter comments by their actual author');
  const authoredCard = await cardFor(authored);
  await hit('locate the other slide’s native object anchor', authoredCard + ' button[aria-label="定位批注"]');
  await until(() => evaluate('Boolean(' + ui(activeObject) + ')'), 'select anchored object #2 on slide 2');
  await seen(activeObject, 'Picture size and selection');
  await photo(second);
  await shot('checklist-pptx-52-filter-and-navigate-drawing-anchor');
  await valueOf(filter, '');
  await until(async () => await count(modern) === 2 && await count(legacy) === 2, 'clear the author filter');

  await chooseSlide(1);
  await comment(pane + ' button[aria-label="新建页批注"]:not(:disabled)', pageComment, 'anchor a comment to the requested slide');
  const newPage = await cardFor(pageComment);
  const newPageKey = await evaluate(ui(newPage) + '.dataset.slideComment');
  assert.match(newPageKey, /^256:modern:/u, 'the current slide must be used even before the sidebar refreshes');
  await chooseSlide(2);
  const shape = second + ' [data-slide-shape="2"]';
  await hit('select the real presentation title shape', shape);
  await until(() => evaluate('Boolean(' + ui(activeObject) + ')'), 'enable comment creation on the selected object');
  await comment(pane + ' button[aria-label="为所选对象添加批注"]:not(:disabled)', objectComment, 'anchor a comment to the selected native object');
  const newer = await cardFor(objectComment);
  await comment(newer + ' button[aria-label="回复批注"]', response, 'write a reply to the new thread');
  await seen(newer + ' .word-comment-reply', response);
  await hit('resolve the new comment', newer + ' button[aria-label="解决批注"]');
  await until(() => evaluate(ui(newer) + '?.dataset.slideCommentStatus === "resolved"'), 'show the resolved native thread');
  await saveDocument();
  await reopenSavedOffice(fixture, first);
  await editReview();
  const resolved = await cardFor(objectComment);
  await until(() => evaluate(ui(resolved) + '?.dataset.slideCommentStatus === "resolved"'), 'reopen the file with the resolved status');
  await seen(resolved + ' .word-comment-reply', response);
  const reopenedPage = (await currentModel()).slides[0].modernComments.find(item => item.text === pageComment);
  assert.equal(reopenedPage.id, newPageKey.split(':').at(-1));
  assert.deepEqual(reopenedPage.anchor, { kind: 'slide', slideId: '256' });
  await shot('checklist-pptx-52-saved-page-anchor');
  await evaluate(ui(resolved) + '.scrollIntoView({block:"nearest"})');
  await seen(resolved + ' .word-comment-resolved', '已解决');
  await shot('checklist-pptx-52-saved-resolved-thread');
  savedCopy('pptx-52-mokrew-resolved-thread.pptx');
  await hit('reopen the resolved thread', resolved + ' button[aria-label="重新打开批注"]');
  await until(() => evaluate(ui(resolved) + '?.dataset.slideCommentStatus === "active"'), 'show the reopened thread status');
  const stale = await cardFor(pageComment);
  await hit('delete the selected page review comment', stale + ' button[aria-label="删除批注"]');
  await until(() => evaluate('!' + ui(stale)), 'remove only the selected page review thread');
  const duplicate = await cardFor('Check the tide window before loading.');
  await hit('delete the correct legacy author with a reused index', duplicate + ' button[aria-label="删除批注"]');
  await until(() => evaluate('!' + ui(duplicate)), 'remove only Jun’s legacy comment');
  await seen(pane, 'Confirm the gauge reference before dispatch.');
  await saveDocument();
  await reopenSavedOffice(fixture, first);
  await editReview();
  const reopened = await cardFor(objectComment);
  await hit('navigate from the saved thread back to the exact object', reopened + ' button[aria-label="定位批注"]');
  await until(() => evaluate('Boolean(' + ui(activeObject) + ')'), 'select the same object after reopening the native file');
  await seen(activeObject, 'Picture size and selection');
  await seen(reopened + ' .word-comment-reply', response);
  assert.equal(await evaluate(ui(reopened) + '.dataset.slideCommentStatus'), 'active');
  assert.equal(await evaluate('Boolean(' + ui(stale) + ')'), false);
  assert.equal(await evaluate('Boolean(' + ui(duplicate) + ')'), false);
  const model = await currentModel();
  const thread = model.slides[1].modernComments.find(item => item.text === objectComment);
  assert.deepEqual(thread.anchor, { kind: 'drawing', slideId: '257', shapeId: '2', objectType: 'shape' });
  assert.equal(thread.replies[0].text, response);
  assert.deepEqual(model.slides[0].comments.map(item => item.authorName), ['Mira Quay']);
  const packageParts = unzipSync(readFileSync(join(project, fixture)));
  assert.match(Buffer.from(packageParts['ppt/comments/thread2.xml']).toString(), /spMk id="2"/u);
  assert.match(Buffer.from(packageParts['ppt/comments/thread2.xml']).toString(), /The drawing matches the signed dispatch copy/u);
  await shot('checklist-pptx-52-native-comments-reopened-and-located');
  savedCopy('pptx-52-mokrew-native-comments-reopened.pptx');
  await toggleMax(false);
  passed('PPTX-P232','PPTX-P233','PPTX-P234','PPTX-E325','PPTX-E326','PPTX-E327','PPTX-E328','PPTX-E329','PPTX-E330','PPTX-E331','PPTX-E332');
}
