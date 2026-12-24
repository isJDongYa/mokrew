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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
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
    hit, mouseClick, mousePoint, call, valueOf, toggleMax, resize, project, savedChecklistSamples, host, ui, waitForForm } = context;
  const seen = (selector, phrase) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(phrase) + ')'), 'render ' + phrase);
  const filter = pane + ' select[aria-label="按作者筛选"]';
  const resolvedFilter = pane + ' input[aria-label="显示已解决批注"]';
  const more = ' button[aria-label="更多批注操作"]';
  const choice = label => '.overlay-layer [role="menuitem"][aria-label=' + JSON.stringify(label) + ']';
  const marker = (page, key) => page + ' [data-slide-comment-marker=' + JSON.stringify(key) + ']';
  const quick = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const count = selector => evaluate('document.querySelectorAll(' + JSON.stringify(selector) + ').length');
  const cardFor = async phrase => {
    const key = await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(pane + ' .slide-comment-card')}))
      .find(card=>card.querySelector(':scope > .word-comment-text')?.textContent === ${JSON.stringify(phrase)})?.dataset.slideComment`),
      'find the real comment card for ' + phrase);
    return pane + ' .slide-comment-card[data-slide-comment=' + JSON.stringify(key) + ']';
  };
  const editReview = async () => {
    await hit('open the presentation edit mode', '.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-mode[aria-label="只读"]:not([aria-busy])') + ')'), 'restore the editable slide');
    await hit('open the presentation Review tools', ribbon + ' [role=tab][aria-label="审阅"]');
    if (!(await evaluate('Boolean(' + ui(filter) + ')'))) await hit('show the presentation comments pane', ribbon + ' button[aria-label="批注窗格"]');
    await until(() => evaluate('Boolean(' + ui(filter) + ')'), 'paint the presentation comment filter');
  };
  const photo = site => until(() => evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(site + ' img')
    + ')).some(img => img.naturalWidth > 0 && img.getBoundingClientRect().width > 0)'), 'paint the selected native slide image');
  const enterComment = async (text, caption) => {
    await until(() => evaluate('Boolean(' + ui('.form-popover textarea[aria-label="批注内容"]') + ')'), 'focus the native comment composer');
    await valueOf('.form-popover textarea[aria-label="批注内容"]', text);
    await hit(caption, '.form-popover button[type=submit]');
    await waitForForm();
  };
  const comment = async (button, text, caption) => {
    await until(() => evaluate('Boolean(' + ui(button) + ')'), 'find the comment authoring button');
    await evaluate(ui(button) + '.scrollIntoView({block:"nearest"});' + ui(button) + '.click()');
    await enterComment(text, caption);
  };
  const openAction = async (card, label) => {
    await evaluate(ui(card + more) + '.scrollIntoView({block:"nearest"})');
    const point = await mousePoint(card + more);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
    await until(() => evaluate('getComputedStyle(' + ui(card + more) + ').opacity === "1"'), 'show the actions menu on hover');
    await mouseClick(card + more);
    await until(() => evaluate('Boolean(' + ui(choice(label)) + ')'), 'expose the requested comment action');
  };
  const action = async (card, label) => {
    await openAction(card, label);
    await hit(label, choice(label));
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
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });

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
  assert.equal(await count(pane + more), 0);
  const pageMarkStyles = await evaluate(`[...document.querySelectorAll(${JSON.stringify(first + ' > .office-slide-comment-markers [data-slide-comment-marker]')})]
    .map(marker => ({ number: marker.textContent.trim(), color: getComputedStyle(marker).borderTopColor,
      version: marker.dataset.slideCommentMarker.split(':')[1], label: marker.getAttribute('aria-label') }))`);
  assert.deepEqual(pageMarkStyles.slice(0, 2).map(item => [item.number, item.version]), [['1', 'legacy'], ['2', 'legacy']]);
  assert.notEqual(pageMarkStyles[0].color, pageMarkStyles[1].color);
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
  assert.equal(await count(first + ' [data-slide-comment-marker]'), 0);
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
  const newerKey = await evaluate(ui(newer) + '.dataset.slideComment');
  const anchored = marker(second, newerKey);
  await mouseClick(quick('撤销'));
  await until(async () => !await count(newer) && !await count(anchored), 'undo the object comment and remove its canvas marker');
  await mouseClick(quick('重做'));
  await until(() => evaluate('Boolean(' + ui(activeObject + ' [data-slide-comment-marker=' + JSON.stringify(newerKey) + ']') + ')'),
    'redo restores the same marker and live object attachment');
  await mouseClick(anchored);
  await until(() => evaluate('document.activeElement === ' + ui(newer) + ' && ' + ui(newer) + '?.dataset.wordCommentActive === "true"'),
    'activate, scroll and focus the matching comment card');
  const box = selector => evaluate(`(() => {
    const { x, y, width, height } = ${ui(selector)}.getBoundingClientRect();
    return { x, y, width, height };
  })()`);
  const seedObject = (await currentModel()).slides[1].elements.find(item => item.id === '2');
  const beforeObject = await box(shape);
  const beforeMarker = await box(anchored);
  const from = await until(() => evaluate(`(() => {
    const owner = ${ui(shape)};
    const bounds = owner.getBoundingClientRect();
    for (const [horizontal, vertical] of [[.21,.7],[.7,.7],[.25,.35]]) {
      const x = bounds.x + bounds.width * horizontal, y = bounds.y + bounds.height * vertical;
      const target = document.elementFromPoint(x,y);
      if (target?.closest('[data-slide-shape]') === owner && !target.closest('button, input, textarea, [data-slide-inline-editor]')) return { x, y };
    }
  })()`), 'find a real object drag point clear of the controls');
  const to = { x: from.x + 38, y: from.y + 26 };
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, buttons: 1 });
  const during = await until(async () => {
    const object = await box(shape);
    const marker = await box(anchored);
    return Math.abs(object.x - beforeObject.x) > 20 && { object, marker };
  }, 'move the live slide object and its comment marker together');
  assert.ok(Math.abs((during.object.x - beforeObject.x) - (during.marker.x - beforeMarker.x)) < 1);
  assert.ok(Math.abs((during.object.y - beforeObject.y) - (during.marker.y - beforeMarker.y)) < 1);
  await shot('pptx-ui-103-comment-marker-follows-drag');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
  const readBounds = async () => (await currentModel()).slides[1].elements.find(item => item.id === '2')?.bounds;
  const moved = await until(async () => { const bounds = await readBounds(); return bounds.x !== seedObject.bounds.x && bounds },
    'commit the anchored object move');
  await hit('undo the anchored shape move', quick('撤销'));
  await until(async () => (await readBounds()).x === seedObject.bounds.x, 'undo restores the shape and marker origin');
  await hit('redo the anchored shape move', quick('重做'));
  await until(async () => (await readBounds()).x === moved.x, 'redo restores the shape and marker position');
  await action(newer, '回复批注');
  const input = '.form-popover textarea[aria-label="批注内容"]';
  await until(() => evaluate('document.activeElement === ' + ui(input)), 'the native reply text field owns keyboard input');
  const replyRevision = (await status()).revision;
  await call('Input.insertText', { text: 'draft!' });
  for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', {
    type, key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8,
  });
  assert.equal(await evaluate(ui(input) + '.value'), 'draft');
  assert.equal((await status()).revision, replyRevision);
  assert.deepEqual(await readBounds(), moved);
  await enterComment(response, 'write a reply to the new thread');
  await seen(newer + ' .word-comment-reply', response);
  await mouseClick(quick('撤销'));
  await until(async () => !await count(newer + ' .word-comment-reply'), 'undo the reply without removing the parent comment');
  assert.equal(await count(newer), 1);
  await mouseClick(quick('重做'));
  await seen(newer + ' .word-comment-reply', response);
  await action(newer, '解决批注');
  await until(() => evaluate(ui(newer) + '?.dataset.slideCommentStatus === "resolved"'), 'show the resolved native thread');
  await mouseClick(resolvedFilter);
  await until(async () => !await count(newer) && !await count(anchored), 'hide the resolved card and the corresponding canvas marker');
  await shot('pptx-ui-104-resolved-comment-hidden');
  const threadStatus = async () => (await currentModel()).slides[1].modernComments.find(item => item.text === objectComment)?.status;
  await mouseClick(quick('撤销'));
  await until(async () => await threadStatus() === 'active', 'undo the native comment resolution');
  await until(() => evaluate(ui(newer) + '?.dataset.slideCommentStatus === "active" && Boolean(' + ui(anchored) + ')'),
    'undo restores the active card and marker while resolved threads are filtered');
  await mouseClick(quick('重做'));
  await until(async () => await threadStatus() === 'resolved', 'redo the native comment resolution');
  await until(async () => !await count(newer) && !await count(anchored), 'redo hides the resolved card and marker again');
  await mouseClick(resolvedFilter);
  await until(() => evaluate(ui(newer) + '?.dataset.slideCommentStatus === "resolved" && Boolean(' + ui(anchored) + ')'),
    'show the resolved thread and marker when requested');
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
  await action(resolved, '重新打开批注');
  await until(() => evaluate(ui(resolved) + '?.dataset.slideCommentStatus === "active"'), 'show the reopened thread status');
  await mouseClick(quick('撤销'));
  await until(() => evaluate(ui(resolved) + '?.dataset.slideCommentStatus === "resolved"'), 'undo re-opening the thread');
  await mouseClick(quick('重做'));
  await until(() => evaluate(ui(resolved) + '?.dataset.slideCommentStatus === "active"'), 'redo re-opening the thread');
  const stale = await cardFor(pageComment);
  await action(stale, '删除批注');
  await hit('confirm removing stale', '.form-popover[aria-label="删除批注"] button[type=submit]');
  await until(() => evaluate('!' + ui(stale)), 'remove only the selected page review thread');
  const duplicate = await cardFor('Check the tide window before loading.');
  await action(duplicate, '删除批注');
  await hit('confirm removing duplicate', '.form-popover[aria-label="删除批注"] button[type=submit]');
  await until(() => evaluate('!' + ui(duplicate)), 'remove only Jun’s legacy comment');
  await seen(pane, 'Confirm the gauge reference before dispatch.');
  await saveDocument();
  await reopenSavedOffice(fixture, first);
  await editReview();
  const reopened = await cardFor(objectComment);
  await evaluate(ui(reopened + ' > .word-comment-text') + '.scrollIntoView({block:"nearest"})');
  await mouseClick(reopened + ' > .word-comment-text');
  await until(() => evaluate('Boolean(' + ui(activeObject) + ')'), 'select the same object after reopening the native file');
  await seen(activeObject, 'Picture size and selection');
  await seen(reopened + ' .word-comment-reply', response);
  assert.equal(await evaluate(ui(reopened) + '.dataset.slideCommentStatus'), 'active');
  assert.equal(await evaluate('Boolean(' + ui(stale) + ')'), false);
  assert.equal(await evaluate('Boolean(' + ui(duplicate) + ')'), false);
  const model = await currentModel();
  const thread = model.slides[1].modernComments.find(item => item.text === objectComment);
  assert.deepEqual(thread.anchor, { kind: 'drawing', slideId: '257', shapeId: '2', objectType: 'shape' });
  assert.deepEqual(await readBounds(), moved);
  assert.equal(thread.replies[0].text, response);
  assert.deepEqual(model.slides[0].comments.map(item => item.authorName), ['Mira Quay']);
  const packageParts = unzipSync(readFileSync(join(project, fixture)));
  assert.match(Buffer.from(packageParts['ppt/comments/thread2.xml']).toString(), /spMk id="2"/u);
  assert.match(Buffer.from(packageParts['ppt/comments/thread2.xml']).toString(), /The drawing matches the signed dispatch copy/u);
  await shot('checklist-pptx-52-native-comments-reopened-and-located');
  savedCopy('pptx-52-mokrew-native-comments-reopened.pptx');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'comment-ui-evidence.json'), JSON.stringify({
    pageMarkStyles, beforeObject, beforeMarker, during, moved, threadId: thread.id, newPageKey,
  }, null, 2) + '\n');
  const snapshot = async () => (await currentModel()).slides.map(page =>
    [...(page.comments ?? []), ...(page.modernComments ?? [])].map(({id,authorId,text,replies}) =>
      ({id,authorId,text,replies:(replies??[]).map(reply=>reply.text)})));
  const original = await snapshot();
  assert.ok(original[1].some(item=>item.replies.includes(response)));
  const pageOnly = original.map((threads,i)=>i===1 ? [] : threads);
  const all = original.map(()=>[]);
  for (const [label,before,after,output] of [
    ['删除当前幻灯片中所有标记',original,pageOnly,'page'],
    ['删除演示文稿中所有标记',pageOnly,all,'all'],
  ]) {
    await hit('choose deletion scope',ribbon+' button[aria-label="批量删除批注"]');
    await hit('choose '+label,choice(label));
    await hit('confirm '+label,'.form-popover[aria-label="'+label+'"] button[type=submit]');
    const matches = async expected=>JSON.stringify(await snapshot())===JSON.stringify(expected);
    await until(()=>matches(after),'remove threads in scope');
    await until(()=>evaluate('Boolean('+ui(quick('撤销'))+')'),'enable 撤销');
    await mouseClick(quick('撤销'));
    await until(()=>matches(before),'restore all replies in one step');
    await until(()=>evaluate('Boolean('+ui(quick('重做'))+')'),'enable 重做');
    await mouseClick(quick('重做'));
    await until(()=>matches(after),'redo scoped removal in one step');
    await saveDocument();
    await reopenSavedOffice(fixture,first);
    assert.deepEqual(await snapshot(),after);
    savedCopy('pptx-52-review-'+output+'.pptx');
    if(output==='page')await editReview();
  }
  await toggleMax(false);
  passed('PPTX-P232','PPTX-P233','PPTX-P234','PPTX-E325','PPTX-E326','PPTX-E327','PPTX-E328','PPTX-E329','PPTX-E330','PPTX-E331','PPTX-E332');
}
