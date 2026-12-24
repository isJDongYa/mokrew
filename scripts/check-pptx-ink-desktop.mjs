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

const name = 'pptx-68-editable-ink-and-show-annotations.pptx';
const ribbon = '.document-ribbon:not([hidden])';
const canvas = '.document-body .slide-surface[data-document-page="1"]';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage .slide-surface';
const command = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
const quote = JSON.stringify;
export const pptxInkFixtures = [name];

export async function checkPptxInkDesktop(context) {
  const { hit, mouseClick, until, evaluate, ui, call, shot, openOffice, activeDocument, saveDocument,
    reopenSavedOffice, resize, project, host, toggleMax, passed, savedChecklistSamples } = context;
  const count = selector => evaluate('document.querySelectorAll(' + quote(selector) + ').length');
  const nativeStatus = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const key = async (key, code, modifiers = 0, repeat = false) => {
    const event = { key, code: key === ' ' ? 'Space' : key.length === 1 ? 'Key' + key.toUpperCase() : key,
      windowsVirtualKeyCode: code, modifiers };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...event });
    if (repeat) await call('Input.dispatchKeyEvent', { type: 'keyDown', autoRepeat: true, ...event });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...event });
  };
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const nativeInk = async () => (await model()).slides[0].elements.filter(shape => shape.type === 'ink');
  const edit = () => hit('open the native slide editor', '.document-mode[aria-label="编辑"]');
  const ribbonTab = tab => hit('open ' + tab + ' ribbon', ribbon + ' [role=tab][aria-label=' + quote(tab) + ']');
  const drag = async (selector, normalized, onMove) => {
    const rect = await until(() => evaluate(`(() => {
      const item = ${ui(selector)};
      const b = item?.getBoundingClientRect();
      return b && b.width > 0 && { left:b.left, top:b.top, width:b.width, height:b.height };
    })()`), 'measure the actual drawing canvas');
    const points = normalized.map(([x,y]) => ({ x: rect.left + rect.width * x, y: rect.top + rect.height * y }));
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...points[0], button:'left', buttons:1, clickCount:1 });
    for (const point of points.slice(1)) await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...point, button:'left', buttons:1 });
    if (onMove) await onMove();
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...points.at(-1), button:'left', clickCount:1 });
  };
  const capture = async filename => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, filename));
  };
  const base = unzipSync(readFileSync(join(project, name)));
  await resize(1550, 956);
  await openOffice(name, canvas);
  const legacy = canvas + ' .office-slide-ink svg';
  await until(async () => await count(legacy + ' polyline') === 2, 'show both native colors and omit pen-up travel');
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${quote(legacy + ' polyline')})).map(node => node.getAttribute('stroke'))`), ['#256383', '#a34732']);
  await shot('checklist-pptx-68-authored-legacy-ink');
  await edit();
  await ribbonTab('审阅');
  await hit('select native ink pen', command('画笔'));
  await drag(canvas, [[.15,.70],[.21,.60],[.27,.73],[.34,.64]], () =>
    until(async () => await count(canvas + ' .office-slide-ink-layer [data-live-ink]') === 1, 'see the real pointer trail before lifting the pen'));
  const added = await until(async () => (await nativeInk()).find(shape => shape.id !== '70'), 'create the native InkML stroke');
  await until(async () => await count(canvas + ' [data-slide-shape=' + quote(added.id) + '] .office-slide-ink polyline') === 1, 'draw the native inserted stroke');
  await saveDocument();
  const pkg = unzipSync(readFileSync(join(project, name)));
  assert.deepEqual(pkg['ppt/ink/oldInk.xml'], base['ppt/ink/oldInk.xml']);
  assert.deepEqual(pkg['ppt/media/oldInk.png'], base['ppt/media/oldInk.png']);
  assert.ok(pkg[added.partPath]);
  await capture('pptx-68-ink-added-desktop-reopened.pptx');
  await reopenSavedOffice(name, canvas);
  await edit();
  await ribbonTab('审阅');
  await hit('select the ink eraser', command('墨迹橡皮擦'));
  const mark = canvas + ' [data-slide-shape=' + quote(added.id) + '] .office-slide-ink polyline';
  const inkHit = await evaluate(`(() => {
    const stroke = ${ui(mark)};
    const p = stroke.getPointAtLength(stroke.getTotalLength() / 2).matrixTransform(stroke.getScreenCTM());
    return { x: p.x, y: p.y };
  })()`);
  await call('Input.dispatchMouseEvent', { type:'mousePressed', ...inkHit, button:'left', buttons:1, clickCount:1 });
  await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...inkHit, button:'left', clickCount:1 });
  await until(async () => (await nativeInk()).length === 1, 'erase the selected native InkML stroke only');
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  assert.deepEqual((await nativeInk()).map(shape => shape.id), ['70']);
  assert.deepEqual(unzipSync(readFileSync(join(project, name)))['ppt/ink/oldInk.xml'], base['ppt/ink/oldInk.xml']);
  assert.equal(await count(legacy + ' polyline'), 2);
  await capture('pptx-68-ink-erased-desktop-reopened.pptx');

  await edit();
  await ribbonTab('放映');
  const beforeShow = await nativeStatus();
  const ids = (await model()).slides.map(item => item.id);
  assert.ok(ids.length > 1);
  await mouseClick(command('从当前页放映'));
  const path = stage + ' .office-slide-ink-layer polyline';
  const tally = () => count(path);
  await hit('enable the slideshow ink pen', show + ' button[aria-label="放映墨迹笔"]');
  await drag(stage, [[.15,.7],[.3,.74],[.4,.64]]);
  await until(async () => await tally() === 1, 'draw temporary ink on the actual slideshow canvas');
  const temporaryPoints = await evaluate(ui(path) + '.getAttribute("points")');
  assert.equal((await nativeInk()).length, 1, 'temporary show ink has not modified the draft');
  await drag(stage, [[.59,.25],[.66,.32],[.73,.28]]);
  await until(async () => await tally() === 2, 'draw a second independent temporary stroke');
  const undo = show + ' button[aria-label="撤销墨迹"]';
  const redo = show + ' button[aria-label="重做墨迹"]';
  const modifier = process.platform === 'darwin' ? 4 : 2;
  const stageId = () => evaluate(ui(show + ' .office-slideshow-stage') + '?.dataset.slideId');
  assert.equal(await stageId(), ids[0]);
  await key('z', 90, modifier);
  await until(async () => await tally() === 1, 'undo only the last stroke with the stage shortcut');
  assert.equal(await evaluate(ui(redo) + '.disabled'), false);
  await key('z', 90, modifier | 8);
  await until(async () => await tally() === 2, 'redo the temporary stroke from the stage keyboard');
  await hit('undo the same stroke through the accessible toolbar', undo);
  await until(async () => await tally() === 1, 'retain the first stroke only');
  await key('PageDown', 34, 0, true);
  await until(async () => await stageId() === ids[1], 'one remote key advances to the next page despite a held-repeat event');
  assert.equal(await tally(), 0);
  assert.equal(await evaluate(ui(undo) + '.disabled && ' + ui(redo) + '.disabled'), true);
  await key('PageUp', 33);
  await until(async () => await stageId() === ids[0] && await tally() === 1, 'return to the slide and restore its local annotations');
  assert.equal(await evaluate(ui(path) + '.getAttribute("points")'), temporaryPoints);
  assert.equal(await evaluate(ui(redo) + '.disabled'), false);
  await hit('hide temporary presentation ink', show + ' button[aria-label="隐藏放映墨迹"]');
  await until(() => evaluate('getComputedStyle(' + ui(path) + ').visibility === "hidden"'), 'remove display of temporary marks');
  assert.equal(await count(stage + ' .office-slide-ink polyline'), 2);
  await hit('restore temporary presentation ink', show + ' button[aria-label="恢复放映墨迹"]');
  await until(() => evaluate('getComputedStyle(' + ui(path) + ').visibility === "visible"'), 'restore the identical marks');
  assert.equal(await evaluate(ui(path) + '.getAttribute("points")'), temporaryPoints);
  await hit('enter the presentation pointer tool', show + ' button[aria-label="放映焦点工具"]');
  const marker = stage + ' .office-slide-focus-marker:not([hidden])';
  const pointer = await evaluate(`(() => { const b = ${ui(stage)}.getBoundingClientRect(); return { x:b.x+b.width*.5, y:b.y+b.height*.48 }; })()`);
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...pointer });
  await until(async () => await count(marker) === 1, 'draw a focus marker at the real pointer');
  await shot('checklist-pptx-68-presentation-annotations-and-focus');
  const pointerTool = show + ' button[aria-label="放映焦点工具"]';
  await evaluate(ui(pointerTool) + '.focus()');
  await key(' ', 32);
  await until(async () => await count(marker) === 0 && await evaluate(ui(pointerTool) + '.getAttribute("aria-pressed") === "false"'),
    'let Space operate the focused pointer button and clear the marker');
  assert.equal(await stageId(), ids[0]);
  assert.equal((await nativeStatus()).revision, beforeShow.revision);
  await hit('close the show without recording optional ink', show + ' button[aria-label="关闭"]');
  await hit('discard temporary ink only after the exit confirmation', show+' button[aria-label="放弃墨迹"]');
  await until(async () => await count(show) === 0, 'exit the temporary marks session');
  assert.equal((await nativeInk()).length, 1);

  await hit('choose to keep ink from the slideshow entry', command('保留放映墨迹'));
  await mouseClick(command('从当前页放映'));
  await hit('enable the slideshow pen for the retaining run', show + ' button[aria-label="放映墨迹笔"]');
  await drag(stage, [[.62,.33],[.71,.47],[.8,.34]]);
  await until(async () => await tally() === 1, 'draw one mark to keep');
  await drag(stage, [[.15,.24],[.18,.4],[.28,.3]]);
  await until(async () => await tally() === 2, 'draw a second temporary mark before retaining');
  await hit('undo the second mark before retaining ink', undo);
  await until(async () => await tally() === 1, 'exclude the undone mark from the retained slide');
  await hit('persist ink via the native slideshow exit', show + ' button[aria-label="关闭"]');
  await until(async () => (await nativeInk()).length === 2, 'turn the retained mark into a native InkML stroke');
  const quick = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  assert.equal((await nativeStatus()).cursor, beforeShow.cursor + 1);
  await hit('undo the whole retained ink transaction', quick('撤销'));
  await until(async () => (await nativeInk()).length === 1, 'restore the authored ink exactly once');
  assert.equal((await nativeStatus()).cursor, beforeShow.cursor);
  await hit('redo retained ink', quick('重做'));
  await until(async () => (await nativeInk()).length === 2, 'redo the same native stroke without duplicates');
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  assert.equal((await nativeInk()).length, 2);
  assert.equal(await count(canvas + ' .office-slide-ink polyline'), 3);
  await shot('checklist-pptx-68-retained-native-ink-reopened');
  await capture('pptx-68-slideshow-ink-desktop-reopened.pptx');
  await edit();
  await ribbonTab('放映');
  await hit('arm retaining ink before switching to the reader', command('保留放映墨迹'));
  await hit('enter the same document in read-only mode', '.document-mode[aria-label="只读"]');
  const reader = '.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]';
  await until(() => evaluate('Boolean(' + ui(reader) + ')'), 'render the read-only playback entry');
  const readerRevision = (await nativeStatus()).revision;
  await mouseClick(reader);
  const persistedOnStage = stage + ' .office-slide-ink polyline';
  await until(async () => await count(persistedOnStage) === 3, 'play the original and newly saved native ink after reopening');
  await hit('draw temporary ink during a read-only slideshow', show + ' button[aria-label="放映墨迹笔"]');
  await drag(stage, [[.22,.25],[.29,.42],[.37,.28]]);
  await until(async () => await tally() === 1, 'show the read-only temporary drawing');
  await hit('exit the read-only slideshow', show + ' button[aria-label="关闭"]');
  await until(async () => await count(show) === 0, 'close the read-only slideshow');
  assert.equal((await nativeStatus()).revision, readerRevision);
  assert.equal((await nativeInk()).length, 2);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-119-show-controls-proof.json'), JSON.stringify({
    remotePages: ids.slice(0, 2), stroke: temporaryPoints, unchangedStageRevision: beforeShow.revision,
    retainedCount: (await nativeInk()).length, persistedStagePaths: 3, unchangedReadOnlyRevision: readerRevision,
  }, null, 2) + '\n');
  await toggleMax(false);
  passed('PPTX-119 remote keys, focus ownership, local ink undo/redo, retention and read-only exit');
  passed('PPTX-P193','PPTX-E210','PPTX-E211','PPTX-E311','PPTX-E312','PPTX-E314','PPTX-E323','PPTX-E324');
}
