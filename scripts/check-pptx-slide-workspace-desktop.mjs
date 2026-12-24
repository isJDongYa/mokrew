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
import { copyFileSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const fixture = 'pptx-10-saved-view-and-guides.pptx';
const viewport = '.document-body';
const page = viewport + ' .slide-surface[data-document-page="1"]:not([hidden])';
const marker = page + ' [data-slide-shape="5"]';
const workspace = viewport + ' .office-slide-workspace';
const zoom = '.slide-status-tools input[data-zoom]';
const zoomSlider = '.slide-status-tools .slide-zoom-slider';
const show = '.office-slideshow[open]';
const showPage = show + ' .office-slideshow-viewport .slide-surface';
const action = (scope, label) => scope + ' button[aria-label=' + JSON.stringify(label) + ']';
const tab = label => '.document-ribbon [role="tab"][aria-label=' + JSON.stringify(label) + ']';
export const pptxSlideWorkspaceFixtures = [fixture];

export async function checkPptxSlideWorkspaceDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const presentation = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const bounds = async () => (await presentation()).slides[0].elements.find(shape => shape.id === '5').bounds;
  const visible = selector => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`);
  const rectangle = selector => evaluate(`${ui(selector)}.getBoundingClientRect().toJSON()`);
  const owning = (selector, point) => evaluate(`(() => {
    const hit = document.elementFromPoint(${point.x}, ${point.y});
    return ${ui(selector)}.contains(hit);
  })()`);
  const ready = async () => {
    const revision = String((await status()).revision);
    await until(() => evaluate(`${ui(page)}?.dataset.documentRevision === ${JSON.stringify(revision)}`),
      'paint the committed editable slide revision');
  };
  const key = async (key, code) => {
    for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: code });
    }
  };
  const mouse = (type, point, modifiers = 0) => call('Input.dispatchMouseEvent', {
    type, ...point, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1, modifiers,
  });
  const click = async point => {
    await mouse('mousePressed', point);
    await mouse('mouseReleased', point);
  };
  const settleCanvas = async () => {
    // Wait for the ruler and scrollbar resize observers before measuring drag coordinates.
    await until(() => evaluate(`new Promise(resolve => {
      const rect = () => JSON.stringify(${ui(page)}.getBoundingClientRect().toJSON());
      requestAnimationFrame(() => {
        const first = rect();
        requestAnimationFrame(() => requestAnimationFrame(() => resolve(rect() === first)));
      });
    })`), 'fit the editable paper and settle the viewport geometry');
  };
  const fitPage = async () => {
    await hit('fit the editable paper in its workspace', action('.slide-status-tools', '适应整页'));
    await settleCanvas();
  };
  const theme = async (label, mode) => {
    await hit('open workbench account controls', '#activity [data-rail-view="account"]');
    await hit('open workbench settings', action('.management-home', '设置'));
    await hit('choose the appearance settings', action('.settings-tabs', '常规'));
    await hit('select the ' + mode + ' theme', action('.theme-options', label));
    await hit('apply the selected theme', '.management-footer .primary-button');
    await until(() => evaluate(`document.documentElement.dataset.theme === ${JSON.stringify(mode)}`), 'apply the desktop theme');
    await hit('return to the saved slide', action('.management-header', '关闭管理中心'));
    await ready();
  };
  const edit = async () => {
    await hit('enter the native slide editor', '.document-mode[aria-label="编辑"]');
    await until(async () => await visible(workspace) && await visible(marker), 'mount editable paper and work area');
    await ready();
  };
  const screenshotPixels = async points => {
    const { width, height } = await evaluate('({ width: innerWidth, height: innerHeight })');
    const { data } = await call('Page.captureScreenshot', { format: 'png' });
    const image = await loadImage(Buffer.from(data, 'base64'));
    return points.map(point => pixel(image, Math.floor(point.x * image.width / width), Math.floor(point.y * image.height / height)));
  };
  const pixel = (image, x, y) => {
    const canvas = createCanvas(1, 1);
    const graphics = canvas.getContext('2d');
    graphics.drawImage(image, x, y, 1, 1, 0, 0, 1, 1);
    return [...graphics.getImageData(0, 0, 1, 1).data];
  };
  const paint = hex => [...hex.replace('#', '').matchAll(/../gu)].map(channel => parseInt(channel[0], 16)).concat([255]);
  const panToLeft = async () => {
    const frame = await rectangle(viewport);
    await call('Input.dispatchMouseEvent', { type: 'mouseWheel', x: frame.x + frame.width * .4,
      y: frame.y + frame.height * .45, deltaX: -2000, deltaY: 0 });
    await until(() => evaluate(`${ui(viewport)}.scrollLeft <= 1`), 'scroll to the expanded left work area');
  };

  await resize(1580, 940);
  await openOffice(fixture, page);
  assert.equal(await visible(workspace), false);
  await edit();
  await hit('use the actual native slide scale', action('.slide-status-tools', '原始大小'));
  await until(() => evaluate(`${ui(zoom)}?.value === '100%'`), 'show 100 percent');
  await hit('zoom out one step with the status control', action('.slide-status-tools', '缩小'));
  await until(() => evaluate(`${ui(zoom)}?.value === '90%'`), 'show the lower zoom percentage');
  await hit('zoom in one step with the status control', action('.slide-status-tools', '放大'));
  await until(() => evaluate(`${ui(zoom)}?.value === '100%'`), 'restore the original zoom percentage');
  const target = '.office-active-object[data-slide-shape="5"]';
  await hit('select the native object before changing zoom', marker);
  await until(() => visible(page + ' ' + target), 'show the selected native shape');
  await valueOf(zoom, '170%');
  const oldPaper = await rectangle(page);
  const beforeZoom = await status();
  const clip = await rectangle(viewport);
  const anchor = { x: clip.x + clip.width * .58, y: clip.y + clip.height * .47 };
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...anchor, modifiers: 2, deltaX: 0, deltaY: -95 });
  const newPaper = await until(async () => {
    const next = await rectangle(page);
    return next.width > oldPaper.width * 1.2 && next;
  }, 'Ctrl-wheel changes the real slide scale');
  const zoomError = {
    x: newPaper.left + (anchor.x - oldPaper.left) * newPaper.width / oldPaper.width - anchor.x,
    y: newPaper.top + (anchor.y - oldPaper.top) * newPaper.height / oldPaper.height - anchor.y,
  };
  assert.ok(Math.abs(zoomError.x) <= 1 && Math.abs(zoomError.y) <= 1, JSON.stringify(zoomError));
  const percent = await evaluate(`${ui(zoomSlider)}.valueAsNumber`);
  await evaluate(`${ui(zoomSlider)}.focus()`);
  await key('ArrowLeft', 37);
  await until(() => evaluate(`${ui(zoom)}?.value === ${JSON.stringify(percent - 1 + '%')}`), 'use the real zoom range with the keyboard');
  assert.equal(await visible(page + ' ' + target), true);
  assert.equal((await status()).revision, beforeZoom.revision);
  await fitPage();
  await shot('pptx-002-fit-page-with-workspace');
  passed('PPTX-002 native zoom slider and pointer anchor');

  const original = await bounds();
  const initial = await status();
  const before = await rectangle(marker);
  const sheet = await rectangle(page);
  const grab = { x: before.left + before.width * .82, y: before.top + before.height * .14 };
  const release = { x: sheet.left + before.width * .23, y: grab.y };
  assert.ok(await owning(marker, grab));
  await mouse('mousePressed', grab);
  await mouse('mouseMoved', { x: (grab.x + release.x) / 2, y: grab.y }, 1);
  await mouse('mouseMoved', release, 1);
  await until(async () => (await rectangle(marker)).left < sheet.left - 20, 'paint drag preview beyond the slide edge');
  assert.deepEqual(await bounds(), original);
  const moveReadout = await evaluate(`${ui('.office-slide-gesture-readout')}?.textContent`);
  assert.match(moveReadout, /^X -.+ · Y .+ pt$/u);
  await shot('pptx-041-move-past-page-edge-preview');
  await mouse('mouseReleased', release, 1);
  assert.equal(await visible('.office-slide-gesture-readout'), false);
  const crossing = await until(async () => {
    const next = await bounds();
    return next.x < 0 && next.x + next.width > 0 && next;
  }, 'commit one native move across the paper edge');
  assert.equal(crossing.y, original.y);
  assert.equal((await status()).cursor, initial.cursor + 1);
  assert.ok(Math.abs((crossing.x - original.x) * sheet.width / (await presentation()).slideSize.width - (release.x - grab.x)) <= 1);
  await ready();
  await panToLeft();
  await settleCanvas();
  const partial = await rectangle(marker);
  const edge = await rectangle(page);
  // Keep the press outside the sheet and clear of the selected object's resize handles.
  const outside = { x: edge.left - 9, y: partial.top + partial.height * .48 };
  assert.ok(partial.left < outside.x && outside.x < edge.left && await owning(marker, outside));
  assert.equal(await evaluate(`Boolean(document.elementFromPoint(${outside.x},${outside.y})?.closest('.office-slide-resize-handle'))`), false);
  const whollyOutside = { x: outside.x - (partial.right - edge.left) - 8, y: outside.y };
  const frame = await rectangle(viewport);
  assert.ok(whollyOutside.x > frame.left + 5, 'the editable viewport can show the off-slide destination');
  await mouse('mousePressed', outside);
  await mouse('mouseMoved', whollyOutside, 1);
  await mouse('mouseReleased', whollyOutside, 1);
  const farther = await until(async () => {
    const next = await bounds();
    return next.x + next.width < 0 && next;
  }, 'pick up an object by its off-slide portion and move it farther off the page');
  await ready();
  await panToLeft();

  const rim = await rectangle(page);
  const body = await rectangle(marker);
  const empty = { x: Math.min(rim.left - 7, body.left + body.width * .45), y: body.bottom + 10 };
  assert.ok(await owning(workspace, empty) && !await owning(marker, empty));
  await click(empty);
  const selected = marker + '.office-active-object';
  assert.equal(await visible(selected), false);
  const marqueeStart = { x: body.left - 8, y: body.top - 9 };
  const marqueeEnd = { x: body.right + 10, y: body.bottom + 10 };
  assert.ok(await owning(workspace, marqueeStart) && !await owning(marker, marqueeStart));
  await mouse('mousePressed', marqueeStart);
  await mouse('mouseMoved', { x: marqueeStart.x + 2, y: marqueeStart.y + 1 });
  assert.equal(await visible(page + ' .office-slide-marquee'), false);
  await mouse('mouseMoved', marqueeEnd);
  await until(() => visible(marker + '[data-slide-marquee-candidate]'), 'preview the same off-slide candidate covered by the marquee');
  await shot('pptx-020-workspace-marquee-preview');
  await key('Escape', 27);
  assert.equal(await visible(marker + '[data-slide-marquee-candidate]'), false);
  assert.equal(await visible(selected), false);
  await mouse('mouseReleased', marqueeEnd);
  await mouse('mousePressed', marqueeStart);
  await mouse('mouseMoved', marqueeEnd);
  await mouse('mouseReleased', marqueeEnd);
  assert.equal(await visible(selected), true);
  assert.deepEqual(await bounds(), farther);
  await mouse('mousePressed', marqueeStart);
  const skim = { x: body.left - 1, y: marqueeEnd.y };
  await mouse('mouseMoved', skim);
  assert.equal(await visible(page + '[data-slide-marquee-active]'), true);
  assert.equal(await visible(marker + '[data-slide-marquee-candidate]'), false);
  await key('Escape', 27);
  await mouse('mouseReleased', skim);
  assert.equal(await visible(selected), true);
  passed('PPTX-020 empty work area and consistent marquee candidate');

  const returnGrab = { x: body.left + body.width * .78, y: body.top + body.height * .22 };
  const returnRelease = { x: rim.left + body.width * .32, y: returnGrab.y };
  assert.ok(await owning(marker, returnGrab));
  await mouse('mousePressed', returnGrab);
  await mouse('mouseMoved', returnRelease, 1);
  await mouse('mouseReleased', returnRelease, 1);
  const returned = await until(async () => {
    const next = await bounds();
    return next.x > farther.x && next.x < 0 && next.x + next.width > 0 && next;
  }, 'drag a fully off-slide shape back onto the page');
  await ready();
  for (const [label, sequence] of [['撤销', [farther, crossing, original]], ['重做', [crossing, farther, returned]]]) {
    for (const expected of sequence) {
      await hit(label + ' the native move', action('.office-quick-actions', label) + ':not(:disabled)');
      await until(async () => (await bounds()).x === expected.x, label + ' one original boundary movement');
      assert.deepEqual(await bounds(), expected);
      await ready();
    }
  }
  await saveDocument();
  await reopenSavedOffice(fixture, page);
  assert.deepEqual(await bounds(), returned);
  await edit();
  assert.deepEqual(await bounds(), returned);
  const deck = await presentation();
  const fill = paint(deck.slides[0].elements.find(shape => shape.id === '5').fill.color);
  const colorY = (returned.y + .14 * returned.height) / deck.slideSize.height;
  const thumb = '.office-nav [data-slide-number="1"] .slide-surface';
  await until(() => visible(thumb), 'render the current slide thumbnail from the saved file');
  assert.equal(await evaluate(`getComputedStyle(${ui(thumb)}).overflowX`), 'hidden');
  assert.equal(await evaluate(`getComputedStyle(${ui(page)}).overflowX`), 'visible');
  const themes = {};
  for (const [label, mode] of [['深色', 'dark'], ['浅色', 'light']]) {
    await theme(label, mode);
    await fitPage();
    await panToLeft();
    const sheet = await rectangle(page);
    const miniature = await rectangle(thumb);
    const edge = await until(async () => {
      const [inside, outside] = await screenshotPixels([
        { x: miniature.left + 3, y: miniature.top + miniature.height * colorY },
        { x: miniature.left - 3, y: miniature.top + miniature.height * colorY },
      ]);
      return inside.join() === fill.join() && { inside, outside };
    }, 'paint the saved shape up to the real thumbnail boundary');
    assert.notDeepEqual(edge.outside, fill);
    const [visibleOutside, emptyWorkspace] = await screenshotPixels([
      { x: sheet.left - 7, y: sheet.top + sheet.height * colorY },
      { x: sheet.left - 14, y: sheet.top + sheet.height * .68 },
    ]);
    assert.deepEqual(visibleOutside, fill);
    const css = await evaluate(`({ pagePaint: getComputedStyle(${ui(page)}).backgroundColor,
      edge: getComputedStyle(${ui(page)}).boxShadow, workspace: getComputedStyle(${ui(viewport)}).backgroundColor })`);
    themes[mode] = { edge, emptyWorkspace, css };
    await shot('pptx-001-editor-and-thumbnail-' + mode);
  }
  assert.equal(themes.light.css.pagePaint, themes.dark.css.pagePaint);
  assert.notEqual(themes.light.css.edge, themes.dark.css.edge);
  assert.notEqual(themes.light.css.workspace, themes.dark.css.workspace);
  assert.notDeepEqual(themes.light.emptyWorkspace, themes.dark.emptyWorkspace);
  await hit('show the native play tools', tab('放映'));
  await hit('present the saved slide full-screen in the workbench', action('.document-ribbon', '从头放映'));
  await until(() => visible(showPage + ' [data-presentation-shape="5"]'), 'present the saved boundary-crossing shape');
  // A width-constrained show has no off-paper pixel on either side. Give
  // the crossing shape a measurable left gutter before sampling the frame.
  await resize(1880, 840);
  const showRect = await until(async () => {
    const rect = await rectangle(showPage);
    return rect.left >= 10 && rect.width > 0 && rect;
  }, 'reserve a real margin for the slideshow clipping check');
  const y = showRect.top + colorY * showRect.height;
  const [onPaper, offPaper] = await screenshotPixels([{ x: showRect.left + 5, y }, { x: showRect.left - 5, y }]);
  assert.deepEqual(onPaper, fill);
  assert.notDeepEqual(offPaper, fill);
  await shot('pptx-001-workspace-saved-slideshow-crop');
  await hit('leave the running slideshow', action(show, '关闭'));
  await resize(1580, 940);
  await hit('open the native image export tools', tab('工具'));
  const output = join(savedChecklistSamples ?? project, 'slide-raster');
  mkdirSync(output, { recursive: true });
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: output });
  let raster;
  try {
    await hit('export the saved presentation slide as PNG', action('.document-ribbon', '导出当前幻灯片图像'));
    raster = await until(() => {
      const file = readdirSync(output).find(name => name.endsWith('.png'));
      return file && loadImage(readFileSync(join(output, file)));
    }, 'download and decode the actual slide PNG');
  } finally {
    await call('Page.setDownloadBehavior', { behavior: 'default' });
  }
  assert.deepEqual([raster.width, raster.height], [deck.slideSize.width / 9525, deck.slideSize.height / 9525]);
  assert.deepEqual(pixel(raster, 5, Math.floor((returned.y + .14 * returned.height) / 9525)), fill);
  if (savedChecklistSamples) {
    copyFileSync(join(project, fixture), join(savedChecklistSamples, 'workspace-slide-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'workspace-proof.json'),
      JSON.stringify({ original, crossing, farther, returned, zoomError, moveReadout, themes,
        onPaper, offPaper, raster: [raster.width, raster.height] }, null, 2));
  }
  passed('PPTX-001 editor pasteboard, reopened slide, thumbnail, slideshow and actual PNG');

  await fitPage();
  await panToLeft();
  const constrainedStart = await bounds();
  const constrainedStatus = await status();
  const rest = await rectangle(marker);
  const paper = await rectangle(page);
  const pickup = { x: rest.left + rest.width * .81, y: rest.top + rest.height * .18 };
  const at = (x, y) => ({ x: pickup.x + x, y: pickup.y + y });
  const delta = async () => {
    const current = await rectangle(marker);
    return { x: current.left - rest.left, y: current.top - rest.top };
  };
  const axisGuide = page + ' .office-slide-move-axis';
  const guide = () => evaluate(`${ui(axisGuide)}?.dataset.orientation`);
  const close = (actual, expected) => assert.ok(Math.abs(actual - expected) <= .65, JSON.stringify({ actual, expected }));
  assert.ok(await owning(marker, pickup));
  await mouse('mousePressed', pickup, 8);
  await mouse('mouseMoved', at(2, 2), 8);
  assert.equal(await visible(axisGuide), false);
  await mouse('mouseMoved', at(12, 12), 8);
  const tied = await delta();
  assert.ok(tied.x > 6);
  close(tied.y, 0);
  assert.equal(await guide(), 'horizontal');
  await mouse('mouseMoved', at(52, 64), 8);
  const horizontal = await delta();
  assert.ok(horizontal.x > 44);
  close(horizontal.y, 0);
  assert.equal(await guide(), 'horizontal');
  await shot('pptx-042-horizontal-constraint');
  await mouse('mouseMoved', at(52, 64));
  const freed = await delta();
  close(freed.x, horizontal.x);
  close(freed.y, horizontal.y);
  assert.equal(await visible(axisGuide), false);
  await mouse('mouseMoved', at(68, 82));
  const diagonal = await delta();
  assert.ok(diagonal.x > freed.x + 8 && diagonal.y > freed.y + 8);
  await mouse('mouseMoved', at(68, 82), 8);
  close((await delta()).x, diagonal.x);
  close((await delta()).y, diagonal.y);
  await mouse('mouseMoved', at(71, 108), 8);
  const vertical = await delta();
  close(vertical.x, diagonal.x);
  assert.ok(vertical.y > diagonal.y + 18);
  assert.equal(await guide(), 'vertical');
  await shot('pptx-042-vertical-constraint');
  await key('Escape', 27);
  await mouse('mouseReleased', at(71, 108), 8);
  await until(async () => !await visible(axisGuide), 'remove the axis guide on cancellation');
  assert.deepEqual(await bounds(), constrainedStart);
  assert.equal((await status()).cursor, constrainedStatus.cursor);
  assert.equal((await status()).revision, constrainedStatus.revision);
  close((await delta()).x, 0);
  close((await delta()).y, 0);

  await mouse('mousePressed', pickup, 8);
  await mouse('mouseMoved', at(20, 48), 9);
  const verticalPreview = await delta();
  close(verticalPreview.x, 0);
  close(verticalPreview.y, 48);
  await mouse('mouseReleased', at(20, 48), 9);
  const axisEnd = await until(async () => {
    const result = await bounds();
    return result.y > constrainedStart.y && result;
  }, 'write one vertical movement to the native presentation');
  assert.equal(axisEnd.x, constrainedStart.x);
  assert.equal(axisEnd.width, constrainedStart.width);
  assert.equal(axisEnd.height, constrainedStart.height);
  close((axisEnd.y - constrainedStart.y) * paper.height / deck.slideSize.height, verticalPreview.y);
  assert.equal((await status()).cursor, constrainedStatus.cursor + 1);
  assert.equal(await visible(axisGuide), false);
  await ready();
  await valueOf(zoom, '250%');
  await until(() => evaluate(`${ui(zoom)}?.value === '250%'`), 'magnify the paper before testing history selection visibility');
  const selectionInView = () => evaluate(`(() => {
    const clip = ${ui(viewport)}.getBoundingClientRect();
    const node = ${ui(marker)};
    const box = node?.getBoundingClientRect();
    return Boolean(box?.width && box.right > clip.left && box.left < clip.right && box.bottom > clip.top && box.top < clip.bottom);
  })()`);
  const historyVisibility = [];
  for (const [label, expected] of [['撤销', constrainedStart], ['重做', axisEnd]]) {
    const view = await rectangle(viewport);
    await call('Input.dispatchMouseEvent', { type: 'mouseWheel', x: view.left + view.width * .5, y: view.top + view.height * .5,
      deltaX: 2500, deltaY: 0 });
    await until(async () => !await selectionInView(), 'pan the chosen drawing fully outside the viewport before using history');
    const beforeScroll = await evaluate(`${ui(viewport)}.scrollLeft`);
    await hit(label + ' the axis-constrained move', action('.office-quick-actions', label) + ':not(:disabled)');
    await until(async () => (await bounds()).y === expected.y, label + ' the committed axis');
    assert.deepEqual(await bounds(), expected);
    await ready();
    await until(async () => await selectionInView() && await visible(page + ' ' + target),
      label + ' restores the selected object inside the viewport');
    const afterScroll = await evaluate(`${ui(viewport)}.scrollLeft`);
    assert.ok(afterScroll < beforeScroll);
    historyVisibility.push({ label, beforeScroll, afterScroll, nativeBounds: expected });
  }
  await saveDocument();
  await reopenSavedOffice(fixture, page);
  assert.deepEqual(await bounds(), axisEnd);
  await edit();
  await hit('show the saved axis-constrained slide', tab('放映'));
  await hit('present after reopening the native document', action('.document-ribbon', '从头放映'));
  const shownShape = showPage + ' [data-presentation-shape="5"]';
  await until(() => visible(shownShape), 'render the moved shape after reopening in the slideshow');
  const shownPaper = await rectangle(showPage);
  const shownBox = await rectangle(shownShape);
  close(shownBox.left - shownPaper.left, axisEnd.x * shownPaper.width / deck.slideSize.width);
  close(shownBox.top - shownPaper.top, axisEnd.y * shownPaper.height / deck.slideSize.height);
  await hit('close the slideshow with the moved shape', action(show, '关闭'));
  if (savedChecklistSamples) {
    copyFileSync(join(project, fixture), join(savedChecklistSamples, 'axis-move-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'axis-move-proof.json'),
      JSON.stringify({ tied, horizontal, freed, diagonal, vertical, verticalPreview, constrainedStart, axisEnd, historyVisibility }, null, 2) + '\n');
  }
  passed('PPTX-042 horizontal tie break, continuous Shift transitions, cancellation and saved native geometry');
  passed('PPTX-UI-009 native history brings the selection back into view');
}
