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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';
import { slidePreviewWritesWhileStill } from './check-pptx-frame-scheduling-desktop.mjs';

const sample = 'pptx-23-picture-editing-and-shared-assets.pptx';
export const pptxVisualCropFixtures = [sample];
export const pptxCropContrastFixtures = ['pptx-06-embedded-pictures-and-links.pptx', 'pptx-24-picture-colour-and-luminance.pptx'];
const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const tools = '.office-slide-quick-tools[aria-label="图片裁剪操作"]';
const picker = tools + ' select[aria-label="裁剪比例和适应方式"]';
const frame = '.office-slide-crop-box';
const art = '.office-slide-crop-art';
const handle = (x, y) => frame + ' button[data-x=' + JSON.stringify(x) + '][data-y=' + JSON.stringify(y) + ']';

function clip(shape) {
  return { crop: shape.crop, bounds: shape.bounds, rotation: shape.rotation, flipHorizontal: shape.flipHorizontal,
    flipVertical: shape.flipVertical, resourceId: shape.resourceId };
}
function near(a, b, tolerance = .2) {
  assert.ok(Math.abs(a - b) <= tolerance, `${a} must be within ${tolerance} of ${b}`);
}
function expectedBounds(shape, box) {
  const { x, y, width, height } = shape.bounds;
  const nextWidth = width * box.width / 100, nextHeight = height * box.height / 100;
  const vx = (box.x + box.width / 2 - 50) / 100 * width * (shape.flipHorizontal ? -1 : 1);
  const vy = (box.y + box.height / 2 - 50) / 100 * height * (shape.flipVertical ? -1 : 1);
  const angle = shape.rotation * Math.PI / 180;
  return { x: Math.round(x + width / 2 + vx * Math.cos(angle) - vy * Math.sin(angle) - nextWidth / 2),
    y: Math.round(y + height / 2 + vx * Math.sin(angle) + vy * Math.cos(angle) - nextHeight / 2),
    width: Math.round(nextWidth), height: Math.round(nextHeight) };
}

export async function checkPptxVisualCropDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const file = join(project, sample);
  const originalFile = readFileSync(file);
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const readImage = async () => (await deck()).slides[0].elements.find(item => item.name === 'Gauge original');
  const wait = (selector, reason) => until(() => evaluate('Boolean(' + ui(selector) + ')'), reason);
  const edit = () => hit('enter the native picture editor', '.document-mode[aria-label="编辑"]');
  const key = async (key, number) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode: number });
  };
  const gesture = async (selector, dx, dy, observe) => {
    const at = await mousePoint(selector);
    const direction = await evaluate(`(() => {
      const position = node => {
        const rect = ${ui(frame)}.querySelector(node).getBoundingClientRect();
        return [rect.left + rect.width / 2, rect.top + rect.height / 2];
      };
      const a = position('[data-x="left"][data-y="top"]');
      const b = position('[data-x="right"][data-y="top"]');
      const c = position('[data-x="left"][data-y="bottom"]');
      return { x: (b[0] - a[0]) * ${dx} + (c[0] - a[0]) * ${dy},
        y: (b[1] - a[1]) * ${dx} + (c[1] - a[1]) * ${dy} };
    })()`);
    const to = { x: at.x + direction.x, y: at.y + direction.y };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1 });
    try {
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, button: 'left', buttons: 1 });
      await observe();
    } finally {
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
    }
  };
  const preview = () => evaluate(`(() => {
    const frame = ${ui(frame)}, artwork = ${ui(art)}, shade = artwork.querySelector('.office-slide-crop-shade');
    const img = artwork.querySelector('img');
    const box = node => ({ x: parseFloat(node.style.left), y: parseFloat(node.style.top),
      width: parseFloat(node.style.width), height: parseFloat(node.style.height) });
    return { frame: box(frame), picture: box(artwork), contour: getComputedStyle(artwork).outlineStyle,
      shade: getComputedStyle(shade).backgroundColor, cutout: getComputedStyle(shade).clipPath,
      natural: [img.naturalWidth, img.naturalHeight], option: ${ui(picker)}?.value };
  })()`);
  const complete = () => hit('confirm the picture crop draft', tools + ' button[aria-label="应用裁剪"]');
  const cancel = () => hit('exit without applying the crop', tools + ' button[aria-label="取消裁剪"]');
  const history = caption => hit(caption, '.office-quick-actions button[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)');
  const settled = async () => {
    const { revision } = await state();
    await until(() => evaluate(ui(page) + '?.dataset.documentRevision === ' + JSON.stringify(String(revision))), 'paint the current native picture revision');
  };
  const expectClip = (expected, description) => until(async () => {
    const value = await readImage();
    return JSON.stringify(clip(value)) === JSON.stringify(clip(expected)) && value;
  }, description);

  await resize(1580, 925);
  await switchDesktopTheme(context, '深色', 'dark');
  await openOffice(sample, page);
  await edit();
  const original = await readImage();
  assert.equal(original.rotation, 11);
  assert.equal(original.flipHorizontal, true);
  const shape = page + ' [data-slide-shape=' + JSON.stringify(original.id) + ']';
  const normalHandles = shape + ' .office-slide-resize-handles';
  const itemInAnyMode = '[data-slide-text-object="slide:' + original.id + '"]';
  const show = '.office-slideshow[open]';
  const shownPicture = show + ' .office-slideshow-stage [data-presentation-shape=' + JSON.stringify(original.id)
    + '] [data-slide-picture-source] > img';
  const projectedCrop = (selector, expected) => {
    const crop = expected.crop;
    const width = 100 - crop.left - crop.right, height = 100 - crop.top - crop.bottom;
    const projection = [10000 / width, 10000 / height, -100 * crop.left / width, -100 * crop.top / height];
    return until(() => evaluate(`(() => {
      const picture = ${ui(selector)};
      if (!picture?.naturalWidth) return false;
      return ['width', 'height', 'left', 'top'].every((key, index) =>
        Math.abs(parseFloat(picture.style[key]) - ${JSON.stringify(projection)}[index]) < .01);
    })()`), 'render the exact native source rectangle for the picture');
  };
  const play = async (expected, screenshot) => {
    await hit('open the live slideshow ribbon', ribbon + ' [role=tab][aria-label="放映"]');
    await hit('play the rendered picture from its current slide', ribbon + ' button[aria-label="从当前页放映"]');
    await projectedCrop(shownPicture, expected);
    await shot(screenshot);
    await hit('exit actual playback', show + ' button[aria-label="关闭"]');
  };
  const checkpoint = async (expected, name) => {
    await saveDocument();
    if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'pptx-visual-crop-' + name + '-reopened.pptx'));
    await reopenSavedOffice(sample, page);
    await expectClip(expected, 'reopen the saved picture and its exact crop and frame');
    await projectedCrop(page + ' ' + itemInAnyMode + ' [data-slide-picture-source] > img', expected);
    await edit();
    await settled();
  };
  const start = async () => {
    await wait(shape, 'paint the original picture in the editable slide');
    if (!await evaluate(ui(shape) + '.classList.contains("office-active-object")')) await mouseClick(shape);
    await wait(shape + '.office-active-object', 'select the genuine authored picture');
    await hit('open the native picture-format ribbon', ribbon + ' [role=tab][aria-label="图片工具"]');
    await hit('enter the canvas crop tool', ribbon + ' button[aria-label="在画布上裁剪"]:not(:disabled)');
    await wait(frame, 'show the editable crop frame');
    await until(() => evaluate(ui(art + ' img') + '.naturalWidth > 0'), 'decode the unchanged picture into the crop preview');
  };
  const finished = async () => {
    await until(() => evaluate('!' + ui(frame) + ' && Boolean(' + ui(shape + '.office-active-object') + ')'),
      'restore the selected native picture after leaving crop mode');
  };
  const seed = await state();
  await start();
  const first = await preview();
  assert.equal(first.contour, 'dashed');
  assert.match(first.cutout, /polygon\(evenodd/u);
  assert.equal(await evaluate(`getComputedStyle(${ui(normalHandles)}).visibility`), 'hidden');
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(frame + ' button') + ').length'), 8);
  assert.equal(await evaluate(`getComputedStyle(${ui(handle('left', 'top'))}, '::before').borderLeftWidth`), '3px');
  let edge;
  await gesture(handle('left', 'center'), .18, 0, async () => {
    edge = await until(async () => {
      const current = await preview();
      return current.frame.width < 90 && current;
    }, 'move only the crop edge along the rotated and mirrored local x axis');
    near(edge.frame.height, 100);
    near(edge.frame.y, 0);
    assert.deepEqual(edge.picture, first.picture);
    assert.equal((await state()).revision, seed.revision);
    await shot('pptx-072-073-transformed-crop-mask');
    await key('Escape', 27);
  });
  await finished();
  assert.equal(await evaluate(`getComputedStyle(${ui(normalHandles)}).visibility`), 'visible');
  assert.equal((await state()).revision, seed.revision);
  await expectClip(original, 'restore the authored rectangle and crop on Escape');

  await start();
  let minimum, minimumLabel;
  await gesture(handle('left', 'center'), 1.08, 0, async () => {
    minimum = await until(async () => {
      const current = await preview();
      return current.frame.width < 3 && current;
    }, 'clamp the edge before the crop frame becomes empty');
    near(minimum.frame.width, first.picture.width * .01);
    near(minimum.frame.height, 100);
    minimumLabel = await evaluate(ui('.office-slide-gesture-readout[data-slide-size-limited]') + '?.textContent');
    assert.match(minimumLabel, /裁剪边界/u);
    assert.equal((await state()).revision, seed.revision);
    await shot('pptx-038-crop-visual-minimum-boundary');
  });
  await cancel();
  await finished();

  await start();
  let corner, idleCropWrites;
  await gesture(handle('left', 'top'), .14, .14, async () => {
    corner = await until(async () => {
      const current = await preview();
      return current.frame.width < 92 && current.frame.height < 92 && current;
    }, 'move the L-shaped crop corner on both transformed local axes');
    assert.deepEqual(corner.picture, first.picture);
    assert.equal((await state()).revision, seed.revision);
    idleCropWrites = await slidePreviewWritesWhileStill(context, frame);
    assert.equal(idleCropWrites, 0);
  });
  const releasedCrop = await preview();
  assert.deepEqual(releasedCrop, corner);
  assert.equal(await evaluate(`Boolean(${ui('.office-slide-gesture-readout')})`), false);
  await key('Enter', 13);
  const trimmed = await until(async () => {
    const next = await readImage();
    return next.crop.left > original.crop.left && next.crop.top > original.crop.top && next;
  }, 'commit the transformed crop once using Enter');
  const expected = expectedBounds(original, corner.frame);
  for (const property of Object.keys(expected)) near(trimmed.bounds[property], expected[property], 2);
  assert.equal(trimmed.rotation, original.rotation);
  assert.equal(trimmed.flipHorizontal, original.flipHorizontal);
  assert.equal((await state()).cursor, seed.cursor + 1);
  await settled();
  await finished();
  await history('撤销');
  await expectClip(original, 'undo both the picture trim and native frame together');
  await history('重做');
  await expectClip(trimmed, 'redo both the picture trim and native frame together');
  await settled();
  await checkpoint(trimmed, 'trimmed');
  await play(trimmed, 'pptx-073-edge-and-corner-real-slideshow');

  await start();
  const beforePan = await preview();
  const beforePanState = await state();
  let moved;
  await gesture(frame, .16, .09, async () => {
    moved = await until(async () => {
      const current = await preview();
      return current.picture.x > beforePan.picture.x + 10 && current.picture.y > beforePan.picture.y + 5 && current;
    }, 'move the bitmap under a fixed crop frame');
    assert.deepEqual(moved.frame, beforePan.frame);
    assert.notEqual(moved.cutout, beforePan.cutout);
    assert.equal((await state()).revision, beforePanState.revision);
  });
  let limited;
  await gesture(frame, .7, .6, async () => {
    limited = await until(async () => {
      const current = await preview();
      return Math.abs(current.picture.x) < .2 && Math.abs(current.picture.y) < .2 && current;
    }, 'clamp the image motion before exposing empty space');
    assert.deepEqual(limited.frame, beforePan.frame);
    await shot('pptx-074-fixed-frame-picture-pan');
  });
  await complete();
  const panned = await until(async () => {
    const next = await readImage();
    return next.crop.left === 0 && next.crop.top === 0 && next;
  }, 'save only the new source offset for the fixed crop frame');
  assert.deepEqual(panned.bounds, trimmed.bounds);
  assert.equal((await state()).cursor, beforePanState.cursor + 1);
  await settled();
  await history('撤销');
  await expectClip(trimmed, 'undo the bitmap motion without changing the frame');
  await history('重做');
  await expectClip(panned, 'redo the bitmap motion without changing the frame');
  await settled();
  await checkpoint(panned, 'panned');
  await play(panned, 'pptx-074-pan-real-slideshow');

  await switchDesktopTheme(context, '浅色', 'light');
  await start();
  const bright = await preview();
  assert.notEqual(bright.shade, first.shade);
  const nativeRatio = bright.natural[0] / bright.natural[1];
  await valueOf(picker, '1:1');
  const square = await preview();
  assert.equal(square.option, '1:1');
  const projectedAspect = box => box.width / box.height * panned.bounds.width / panned.bounds.height;
  near(projectedAspect(square.frame), 1, .0001);
  await gesture(handle('right', 'bottom'), -.13, -.07, async () => {
    const squareCorner = await until(async () => {
      const current = await preview();
      return current.frame.width < square.frame.width - 3 && current;
    }, 'retain the chosen aspect ratio while dragging the crop corner');
    near(projectedAspect(squareCorner.frame), 1, .0001);
    assert.equal(squareCorner.option, '1:1');
  });
  const adjusted = await preview();
  await valueOf(picker, 'fill');
  const filled = await preview();
  assert.deepEqual(filled.frame, adjusted.frame);
  assert.equal(filled.option, 'fill');
  near(projectedAspect(filled.picture), nativeRatio, .0001);
  assert.ok(filled.picture.x <= filled.frame.x && filled.picture.y <= filled.frame.y);
  await valueOf(picker, 'fit');
  const fitted = await preview();
  assert.deepEqual(fitted.frame, adjusted.frame);
  assert.equal(fitted.option, 'fit');
  near(projectedAspect(fitted.picture), nativeRatio, .0001);
  assert.ok(fitted.picture.y > fitted.frame.y + 4 && fitted.picture.height < fitted.frame.height);
  await shot('pptx-075-native-fit-preview');
  const beforeFitState = await state();
  await complete();
  const fitShape = await until(async () => {
    const next = await readImage();
    return next.crop.top < -1 && next.crop.bottom < -1 && next;
  }, 'write the native signed crop needed for letterboxing');
  const fitBounds = expectedBounds(panned, fitted.frame);
  for (const property of Object.keys(fitBounds)) near(fitShape.bounds[property], fitBounds[property], 2);
  assert.equal((await state()).cursor, beforeFitState.cursor + 1);
  await settled();
  await history('撤销');
  await expectClip(panned, 'undo the aspect and fitted bitmap together');
  await history('重做');
  await expectClip(fitShape, 'redo the letterbox and exact native frame');
  await settled();

  await start();
  const beforeCancel = await state();
  await valueOf(picker, 'reset');
  const reset = await preview();
  assert.deepEqual(reset.frame, reset.picture);
  assert.equal(reset.option, 'reset');
  await cancel();
  await finished();
  assert.equal((await state()).revision, beforeCancel.revision);
  await expectClip(fitShape, 'cancel Reset and keep the original aspect, letterbox and selection');

  await start();
  await valueOf(picker, 'reset');
  await complete();
  const resetShape = await until(async () => {
    const next = await readImage();
    return Object.values(next.crop).every(value => value === 0) && next;
  }, 'commit resetting the crop percentages');
  assert.deepEqual(resetShape.bounds, fitShape.bounds);
  await settled();
  await history('撤销');
  await expectClip(fitShape, 'undo the crop reset');
  await history('重做');
  await expectClip(resetShape, 'redo the crop reset without moving the frame');
  await settled();
  await checkpoint(resetShape, 'reset');
  await start();
  await valueOf(picker, 'fit');
  await complete();
  await expectClip(fitShape, 'restore the fit to verify actual output and persistence');
  await settled();

  await play(fitShape, 'pptx-075-fit-real-slideshow');
  await saveDocument();
  const save = readFileSync(file);
  const before = unzipSync(originalFile), after = unzipSync(save);
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  const editedParts = Object.keys(after).filter(part => !Buffer.from(after[part]).equals(before[part]));
  assert.deepEqual(editedParts, ['ppt/slides/slide1.xml']);
  assert.match(Buffer.from(after[editedParts[0]]).toString(), /<a:srcRect[^>]*?t="-\d+"/u);
  await reopenSavedOffice(sample, page);
  await expectClip(fitShape, 'reopen the actual saved picture with the signed crop and native placement');
  await projectedCrop(page + ' ' + itemInAnyMode + ' [data-slide-picture-source] > img', fitShape);

  await edit();
  await wait(shape, 'open the saved image in edit mode for an off-slide crop check');
  await mouseClick(shape);
  const from = await mousePoint(shape);
  const nativeWidth = (await deck()).slideSize.width;
  const screenWidth = await evaluate(ui(page) + '.getBoundingClientRect().width');
  const outside = { x: from.x - fitShape.bounds.x / nativeWidth * screenWidth - 18, y: from.y };
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...outside, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...outside, button: 'left', clickCount: 1 });
  const offslide = await until(async () => {
    const image = await readImage();
    return image.bounds.x < 0 && image;
  }, 'move the picture across the real slide boundary');
  await settled();
  await start();
  const exposed = await until(() => evaluate(`(() => {
    const left = ${ui(page)}.getBoundingClientRect().left;
    for (const corner of ${ui(frame)}.querySelectorAll('button:not([data-x="center"], [data-y="center"])')) {
      const box = corner.getBoundingClientRect();
      const x = box.left + box.width / 2, y = box.top + box.height / 2;
      if (x < left && corner.contains(document.elementFromPoint(x, y))) return { x: corner.dataset.x, y: corner.dataset.y, distance: left - x };
    }
    return false;
  })()`), 'find a reachable crop handle in the visible workspace beyond the paper edge');
  const offslideFrame = await preview();
  await gesture(handle(exposed.x, exposed.y), exposed.x === 'left' ? .1 : -.1, 0, async () => {
    await until(async () => (await preview()).frame.width < offslideFrame.frame.width - 5,
      'drag the off-slide corner and update the live crop');
    await shot('pptx-072-off-slide-crop-handle');
  });
  await cancel();
  await finished();
  await expectClip(offslide, 'cancel the off-slide draft without moving the saved picture');
  await history('撤销');
  await expectClip(fitShape, 'return the crop fixture to the persisted fit');

  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-visual-crop-fitted-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-visual-crop-proof.json'), JSON.stringify({
      original: clip(original), trimmed: clip(trimmed), panned: clip(panned), persisted: clip(fitShape),
      first, edge, minimum, minimumLabel, corner, idleCropWrites, releasedCrop,
      moved, limited, bright, square, filled, fitted, reset, editedParts, exposed,
    }, null, 2) + '\n');
  }
  passed('PPTX-071', 'PPTX-072 theme, mask and off-slide target', 'PPTX-073 transformed edges, aspect and minimum',
    'PPTX-074', 'PPTX-075');
  passed('PPTX-UI-008 the transformed crop preview stays still and matches the released frame');
}

export async function checkPptxCropContrastDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, resize, savedChecklistSamples,
    shot, toggleMax, ui, until } = context;
  const samples = [];
  await resize(1500, 925);
  for (const [index, fixture] of pptxCropContrastFixtures.entries()) {
    const theme = index ? 'dark' : 'light';
    await switchDesktopTheme(context, index ? '深色' : '浅色', theme);
    await openOffice(fixture, page);
    const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument() });
    const image = content.presentation.slides[0].elements.find(shape => index ? shape.name === 'Working plate' : shape.type === 'image');
    if (!await evaluate('Boolean(' + ui(ribbon) + ')')) {
      await hit('enter picture editing', '.document-mode[aria-label="编辑"]');
    }
    const target = page + ' [data-slide-shape=' + JSON.stringify(image.id) + ']';
    await until(() => evaluate('Boolean(' + ui(target) + ')'), 'mount the native picture');
    await mouseClick(target);
    await hit('open the picture formatting tools', ribbon + ' [role=tab][aria-label="图片工具"]');
    const original = await status();
    await hit('show the crop box for this picture', ribbon + ' button[aria-label="在画布上裁剪"]:not(:disabled)');
    const edge = handle('left', 'center');
    await until(() => evaluate(ui(art + ' img') + '?.naturalWidth > 0'), 'decode the crop preview source');
    await mouseClick(edge);
    for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key: 'ArrowRight', code: 'ArrowRight', windowsVirtualKeyCode: 39, modifiers: 8 });
    }
    const captured = await until(() => evaluate(`(() => {
      const preview = ${ui(frame)};
      const img = ${ui(art + ' img')};
      const shade = img.nextElementSibling;
      if (parseFloat(preview.style.width) >= 99) return false;
      const canvas = document.createElement('canvas');
      canvas.width = canvas.height = 64;
      const bitmap = canvas.getContext('2d');
      bitmap.drawImage(img, 0, 0, 64, 64);
      const pixels = bitmap.getImageData(0, 0, 64, 64).data;
      let light = 0, dark = 0, total = 0;
      for (let i = 0; i < pixels.length; i += 4) {
        if (pixels[i + 3] < 200) continue;
        const luminance = .2126 * pixels[i] + .7152 * pixels[i + 1] + .0722 * pixels[i + 2];
        if (luminance > 190) light++;
        if (luminance < 80) dark++;
        total++;
      }
      return { light: light / total, dark: dark / total, shade: getComputedStyle(shade).backgroundColor,
        border: getComputedStyle(${ui(art)}).outlineStyle, handle: getComputedStyle(${ui(edge)}, '::before').backgroundColor };
    })()`), 'render the clipped light or dark picture with its contrasting contour');
    assert.ok(index ? captured.dark > .35 : captured.light > .9);
    assert.equal(captured.border, 'dashed');
    await shot('pptx-072-' + (index ? 'dark-artwork' : 'light-artwork'));
    samples.push({ fixture, theme, ...captured });
    await hit('cancel the contrast-only crop preview', tools + ' button[aria-label="取消裁剪"]');
    assert.equal((await status()).revision, original.revision);
    await toggleMax(false);
  }
  assert.notEqual(samples[0].shade, samples[1].shade);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-crop-contrast-proof.json'),
    JSON.stringify(samples, null, 2) + '\n');
  passed('PPTX-072 light and dark native picture sources');
}
