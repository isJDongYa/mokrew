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
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';

const name = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
const ribbon = '.document-ribbon:not([hidden])';
const pane = '.office-properties:not([hidden])';
const canvas = '.document-body .slide-surface[data-document-page="1"]';
const stage = '.office-slideshow[open] .office-slideshow-stage';
const form = '.form-popover form';
const motionPath = 'M 0 0 C 0.05 0 0.08 0.10 0.10 0.13 E';
const quick = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const quote = JSON.stringify;
const cmd = label => ribbon + ' button[aria-label=' + quote(label) + ']';
const showShape = id => stage + ' [data-presentation-shape=' + quote(id) + ']';
const editShape = id => canvas + ' [data-slide-shape=' + quote(id) + ']';

export const pptxAnimationEditFixtures = [name];
const bookmarkFixture = 'regressions/xsd-vendor-transitions/ms-pptx-media-animation-attributes.pptx';
export const pptxAnimationBookmarkFixtures = [bookmarkFixture];

export async function checkPptxAnimationBookmarkDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until, waitForForm } = context;
  const file = basename(bookmarkFixture);
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0];
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const previewMedia = editShape('90') + ' video[data-slide-preview-media]';
  const stop = pane + ' button[data-slide-preview-stop="animation"]';
  const all = pane + ' button[data-slide-animation-preview=""]';
  const poster = editShape('90') + ' .office-slide-play';
  const row = id => pane + ' [data-slide-animation=' + quote(id) + ']';
  const playing = (selector, key) => until(() => evaluate(`(() => {
    const media = ${ui(selector)};
    if (!media || media.paused || media.videoWidth === 0) return false;
    window.bookmarkPlayers[${quote(key)}] = media;
    return { width: media.videoWidth, paused: media.paused, currentTime: media.currentTime, tracks: media.textTracks.length };
  })()`), 'decode and play real media ' + key);
  const released = key => until(() => evaluate(`(() => {
    const player = window.bookmarkPlayers[${quote(key)}];
    return player?.paused && !player.hasAttribute('src') && !player.isConnected;
  })()`), 'release the decoder and source for ' + key);
  const cue = async (index, expected) => {
    const current = await until(() => evaluate(`window.bookmarkTrace[${index}]`), 'fire the bookmark at the source media clock');
    assert.equal(current.stage, expected.stage);
    assert.equal(current.delay, expected.delay);
    assert.equal(current.duration, expected.duration);
    assert.ok(current.time >= 0.418 && current.time <= 0.555, JSON.stringify(current));
    assert.ok(current.width > 0);
    return current;
  };
  const page = number => hit('open slide ' + number, '.office-nav [data-slide-number=' + quote(String(number)) + ']');

  await resize(1536, 944);
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'no-preference' }] });
  const original = unzipSync(readFileSync(join(project, file)));
  await openOffice(file, canvas);
  const before = await read();
  const [effect] = before.animations;
  assert.deepEqual(effect.mediaBookmarkTrigger, { mediaShapeId: '90', bookmarkName: 'At gate' });
  assert.deepEqual([effect.delayMs, effect.durationMs, effect.targetShapeId], [100, 800, '2']);
  await hit('edit the native media bookmark deck', '.document-mode[aria-label="编辑"]');
  await hit('open Animations', ribbon + ' [role=tab][aria-label="动画"]');
  await hit('open the animation pane', cmd('动画窗格'));
  const single = row(effect.id) + ' button[data-animation-control="preview"]';
  await hit('select the existing bookmark effect', row(effect.id) + ' button[data-animation-control="select"]');
  assert.match(await evaluate(ui(row(effect.id) + ' .office-slide-animation-start') + '.textContent'), /At gate/u);
  const initial = await state();
  const translation = selector => evaluate(`getComputedStyle(${ui(selector)}).translate`);
  const base = await translation(editShape('2'));
  await evaluate(`(() => {
    const animate = Element.prototype.animate;
    window.bookmarkTrace = [];
    window.bookmarkPlayers = {};
    Element.prototype.animate = function (frames, timing) {
      const result = animate.call(this, frames, timing);
      const owner = this.closest('.slide-surface');
      const show = this.dataset.presentationShape === '2';
      if (owner && (show || this.dataset.slideShape === '2') && timing.duration) {
        const video = owner.querySelector(show ? '[data-presentation-shape="90"] video' : 'video[data-slide-preview-media]');
        if (video) {
          const handles = owner.querySelector('.office-slide-resize-handle, .office-slide-motion-handle');
          window.bookmarkTrace.push({ stage: show, time: video.currentTime, width: video.videoWidth,
            delay: timing.delay, duration: timing.duration, handleVisibility: handles && getComputedStyle(handles).visibility });
        }
      }
      return result;
    };
  })()`);
  await mouseClick(single);
  const decoded = await playing(previewMedia, 'single');
  assert.equal(decoded.tracks, 1);
  const pausedAt = await evaluate(`(() => {
    const player=window.bookmarkPlayers.single;
    player.pause();
    return player.currentTime;
  })()`);
  assert.ok(pausedAt < .418);
  await evaluate('new Promise(resolve => setTimeout(resolve,520))');
  assert.equal(await evaluate('window.bookmarkTrace.length'),0);
  assert.equal(await evaluate('window.bookmarkPlayers.single.currentTime'),pausedAt);
  await evaluate('window.bookmarkPlayers.single.play().then(()=>true)');
  assert.equal(await evaluate(ui(single) + '?.getAttribute("aria-pressed")'), 'true');
  assert.equal(await evaluate(ui(stop) + '?.disabled'), false);
  const singleCue = await cue(0, { stage: false, delay: 100, duration: 800 });
  assert.equal(singleCue.handleVisibility, 'hidden');
  await until(async () => await translation(editShape('2')) !== base, 'move the object in the live preview');
  await shot('pptx-101-media-bookmark-canvas-preview');
  await released('single');
  assert.equal(await evaluate('window.bookmarkTrace.length'),1);
  assert.equal(await translation(editShape('2')), base);
  assert.equal(await evaluate(ui(stop) + '?.disabled'), true);
  assert.equal(await evaluate(`getComputedStyle(${ui(poster)}).visibility`), 'visible');

  await mouseClick(all);
  await playing(previewMedia, 'old-sequence');
  await mouseClick(all);
  await released('old-sequence');
  await playing(previewMedia, 'restarted');
  assert.equal(await evaluate(ui(all) + '?.getAttribute("aria-pressed")'), 'true');
  await hit('stop the restarted animation sequence', stop + ':not(:disabled)');
  await released('restarted');
  await mouseClick(all);
  await playing(previewMedia, 'page-change');
  await page(2);
  await released('page-change');
  await page(1);
  await until(() => evaluate('Boolean(' + ui(single + ':not(:disabled)') + ')'), 'restore the media bookmark row on page one');
  assert.equal((await state()).revision, initial.revision);

  await mouseClick(single);
  await playing(previewMedia, 'parameter-change');
  await evaluate('void (window.bookmarkPlayers["parameter-change"].playbackRate = 0.25)');
  await hit('edit the media bookmark animation parameters', row(effect.id) + ' button[aria-label="动画选项"]');
  await until(() => evaluate('Boolean(' + ui(form) + ')'), 'open the bookmark animation options');
  await evaluate(`(() => {
    const editor = ${ui(form)};
    const [delay, duration] = editor.querySelectorAll('input[type="number"]');
    delay.value = '175';
    duration.value = '950';
    editor.requestSubmit();
  })()`);
  await waitForForm();
  await released('parameter-change');
  const updated = await until(async () => {
    const [current] = (await read()).animations;
    return current?.delayMs === 175 && current.durationMs === 950 && current;
  }, 'write the changed bookmark timing');
  assert.deepEqual(updated.mediaBookmarkTrigger, effect.mediaBookmarkTrigger);
  assert.equal(updated.motionPath, effect.motionPath);
  await hit('undo bookmark timing', quick('撤销'));
  await until(async () => (await read()).animations[0].durationMs === 800, 'restore the original bookmark timing');
  await hit('redo bookmark timing', quick('重做'));
  await until(async () => (await read()).animations[0].durationMs === 950, 'restore the new bookmark timing');
  const { revision } = await state();
  await until(() => evaluate(ui(canvas) + '?.dataset.documentRevision === ' + quote(String(revision))),
    'paint the redone timing revision before playing the new preview');
  await until(() => evaluate('Boolean(' + ui(all + ':not(:disabled)') + ')'), 'return to the updated animation pane');
  const updatedIndex = await evaluate('window.bookmarkTrace.length');
  await mouseClick(all);
  await playing(previewMedia, 'updated');
  const updatedCue = await cue(updatedIndex, { stage: false, delay: 175, duration: 950 });
  await released('updated');
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project, file)));
  const changedParts = [...new Set([...Object.keys(original), ...Object.keys(saved)])].filter(part =>
    !Buffer.from(original[part] ?? []).equals(Buffer.from(saved[part] ?? [])));
  assert.deepEqual(changedParts, ['ppt/slides/slide1.xml']);
  assert.match(Buffer.from(saved['ppt/slides/slide1.xml']).toString(), /bmkName="At gate"/u);
  await reopenSavedOffice(file, canvas);
  const cold = await read();
  assert.deepEqual(cold.animations[0], updated);
  assert.deepEqual(cold.elements.find(shape => shape.id === '2').bounds, before.elements.find(shape => shape.id === '2').bounds);
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const stageTarget = showShape('2');
  await until(() => evaluate('Boolean(' + ui(stageTarget) + ')'), 'show the saved native slide');
  assert.equal(await evaluate(ui(stageTarget) + '.getAnimations().length'), 0);
  const stageIndex = await evaluate('window.bookmarkTrace.length');
  await mouseClick(showShape('90') + ' .office-slide-play');
  await playing(showShape('90') + ' video', 'stage');
  const stageCue = await cue(stageIndex, { stage: true, delay: 175, duration: 950 });
  await until(async () => await translation(stageTarget) !== 'none', 'show the saved bookmark motion path on stage');
  await shot('pptx-101-media-bookmark-native-show');
  const stagePlayer = showShape('90') + ' video';
  const currentPage = () => evaluate(ui(stage) + '?.dataset.slideId');
  const stageKey = async (key, code, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code, windowsVirtualKeyCode });
  };
  await evaluate(ui(stagePlayer) + '.focus()');
  const pageBeforeArrow = await currentPage();
  await stageKey('ArrowRight', 'ArrowRight', 39);
  assert.equal(await currentPage(), pageBeforeArrow);
  assert.equal(await evaluate('document.activeElement === ' + ui(stagePlayer)), true);
  const previousPause = await evaluate(ui(stagePlayer) + '.paused');
  await stageKey(' ', 'Space', 32);
  await until(() => evaluate(ui(stagePlayer) + '?.paused === ' + JSON.stringify(!previousPause)),
    'let the focused video handle Space without advancing the slideshow');
  assert.equal(await currentPage(), pageBeforeArrow);
  await stageKey('PageDown', 'PageDown', 34);
  const advancedPage = await until(async () => {
    const page = await currentPage();
    return page !== pageBeforeArrow && page;
  }, 'use the remote page key even while the media control is focused');
  await released('stage');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, 'pptx-101-media-bookmark-reopened.pptx'));
    const proof = { source: bookmarkFixture, bookmark: effect.mediaBookmarkTrigger, decoded, singleCue, updatedCue, stageCue,
      stageFocus: { pageBeforeArrow, advancedPage, spacePaused: !previousPause },
      changedParts, releasedPlayers: ['single', 'old-sequence', 'restarted', 'page-change', 'parameter-change', 'updated', 'stage'] };
    writeFileSync(join(savedChecklistSamples, 'pptx-101-media-bookmark-proof.json'), JSON.stringify(proof, null, 2) + '\n');
  }
  passed('PPTX-101 native media bookmark preview and actual slideshow with release, undo, redo and reopen');
}

export async function checkPptxAnimationEditDesktop(context) {
  const { hit, mouseClick, until, evaluate, ui, call, shot, openOffice, activeDocument, waitForForm,
    saveDocument, reopenSavedOffice, resize, project, host, toggleMax, passed, savedChecklistSamples } = context;
  const readSlide = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0];
  const read = async () => (await readSlide()).animations;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const waitForPaint = async () => {
    const { revision } = await status();
    await until(() => evaluate(ui(canvas) + '?.dataset.documentRevision === ' + quote(String(revision))),
      'paint the current native animation revision');
  };
  const animation = async (preset, shape) => (await read()).find(effect => effect.preset === preset && effect.targetShapeId === shape);
  const openEdit = async () => {
    await hit('open slide editing', '.document-mode[aria-label="编辑"]');
    await hit('open the Animations ribbon', ribbon + ' [role=tab][aria-label="动画"]');
  };
  const fill = async values => {
    await until(() => evaluate('Boolean(' + ui(form) + ')'), 'open the active animation form');
    await evaluate(`(() => {
      const form = ${ui(form)};
      // Bounce timing is verified separately. Address the original controls
      // by role so the path is still typed into its actual text field.
      const fields = [...form.querySelectorAll('input,select')].filter(control =>
        !['末尾弹跳（%）','弹跳预设（%）','Bounce end (%)','Bounce preset (%)'].includes(control.getAttribute('aria-label')));
      ${quote(values)}.forEach((value,index) => { fields[index].value = value });
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const add = async (shape, preset, trigger, delay, duration) => {
    await hit('select animated slide shape ' + shape, editShape(shape));
    await until(() => evaluate('Boolean(' + ui(cmd('添加动画') + ':not([disabled])') + ')'), 'enable Add animation for selected shape');
    await hit('open Add animation for ' + shape, cmd('添加动画'));
    await fill([preset, trigger, delay, duration]);
    return until(() => animation(preset, shape), 'create the native ' + preset + ' timing effect');
  };
  const row = id => pane + ' [data-slide-animation=' + quote(id) + ']';
  const focusAt = (id, control) => until(() => evaluate('Boolean(document.activeElement?.matches('
    + quote(row(id) + ' [data-animation-control=' + quote(control) + ']') + '))'), 'focus the ' + control + ' control for effect ' + id);
  const opts = id => row(id) + ' button[aria-label="动画选项"]';
  const openOptions = (label,id) => until(async () => {
    if (await evaluate('Boolean(' + ui(form) + ')')) return true;
    if (!(await evaluate('Boolean(' + ui(opts(id)) + ')'))) return false;
    await evaluate(ui(opts(id)) + '.scrollIntoView({block:"nearest", inline:"nearest"})');
    await hit(label,opts(id));
    return evaluate('Boolean(' + ui(form) + ')');
  },label + ' opens its form');
  const observe = (selector, property, value) => until(() => evaluate(`(() => {
    const node = ${ui(selector)};
    return node && getComputedStyle(node)[${quote(property)}] === ${quote(value)};
  })()`), selector + ' has the rendered ' + property + ' ' + value);
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const navigate = page => hit('select slide ' + page, '.office-nav [data-slide-number="' + page + '"]');
  const hasActiveRow = id => until(() => evaluate(ui(row(id)) + '?.classList.contains("slide-animation-current")'), 'activate effect ' + id);

  await resize(1536, 944);
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'no-preference' }] });
  await openOffice(name, canvas);
  await openEdit();
  const entry = await add('5', 'fade', 'onClick', '90', '1000');
  const emphasis = await add('4', 'change-fill-color', 'withPrevious', '0', '1000');
  const exit = await add('6', 'fade-out', 'afterPrevious', '400', '650');
  const motion = await add('5', 'motion-path', 'onClick', '0', '700');
  const paragraph = await add('7', 'appear', 'onClick', '0', '400');
  const scratch = await add('6', 'fade', 'onClick', '0', '500');
  await hit('show the right-hand Animation pane', cmd('动画窗格'));
  await openOptions('bind the temporary effect to a shape',scratch.id);
  await fill(['onClick', '6', '25', '500', '1', '0', '0']);
  await until(async () => (await animation('fade','6'))?.triggerShapeId === '6', 'create a native gate for the temporary effect');
  await hit('remove just the selected scratch effect', row(scratch.id) + ' button[aria-label="移除效果"]');
  await until(async () => (await read()).length === 5, 'remove the scratch effect natively');
  await until(() => evaluate('!' + ui(row(scratch.id))), 'remove the scratch effect row from the pane');
  await focusAt(paragraph.id, 'select');

  await openOptions('edit the fill effect options',emphasis.id);
  await fill(['withPrevious', '', '0', '1000', '1', '0', '0', '#215faa', 'whole']);
  await until(async () => (await animation('change-fill-color', '4'))?.color === '#215FAA', 'write the new native emphasis color');
  await openOptions('edit the exit timing options',exit.id);
  await fill(['afterPrevious', '', '350', '650', '2', '25', '30', 'whole']);
  await until(async () => (await animation('fade-out', '6'))?.repeatTimes === 2, 'write division of exit acceleration and repeats');
  await openOptions('edit the motion path and choose a shape trigger',motion.id);
  await fill(['onClick', '4', '60', '800', '1', '0', '0', motionPath, 'whole']);
  await until(async () => {
    const effect=await animation('motion-path','5');
    return effect?.triggerShapeId==='4' && effect.motionPath===motionPath;
  }, 'bind the cubic motion path to the chosen shape');
  await openOptions('choose paragraph build options',paragraph.id);
  await fill(['onClick', '', '0', '400', '1', '0', '0', 'p']);
  await until(async () => (await animation('appear', '7'))?.paragraphBuild === 'p', 'write the native paragraph build');
  const marker = editShape('5') + ' [data-slide-animation-marker=' + quote(entry.id) + ']';
  const pathMarker = editShape('5') + ' [data-slide-animation-marker=' + quote(motion.id) + ']';
  const readMarkers = () => evaluate(`(() => {
    const target = ${ui(editShape('5'))};
    const box = target.getBoundingClientRect();
    return [...target.querySelectorAll('[data-slide-animation-marker]')].map(marker => {
      const bounds = marker.getBoundingClientRect();
      const css = getComputedStyle(marker);
      return { id: marker.dataset.slideAnimationMarker, fill: css.backgroundColor, pressed: marker.getAttribute('aria-pressed'),
        shown: css.display !== 'none' && css.visibility === 'visible' && bounds.width > 0, outside: bounds.top > box.bottom,
        hit: marker.contains(document.elementFromPoint(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2)) };
    });
  })()`);
  await switchDesktopTheme(context, '深色', 'dark');
  await mouseClick(marker);
  await hasActiveRow(entry.id);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 12, y: 14 });
  assert.ok(await evaluate('Boolean(' + ui(editShape('5') + '.office-active-object') + ')'));
  const darkMarkers = await until(async () => {
    const markers = await readMarkers();
    return markers.length === 2 && markers.every(item => item.fill === 'rgb(247, 223, 191)') && markers;
  }, 'paint both animation markers in the dark theme');
  assert.deepEqual(darkMarkers.map(({ id, fill, pressed, shown, outside, hit }) => [id, fill, pressed, shown, outside, hit]),
    [[String(entry.id), 'rgb(247, 223, 191)', 'true', true, true, true],
      [String(motion.id), 'rgb(247, 223, 191)', 'false', true, true, true]]);
  await shot('pptx-ui-097-numbered-effects-dark');
  const markerRevision = (await status()).revision;
  await switchDesktopTheme(context, '浅色', 'light');
  await mouseClick(pathMarker);
  await hasActiveRow(motion.id);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 12, y: 14 });
  const lightMarkers = await until(async () => {
    const markers = await readMarkers();
    return markers.length === 2 && markers.every(item => item.fill === 'rgb(251, 230, 203)') && markers;
  }, 'paint both animation markers in the light theme');
  assert.deepEqual(lightMarkers.map(({ fill, pressed, shown, outside, hit }) => [fill, pressed, shown, outside, hit]),
    [['rgb(251, 230, 203)', 'false', true, true, true], ['rgb(251, 230, 203)', 'true', true, true, true]]);
  assert.equal((await status()).revision, markerRevision);
  await shot('pptx-ui-097-numbered-effects-light');
  await mouseClick(editShape('4'));
  await hasActiveRow(emphasis.id);
  const drag = async (selector, destination, whileHeld) => {
    await waitForPaint();
    const from = await until(() => evaluate(`(() => {
      const node = ${ui(selector)};
      if (!node?.getClientRects().length) return;
      node.scrollIntoView({block:"nearest", inline:"nearest"});
      const box = node.getBoundingClientRect();
      const x = box.x + box.width / 2, y = box.y + box.height / 2;
      return node.contains(document.elementFromPoint(x, y)) ? { x, y } : undefined;
    })()`), 'animation drag handle is visible and hit-testable');
    const to = await destination(from);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...from, buttons: 0 });
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
    for (const step of [.3, .65, 1]) {
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: from.x + step * (to.x - from.x),
        y: from.y + step * (to.y - from.y), buttons: 1 });
    }
    await whileHeld?.();
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
  };
  const beforeReorder = await status();
  await evaluate(ui(row(paragraph.id)) + '.scrollIntoView({ block:"nearest" })');
  await drag(row(motion.id) + ' .office-slide-animation-grip', () => evaluate(`(() => {
    const box = ${ui(row(paragraph.id))}.getBoundingClientRect();
    return { x: box.x + 15, y: box.top + box.height * .85 };
  })()`), async () => {
    await until(() => evaluate('Boolean(' + ui(row(paragraph.id) + '[data-animation-drop="after"]') + ')'),
      'paint the insertion line after the destination effect during the drag');
    assert.equal((await status()).revision, beforeReorder.revision);
    await shot('pptx-ui-098-animation-insertion-line');
  });
  await until(async () => (await read()).at(-1)?.id === motion.id, 'drag reorder writes the native effect list');
  await focusAt(motion.id, 'order');
  await hasActiveRow(motion.id);
  assert.equal((await status()).cursor, beforeReorder.cursor + 1);
  await hit('undo the effect order', quick('撤销'));
  await until(async () => (await read()).at(-1)?.id === paragraph.id, 'native undo returns the former effect order');
  await hit('redo the effect order', quick('重做'));
  await until(async () => (await read()).at(-1)?.id === motion.id, 'native redo returns the new effect order');
  await waitForPaint();
  await shot('checklist-pptx-58-animation-timeline');
  const priorBounds = (await readSlide()).elements.find(shape => shape.id === '5').bounds;
  const pathOverlay = canvas + ' .office-slide-motion-path';
  const pathEnd = pathOverlay + ' [data-slide-motion-handle="end"]';
  const geometry = () => evaluate(`(() => {
    const overlay = ${ui(pathOverlay)};
    const trace = overlay.querySelector('.office-slide-motion-trace');
    const ghost = overlay.querySelector('.office-slide-motion-ghost');
    const { x, y, width, height } = ${ui(editShape('5'))}.getBoundingClientRect();
    return { path: trace.getAttribute('d'), dashed: getComputedStyle(trace).strokeDasharray,
      ghost: ghost.style.cssText, shape: { x, y, width, height },
      handles: [...overlay.querySelectorAll('[data-slide-motion-handle]')].map(handle => handle.dataset.slideMotionHandle) };
  })()`);
  await mouseClick(pathMarker);
  await hasActiveRow(motion.id);
  await until(() => evaluate('Boolean(' + ui(pathEnd) + ')'), 'show the selected motion path and its editable endpoint');
  // Wait for the inspector and SVG ResizeObserver to settle before measuring
  // the endpoint. A selector alone can match the previous layout frame.
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  const originalPath = await geometry();
  assert.notEqual(originalPath.dashed, 'none');
  assert.deepEqual(originalPath.handles, ['start', 'control', 'control', 'end']);
  const pathRevision = (await status()).revision;
  let heldPath;
  const moveEndpoint = p => ({ x: p.x + 28, y: p.y - 14 });
  await drag(pathEnd, moveEndpoint, async () => {
    heldPath = await until(async () => {
      const measured = await geometry();
      return measured.path !== originalPath.path && measured.ghost !== originalPath.ghost && measured;
    }, 'paint the pending path and ghost while the pointer is held');
    assert.deepEqual(heldPath.shape, originalPath.shape);
    assert.equal((await status()).revision, pathRevision);
    await shot('pptx-ui-100-motion-path-endpoint-draft');
    await key('Escape', 27);
  });
  assert.deepEqual(await geometry(), originalPath);
  assert.equal((await status()).revision, pathRevision);
  await drag(pathEnd, moveEndpoint);
  const nativePath = async () => (await animation('motion-path', '5'))?.motionPath;
  const savedPath = await until(async () => { const path = await nativePath(); return path !== motionPath && path },
    'dragging the motion endpoint updates the native path');
  const pathTokens = savedPath.split(' ');
  const pathPrefix = value => value.split(' ').slice(0, 8).map(token => /^[MC]$/u.test(token) ? token : Number(token));
  assert.deepEqual(pathPrefix(savedPath), pathPrefix(motionPath));
  assert.ok(Number(pathTokens[8]) > .1 && Number(pathTokens[9]) < .13);
  assert.deepEqual((await readSlide()).elements.find(shape => shape.id === '5').bounds, priorBounds);
  await hit('undo the motion endpoint edit', quick('撤销'));
  await until(async () => await nativePath() === motionPath, 'native undo restores the initial path');
  await hit('redo the motion endpoint edit', quick('重做'));
  await until(async () => await nativePath() === savedPath, 'native redo restores the dragged endpoint');
  await waitForPaint();
  const timingFields = () => animation('fade', '5');
  const bar = id => row(id) + ' .office-slide-animation-bar';
  const drafts = () => evaluate(`({
    entry: ${ui(bar(entry.id))}.style.cssText, emphasis: ${ui(bar(emphasis.id))}.style.cssText,
    tooltip: ${ui('.office-slide-gesture-readout')}?.textContent,
    ruler: ${ui(pane + ' .office-slide-animation-ruler')}.textContent,
  })`);
  const beforeDrag = await drafts();
  const timingRevision = (await status()).revision;
  let heldTimeline;
  await drag(row(entry.id) + ' [data-animation-timing="move"]', p => ({ x: p.x + 93, y: p.y }), async () => {
    heldTimeline = await drafts();
    assert.notEqual(heldTimeline.entry, beforeDrag.entry);
    assert.notEqual(heldTimeline.emphasis, beforeDrag.emphasis);
    assert.notEqual(heldTimeline.ruler, beforeDrag.ruler);
    assert.match(heldTimeline.tooltip, / s · 1 s$/u);
    assert.equal((await status()).revision, timingRevision);
    await shot('pptx-ui-099-animation-timing-draft');
    await key('Escape', 27);
  });
  assert.deepEqual(await drafts(), beforeDrag);
  assert.equal((await status()).revision, timingRevision);
  await drag(row(entry.id) + ' [data-animation-timing="duration"]', p => ({ x: p.x + 28, y: p.y }));
  const stretched = await until(async () => { const value = await timingFields(); return value.durationMs > 1000 && value },
    'dragging the trailing handle changes native duration');
  assert.equal(stretched.delayMs, 90);
  await hit('undo the duration experiment', quick('撤销'));
  await until(async () => (await timingFields())?.durationMs === 1000, 'undo returns native duration to its authored value');
  await waitForPaint();
  await drag(row(entry.id) + ' [data-animation-timing="delay"]', p => ({ x: p.x + 20, y: p.y }));
  const trimmed = await until(async () => { const value = await timingFields(); return value.delayMs > 90 && value },
    'dragging the leading edge changes native delay');
  assert.equal(trimmed.delayMs + trimmed.durationMs, 1090);
  await hit('undo the start trim', quick('撤销'));
  await until(async () => (await timingFields())?.delayMs === 90, 'undo returns the native delay to its authored value');
  await waitForPaint();
  await drag(row(entry.id) + ' [data-animation-timing="move"]', p => ({ x: p.x + 31, y: p.y }));
  const moved = await until(async () => { const value = await timingFields(); return value.delayMs > 90 && value },
    'dragging the body offsets the native effect');
  assert.equal(moved.durationMs, 1000);
  await hit('undo the body move', quick('撤销'));
  await until(async () => (await timingFields())?.delayMs === 90, 'undo returns the former timing');
  await hit('redo the body move', quick('重做'));
  await until(async () => (await timingFields())?.delayMs === moved.delayMs, 'redo returns the moved timing');
  assert.deepEqual((await readSlide()).elements.find(shape => shape.id === '5').bounds, priorBounds);
  await waitForPaint();
  const previewButton = row(entry.id) + ' button[aria-label="预览动画"]';
  const previewRoot = canvas + '[data-slide-editor-preview="animation"]';
  const playPage = pane + ' button[aria-label="预览本页动画"]';
  const stopPreview = pane + ' button[aria-label="停止动画预览"]';
  const holdPreview = selector => until(() => evaluate(`(() => {
    const opener = ${ui(selector)};
    if (!opener || opener.disabled || !${ui(canvas)}?.dataset.documentRevision) return;
    opener.click();
    const surface = ${ui(previewRoot)};
    if (!surface) return;
    const animations = surface.getAnimations({subtree:true});
    if (!animations.length) return;
    const old = window.pptxPreviewAnimations ?? [];
    window.pptxPreviewSurface = surface;
    window.pptxPreviewAnimations = animations;
    animations.forEach(animation => animation.pause());
    const marker = ${ui(marker)};
    const handle = ${ui(editShape('5') + ' .office-slide-resize-handle')};
    const visibility = node => node ? getComputedStyle(node).visibility : 'absent';
    return {
      active: ${ui(selector)}.getAttribute('aria-pressed') === 'true' && !${ui(stopPreview)}.disabled,
      oldReleased: old.every(animation => animation.playState === 'idle'),
      badge: visibility(marker), badges: visibility(marker?.parentElement), handle: visibility(handle),
      effects: animations.map(({ effect }) => ({ duration: effect.getTiming().duration, delay: effect.getTiming().delay,
        targetMatches: effect.target === ${ui(editShape('5'))}, opacity: effect.getKeyframes().map(frame => frame.opacity) })),
    };
  })()`), 'start and hold the actual editor preview');
  const previewStopped = () => until(() => evaluate(`!document.querySelector('.slide-surface[data-slide-editor-preview]')
    && window.pptxPreviewSurface.getAnimations({subtree:true}).length === 0
    && window.pptxPreviewAnimations.every(animation => animation.playState === 'idle')`),
    'cancel every animation in the interrupted editor preview');
  const preview = await holdPreview(previewButton);
  assert.equal(preview.active, true);
  assert.deepEqual([preview.badge, preview.badges, preview.handle], ['hidden', 'hidden', 'hidden']);
  assert.deepEqual(preview.effects, [{ duration: 1000, delay: 0, targetMatches: true, opacity: ['0', '1'] }]);
  await shot('checklist-pptx-58-animation-pane-preview');
  const restarted = await holdPreview(previewButton);
  assert.equal(restarted.oldReleased, true);
  assert.deepEqual(restarted.effects, preview.effects);
  await hit('stop the current effect preview', stopPreview + ':not(:disabled)');
  await previewStopped();
  await observe(marker, 'visibility', 'visible');

  const sequence = await holdPreview(playPage);
  assert.equal(sequence.active, true);
  const sequenceSize = sequence.effects.length;
  assert.equal(sequenceSize, 6);
  const starts = sequence.effects.map(effect => effect.delay).sort((a,b) => a-b);
  assert.deepEqual(starts, [moved.delayMs, moved.delayMs, moved.delayMs + 1350, moved.delayMs + 2650,
    moved.delayMs + 3050, moved.delayMs + 3510]);
  await navigate(2);
  await previewStopped();
  await until(() => evaluate('Boolean(' + ui('.slide-surface[data-document-page="2"][data-slide-animation-current]') + ')'),
    'enter the next editor slide with no stale preview');
  await navigate(1);
  assert.equal((await holdPreview(playPage)).active, true);
  await hit('close the animation pane during preview', cmd('动画窗格'));
  await previewStopped();
  await until(() => evaluate(`!(${ui(marker)})?.getClientRects().length`), 'hide the edit numbers outside the animation pane');
  await hit('reopen the animation pane', cmd('动画窗格'));
  assert.equal((await holdPreview(playPage)).active, true);
  await openOptions('edit parameters while the preview is running', exit.id);
  await fill(['afterPrevious', '', '350', '650', '2', '25', '35', 'whole']);
  await until(async () => (await animation('fade-out', '6'))?.decelerate === 35, 'apply the new native parameter');
  await previewStopped();
  await openOptions('restore the original exit parameters', exit.id);
  await fill(['afterPrevious', '', '350', '650', '2', '25', '30', 'whole']);
  await until(async () => (await animation('fade-out', '6'))?.decelerate === 30, 'restore the original exit parameters');
  const rowPreview = row(motion.id) + ' button[aria-label="预览动画"]';
  assert.equal((await holdPreview(rowPreview)).effects.length, 1);
  await observe(pathEnd, 'visibility', 'hidden');
  const motionPreview = await evaluate(`(() => {
    const animation = window.pptxPreviewAnimations[0];
    animation.currentTime = 700;
    const box = ${ui(editShape('5'))}.getBoundingClientRect();
    return { x: box.x, y: box.y };
  })()`);
  assert.ok(motionPreview.x > originalPath.shape.x + 20);
  await evaluate('window.pptxPreviewAnimations[0].finish()');
  await previewStopped();
  assert.deepEqual((await geometry()).shape, originalPath.shape);
  await observe(pathEnd, 'visibility', 'visible');

  await saveDocument();
  const pkg = unzipSync(readFileSync(join(project, name)));
  const timing = Buffer.from(pkg['ppt/slides/slide1.xml']).toString();
  assert.match(timing, /<p:bldP spid="7" grpId="[0-9]+" build="p"\/>/u);
  assert.ok(timing.includes(`path="${savedPath}"`));
  const interactive = [...timing.matchAll(/<p:seq concurrent="1" nextAc="seek"><p:cTn id="\d+" nodeType="interactiveSeq" restart="whenNotActive" fill="hold" evtFilter="cancelBubble">/gu)];
  assert.equal(interactive.length,1,'deleted trigger no longer leaves an empty interactive sequence');
  assert.match(timing,/<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"\/>/u);
  assert.match(timing,new RegExp('<p:cTn id="' + motion.id + '"[^>]* presetClass="path"[^>]*><p:stCondLst><p:cond delay="60"\\s*/>','u'));

  assert.match(timing, /repeatCount="2000" accel="25000" decel="30000"/u);
  await reopenSavedOffice(name, canvas);
  await openEdit();
  assert.deepEqual((await read()).map(effect => effect.id), [entry.id, emphasis.id, exit.id, paragraph.id, motion.id]);
  assert.equal((await timingFields()).delayMs, moved.delayMs);
  assert.equal(await nativePath(), savedPath);
  assert.deepEqual((await readSlide()).elements.find(shape => shape.id === '5').bounds, priorBounds);
  await hit('open the Slide show ribbon', ribbon + ' [role=tab][aria-label="放映"]');
  await mouseClick(cmd('从当前页放映'));
  const trigger = showShape('4');
  const vector = trigger + ' > svg.office-slide-geometry > path';
  const entering = showShape('5');
  const exiting = showShape('6');
  const lines = showShape('7') + ' .slide-text-paragraph';
  await observe(entering, 'opacity', '0');
  assert.equal(await evaluate('Boolean(' + ui(stage + ' [data-slide-animation-marker]') + ')'), false);
  const before = await evaluate(ui(entering) + '.getBoundingClientRect().x');
  const nativeFill = await evaluate('Boolean(' + ui(vector) + ')');
  const targetFill = nativeFill ? vector : trigger;
  await mouseClick('.office-slideshow[open] button[aria-label="下一页"]');
  const actualTiming = await until(() => evaluate(`(() => {
    const read = node => node?.getAnimations().map(animation => animation.effect.getTiming());
    const fade = read(${ui(entering)});
    const color = read(${ui(targetFill)});
    const exit = read(${ui(exiting)});
    return fade?.length && { fade, color, exit };
  })()`), 'observe the real animations triggered by the first slideshow click');
  assert.equal(actualTiming.color?.[0]?.delay, actualTiming.fade[0].delay, JSON.stringify(actualTiming));
  assert.equal(actualTiming.exit?.[0]?.delay, moved.delayMs + 1350, JSON.stringify(actualTiming));
  assert.equal(actualTiming.exit?.[0]?.iterations, 2, JSON.stringify(actualTiming));
  await observe(targetFill, nativeFill ? 'fill' : 'backgroundColor', 'rgb(33, 95, 170)');
  await observe(exiting, 'opacity', '0');
  await observe(lines + ':nth-child(1)', 'opacity', '0');
  await observe(lines + ':nth-child(2)', 'opacity', '0');
  await mouseClick('.office-slideshow[open] button[aria-label="下一页"]');
  await observe(lines + ':nth-child(1)', 'opacity', '1');
  await observe(lines + ':nth-child(2)', 'opacity', '0');
  await mouseClick('.office-slideshow[open] button[aria-label="下一页"]');
  await observe(lines + ':nth-child(2)', 'opacity', '1');
  await mouseClick(trigger);
  await until(() => evaluate(ui(entering) + '?.getBoundingClientRect().x > ' + (before + 20)), 'the object actually moves only on its trigger');
  await shot('checklist-pptx-58-trigger-and-paragraph-build');
  await evaluate(`(() => {
    window.pptxOutgoingAnimations = ${ui(stage)}.getAnimations({subtree:true});
    window.pptxOutgoingAnimations.forEach(animation => animation.pause());
  })()`);
  // Capturing the triggered state can outlast the slideshow toolbar timeout.
  // Move the real pointer to the controls before resolving their hit target.
  const showNext = '.office-slideshow[open] button[aria-label="下一页"]';
  const navPoint = await evaluate(`(() => {
    const box = ${ui(showNext)}.getBoundingClientRect();
    return { x:box.left+box.width/2, y:box.top+box.height/2 };
  })()`);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...navPoint});
  await until(() => evaluate(`${ui(showNext)}.contains(document.elementFromPoint(${navPoint.x},${navPoint.y}))`),
    'reveal the navigation controls after triggering the slide object');
  await mouseClick(showNext);
  await until(() => evaluate('window.pptxOutgoingAnimations.length > 0 && window.pptxOutgoingAnimations.every(animation => animation.playState === "idle")'),
    'jumping to the second shown slide releases the previous animations');
  await hit('close the slide show', '.office-slideshow[open] button[aria-label="关闭"]');

  await navigate(1);
  await hit('return to the Animations ribbon', ribbon + ' [role=tab][aria-label="动画"]');
  if (!await evaluate('Boolean(' + ui(row(motion.id)) + ')')) await hit('resume the Animation pane', cmd('动画窗格'));
  await openOptions('replace the motion trigger with the paragraph object', motion.id);
  await fill(['onClick', '7', '60', '800', '1', '0', '0', savedPath, 'whole']);
  await until(async () => (await animation('motion-path', '5'))?.triggerShapeId === '7', 'rebind the existing effect to the new trigger');
  const rebound = await status();
  assert.match(await evaluate(ui(row(motion.id) + ' .office-slide-animation-start') + '.textContent'), /^单击对象 · /u);
  const deleteTrigger = async () => {
    await hit('select the trigger object through its own animation row', row(paragraph.id) + ' [data-animation-control="select"]');
    await until(() => evaluate('Boolean(' + ui(editShape('7') + '.office-active-object') + ')'), 'select the trigger object in the canvas');
    await evaluate(ui(editShape('7')) + '.focus({preventScroll:true})');
    await key('Delete', 46);
  };
  await deleteTrigger();
  await until(async () => !(await readSlide()).elements.some(shape => shape.id === '7'), 'delete the selected native trigger object');
  await until(async () => !(await animation('motion-path', '5')), 'remove the dependency when deleting its trigger object');
  await until(() => evaluate(ui('#notice') + '?.textContent.includes("已移除以所删对象为触发条件的 1 个动画")'),
    'explain the effect of deleting a trigger');
  assert.equal((await status()).cursor, rebound.cursor + 1);
  await shot('pptx-ui-116-trigger-deletion-notice');
  await hit('undo deletion of the trigger object', quick('撤销'));
  await until(async () => (await animation('motion-path', '5'))?.triggerShapeId === '7', 'undo restores the trigger relation');
  await hit('redo the trigger object deletion', quick('重做'));
  await until(async () => !(await animation('motion-path', '5')), 'redo removes the trigger and the animation together');
  await hit('restore the valid re-bound trigger for saving', quick('撤销'));
  await until(async () => (await animation('motion-path', '5'))?.triggerShapeId === '7', 'restore the trigger before saving');
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  assert.equal((await animation('motion-path', '5')).triggerShapeId, '7');
  assert.equal(await nativePath(), savedPath);
  await openEdit();
  await hit('show the saved replacement trigger', ribbon + ' [role=tab][aria-label="放映"]');
  await mouseClick(cmd('从当前页放映'));
  await observe(entering, 'opacity', '0');
  const position = await evaluate(ui(entering) + '.getBoundingClientRect().x');
  await mouseClick(trigger);
  assert.equal(await evaluate(ui(entering) + '.getBoundingClientRect().x'), position);
  await mouseClick(showShape('7'));
  await until(() => evaluate(ui(entering) + '?.getBoundingClientRect().x > ' + (position + 20)),
    'cold playback moves the object only on the newly persisted trigger');
  await shot('pptx-ui-116-rebound-trigger-in-show');
  await hit('close the show with the replacement trigger', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-58-animation-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'animation-ui-evidence.json'), JSON.stringify({
      darkMarkers, lightMarkers, timing: { beforeDrag, heldTimeline, stretched, trimmed, moved, priorBounds },
      motionPath: { originalPath, heldPath, savedPath, motionPreview },
      preview: { sequenceSize, starts }, firstShow: actualTiming, newTriggerShapeId: '7',
    }, null, 2) + '\n');
  }
  await toggleMax(false);
  passed('PPTX-E037', 'PPTX-E278–E292', 'PPTX-R053', 'PPTX-R055', 'PPTX-R056', 'PPTX-R057', 'PPTX-R415', 'PPTX-V135', 'PPTX-V518');
}

export async function checkPptxBounce(context){
  const {activeDocument,call,evaluate,hit,host,mouseClick,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,
    savedChecklistSamples,shot,toggleMax,ui,until,valueOf,waitForForm}=context;
  const {pptxGuideDesktopDriver}=await import('./check-pptx-slide-guides-desktop.mjs');
  const g=pptxGuideDesktopDriver(context);
  const file=basename(bookmarkFixture),path=join(project,file);
  const row=pane+' [data-slide-animation="4"]';
  const single=row+' button[data-animation-control="preview"]';
  const read=async()=>{
    const data=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'timing',page:1,detail:true}});
    const effect=data.content.pptx.animations.items.find(item=>item.id==='4');
    return [effect.bounceEnd,effect.presetBounceEnd];
  };
  const select=async()=>{
    await g.edit();
    await g.tab('动画');
    if(!await evaluate('Boolean('+ui(row)+')'))await g.tool('动画窗格');
    await hit('select the recorded motion',row+' button[data-animation-control="select"]');
  };
  const preview=async()=>{
    await mouseClick(single);
    const sample=await until(()=>evaluate(`(() => {
      const node=${ui(editShape('2'))};
      const media=${ui(editShape('90')+' video[data-slide-preview-media]')};
      const active=node?.getAnimations().find(a=>a.effect.getTiming().duration===800);
      if(!active || !media?.videoWidth)return;
      const timing=active.effect.getTiming();
      active.pause();
      const points=[0,.1,.2,.3,.4,.5,.6,.7,.8,.85,.9,.93,.95,.97,.99,.99999].map(t=>{
        active.currentTime=Number(timing.delay)+Number(timing.duration)*t;
        return [t,active.effect.getComputedTiming().progress,getComputedStyle(node).translate];
      });
      active.play();
      return {width:media.videoWidth,at:media.currentTime,easing:timing.easing,points};
    })()`),'native motion effect linked to a decoded video');
    await until(()=>evaluate(ui(single)+'?.getAttribute("aria-pressed")!=="true"'),'animation preview ends');
    return sample;
  };
  const adjust=async(actual,preset)=>{
    const prior=await read();
    await hit('edit bounce options',row+' button[aria-label="动画选项"]');
    const track=form+' input[aria-label="末尾弹跳（%）"]';
    const hint=form+' input[aria-label="弹跳预设（%）"]';
    await g.wait(track,'behavior percentage editor');
    assert.equal(await evaluate(ui(track)+'.value'),String(prior[0]));
    assert.equal(await evaluate(ui(hint)+'.value'),String(prior[1]));
    await valueOf(track,String(actual));await valueOf(hint,String(preset));
    await hit('write bounce options',form+' button[type=submit]');
    await waitForForm();
    for(const [action,expected] of [['apply',[actual,preset]],['撤销',prior],['重做',[actual,preset]]]){
      if(action!=='apply')await g.history(action);
      await until(async()=>String(await read())===String(expected),action+' bounce values');
      await g.painted();
    }
    await saveDocument();
    await reopenSavedOffice(file,canvas);
    await select();
    assert.deepEqual(await read(),[actual,preset]);
    copyFileSync(path,join(savedChecklistSamples,'bounce-'+actual+'-'+preset+'.pptx'));
  };
  await resize(1680,1020);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(file,canvas);
  await select();
  assert.deepEqual(await read(),[15,25]);
  const initial=await preview();
  assert.ok(initial.points.some(([,progress])=>progress>1));
  await adjust(15,100);
  const presetOnly=await preview();
  assert.equal(presetOnly.easing,initial.easing);
  await adjust(0,100);
  const none=await preview();
  assert.ok(none.points.every(([,progress])=>progress<=1));
  await adjust(100,0);
  const full=await preview();
  assert.ok(full.points.some(([t,progress])=>t<.6&&progress>1));
  await shot('pptx-bounce-independent-preset');
  writeFileSync(join(savedChecklistSamples,'bounce-desktop.json'),JSON.stringify({initial,presetOnly,none,full},null,2)+'\n');
  await toggleMax(false);
  passed('PPTX-bounce-options-preview-undo-redo-cold-reopen');
}
