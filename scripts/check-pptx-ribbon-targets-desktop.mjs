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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas } from '@napi-rs/canvas';
import { selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

export const ribbonObjects = ['pptx-07-tables-and-charts.pptx'];
export const ribbonMedia = ['pptx-55-audio-video-captions.pptx'];
export const ribbonPictures = ['pptx-23-picture-editing-and-shared-assets.pptx'];
const ribbon = '.document-ribbon:not([hidden]) ';
const surface = n => '.document-body .slide-surface[data-document-page="' + n + '"]:not([hidden])';
const shape = (id, n = 1) => surface(n) + ' [data-slide-shape="' + id + '"]';
const input = name => ribbon + 'input[aria-label="' + name + '"]';
const tabId = id => ribbon + '[data-office-tab="' + id + '"]';
const action = name => ribbon + 'button[aria-label="' + name + '"]';
const stage = '.office-slideshow[open] .office-slideshow-stage';
const close = '.office-slideshow[open] button[aria-label="关闭"]';
const form = '.form-popover form';

async function driver(context, name) {
  const { evaluate, hit, resize, ui, until, valueOf } = context;
  const g = pptxGuideDesktopDriver(context);
  const prop = (selector, key) => evaluate(ui(selector) + '?.' + key);
  const check = (selector, key, value) => until(async () => await prop(selector, key) === value,
    selector + ' ' + key + ' equals ' + value);
  const selected = id => g.wait(tabId(id) + '[aria-selected=true]', 'show active ' + id + ' tools');
  const page = async n => {
    await hit('select slide ' + n, '.office-nav [data-slide-number="' + n + '"]');
    await g.wait(surface(n), 'render slide ' + n);
    await g.nextFrame();
  };
  const change = async (fn, expected) => {
    const before = await g.status();
    await fn();
    await until(async () => (await g.status()).revision !== before.revision, expected);
    await g.nextFrame();
  };
  const set = (target, value) => change(() => valueOf(target, value), 'commit ' + target);
  const undo = () => change(() => g.history('撤销'), 'undo');
  const redo = () => change(() => g.history('重做'), 'redo');
  await resize(1552, 990);
  await g.open(name);
  await g.tab('开始');
  await g.nextFrame();
  const existing = selector => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)');
  return { ...g, existing, prop, check, selected, page, change, undo, redo, set };
}

export async function checkRibbonObjects(context) {
  const { evaluate, hit, mouseClick, passed, saveDocument, reopenSavedOffice, shot, ui, until, valueOf, waitForForm } = context;
  const g = await driver(context, ribbonObjects[0]);
  const initial = await g.status();
  await hit('select title', shape(2));
  await g.selected('home');
  await g.tab('绘图工具');
  await g.check(input('宽度 (厘米)'), 'disabled', false);
  await g.check(input('宽度 (厘米)'), 'value', '30.29');
  await g.check(input('高度 (厘米)'), 'value', '1.85');
  await g.wait(action('上移一层'), 'keep the drawing order in the visible ribbon');
  await g.check(action('编辑顶点'), 'disabled', true);
  await g.check(action('合并形状'), 'disabled', true);
  await g.tab('文本工具');
  await g.wait(ribbon + '.office-font-family', 'use font controls without changing selection');
  await g.tab('开始');
  const cell = surface(1) + ' td[data-slide-cell="5:cell:1:0"]';
  await mouseClick(cell);
  await g.selected('home');
  assert.equal(await g.prop(tabId('text'), 'isConnected'), undefined);
  await g.tab('表格样式');
  await g.tab('表格工具');
  await g.check(input('行高 (厘米)'), 'value', '1.47');
  await g.check(input('列宽 (厘米)'), 'value', '7.34');
  await g.check(action('合并所选单元格'), 'disabled', true);
  const row = async () => (await g.drawing('5')).rows[1].cells;
  await g.tool('拆分单元格');
  await g.wait(form, 'split ordinary cell form');
  assert.deepEqual(await evaluate('Array.from(' + ui(form) + '.querySelectorAll("input"), f => f.value)'), ['1', '2']);
  await g.cancel();
  assert.equal((await row()).length, 4);
  assert.equal((await g.status()).revision, initial.revision);
  await g.tool('拆分单元格');
  await g.change(() => evaluate(ui(form) + '.requestSubmit()'), 'split into two editable cells');
  await waitForForm();
  const checkSplit = async () => {
    const cells = await row();
    assert.deepEqual(cells.map(c => c.text ?? ''), ['North Pier', '', '42', '2', 'Verified']);
    assert.equal(cells.some(c => c.horizontalMerge || c.verticalMerge), false);
    assert.equal((await g.drawing('5')).rows[2].cells[0].columnSpan, 2);
  };
  await checkSplit();
  await g.check(action('合并所选单元格'), 'disabled', false);
  await g.change(() => hit('merge the two new cells', action('合并所选单元格')), 'merge just the new cells');
  assert.equal((await row())[0].columnSpan, 2);
  await g.undo();
  await checkSplit();
  await g.undo();
  await g.check(input('列宽 (厘米)'), 'value', '7.34');
  await g.redo();
  await checkSplit();
  await g.page(2);
  await g.tab('开始');
  await mouseClick(action('从当前页放映'));
  await g.check(stage, 'dataset.slideId', '257');
  await hit('exit show', close);
  await g.wait('.office-nav [data-slide-number="2"][aria-current=page]', 'stay on chart slide');
  await g.tool('放映起点');
  await hit('start from beginning', '[role=menuitem][aria-label="从头放映"]');
  await g.check(stage, 'dataset.slideId', '256');
  await hit('exit show', close);
  await g.page(2);
  const chart = shape(5, 2) + ' > canvas.office-chart';
  const choose = ribbon + '.office-chart-current';
  const bar = async index => {
    const box = await g.box(chart);
    const pt = { x: box.x + (71 + 542 / 3 * (index + .5) + 34) * box.width / 640, y: box.y + 165 * box.height / 320 };
    await g.mouse('mousePressed', pt);
    await g.mouse('mouseReleased', pt);
    await g.nextFrame();
  };
  const caption = () => g.prop(choose, 'selectedOptions[0].text');
  await bar(0);
  await g.selected('chart');
  assert.equal(await caption(), '图表区');
  await bar(0);
  assert.equal(await caption(), '系列“Prior period”');
  await bar(0);
  assert.equal(await caption(), '系列“Prior period” 点 1');
  await bar(1);
  assert.equal(await caption(), '系列“Prior period” 点 2');
  await shot('ribbon-prior-period-point-2');
  await valueOf(choose, 'area:::');
  assert.equal(await caption(), '图表区');
  await g.tab('开始');
  await bar(0);
  await g.selected('home');
  await hit('return to title', shape(2, 2));
  await until(() => evaluate('!' + ui(tabId('chart'))), 'clear chart controls');
  await g.tab('视图');
  const revision = (await g.status()).revision;
  for (let i = 0; i < 2; i++) {
    await g.tool('幻灯片母版');
    await g.selected('slide-master');
    await g.tab('开始');
    assert.equal(await g.prop(action('删除幻灯片'), 'isConnected'), undefined);
    await g.tab('动画');
    await g.check(action('添加动画'), 'disabled', true);
    await g.tab('幻灯片母版');
    await g.tool('关闭母版视图');
    await g.selected('view');
    await g.wait(surface(2), 'restore the previous slide');
  }
  assert.equal((await g.status()).revision, revision);
  await saveDocument();
  await reopenSavedOffice(ribbonObjects[0], '.slide-surface');
  await checkSplit();
  passed('HM-03', 'TX-01', 'VW-01', 'VW-02', 'CH-01', 'CH-02', 'TB-01', 'TB-02');
}

export async function checkRibbonTiming(context) {
  const { call, evaluate, hit, passed, saveDocument, reopenSavedOffice, shot, ui, until } = context;
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'no-preference' }] });
  const g = await driver(context, ribbonObjects[0]);
  await g.tab('设计');
  const gallery = ribbon + '.office-slide-theme';
  const paths = await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(gallery) + '), n => n.dataset.themePart)');
  assert.equal(new Set(paths).size, 3);
  const current = gallery + '[aria-pressed=true]';
  const before = await g.prop(current, 'dataset.themePart');
  const next = paths.find(item => item !== before);
  await g.change(() => hit('apply another embedded theme', gallery + '[data-theme-part="' + next + '"]'), 'apply whole presentation theme');
  await g.check(current, 'dataset.themePart', next);
  assert.ok((await g.deck()).masters.every(m => m.theme.partPath === next));
  await g.undo();
  await g.check(current, 'dataset.themePart', before);
  passed('DS-01');
  await g.tab('切换');
  await g.check(input('切换时长 (秒)'), 'value', '1.50');
  await g.check(action('预览切换'), 'disabled', true);
  await g.check(ribbon + '[data-transition-preset="none"]', 'ariaPressed', 'true');
  await g.tab('动画');
  const fly = ribbon + '[data-animation-preset="fly-in"]';
  const none = ribbon + '[data-animation-preset="none"]';
  const duration = input('持续 (秒)'), delay = input('延迟 (秒)');
  await g.check(fly, 'disabled', true);
  await hit('select title', shape(2));
  await g.check(none, 'ariaPressed', 'true');
  await g.check(duration, 'disabled', true);
  await g.check(action('预览动画'), 'disabled', true);
  await g.change(() => hit('apply fly-in', fly), 'insert a vertical entrance');
  await g.check(fly, 'ariaPressed', 'true');
  const frames = selector => evaluate(ui(selector) + '?.getAnimations().flatMap(a => a.effect.getKeyframes()).map(f => f.translate)');
  await until(async () => (await frames(shape(2)))?.some(t => t?.includes('px')), 'preview actual motion');
  await g.tool('停止动画预览');
  await g.set(duration, '0.75');
  await g.set(delay, '0.20');
  const check = async () => {
    const effects = (await g.deck()).slides[0].animations;
    assert.deepEqual(effects.map(e => [e.preset, e.targetShapeId, e.durationMs, e.delayMs]), [['fly-in', '2', 750, 200]]);
  };
  await check();
  await g.tool('动画窗格');
  await g.wait('[data-slide-animation] button[aria-label="动画选项"]', 'show animation details');
  await hit('view timing in the animation pane', '[data-slide-animation] button[aria-label="动画选项"]');
  await g.check(form + ' input[aria-label="持续（毫秒）"]', 'value', '750');
  await g.check(form + ' input[aria-label="延迟（毫秒）"]', 'value', '200');
  await g.cancel();
  await g.undo(); await g.undo(); await g.undo();
  await g.check(duration, 'value', '');
  await g.check(delay, 'disabled', true);
  await g.redo(); await g.redo(); await g.redo();
  await g.check(delay, 'value', '0.20');
  await g.check(duration, 'value', '0.75');
  await g.tool('预览动画');
  await check();
  await g.page(2);
  await g.page(1);
  await hit('reselect title', shape(2));
  await g.check(fly, 'ariaPressed', 'true');
  await hit('select subtitle', shape(3));
  await g.check(none, 'ariaPressed', 'true');
  await g.check(action('删除动画'), 'disabled', true);
  await hit('return to title', shape(2));
  await shot('ribbon-fly-in-timing');
  await g.tab('开始');
  await g.tool('从当前页放映');
  await g.check(stage, 'dataset.slideId', '256');
  const shown = stage + ' [data-presentation-shape="2"]';
  await g.wait(shown, 'place the title on the presentation stage');
  await evaluate(ui(stage) + '.click()');
  await until(async () => (await frames(shown))?.some(t => t?.includes('px')), 'fly in on the real slideshow stage');
  await hit('close the slideshow', close);
  await saveDocument();
  await reopenSavedOffice(ribbonObjects[0], '.slide-surface');
  await check();
  passed('TR-02', 'AN-01', 'AN-02', 'AN-04', 'AN-05');
}

export async function checkRibbonMedia(context) {
  const { call, evaluate, hit, mouseClick, passed, saveDocument, reopenSavedOffice, shot, ui, until } = context;
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'no-preference' }] });
  const g = await driver(context, ribbonMedia[0]);
  await g.tab('切换');
  const duration = input('切换时长 (秒)');
  await g.check(duration, 'value', '0.75');
  await g.check(input('自动换页'), 'checked', false);
  await g.check(input('单击换页'), 'checked', true);
  await g.tool('预览切换');
  await until(() => evaluate(ui(surface(1)) + '.getAnimations().some(a => a.effect.getTiming().duration === 750)'), 'play at effective medium speed');
  await g.tool('停止切换预览');
  await g.page(2);
  await g.tab('放映');
  await g.tool('幻灯片切换');
  await g.selected('transition');
  await g.check(input('自动换页'), 'checked', true);
  await g.check(input('间隔 (秒)'), 'value', '3.50');
  await g.change(() => hit('apply to all', action('应用到全部')), 'copy one transition');
  assert.ok((await g.deck()).slides.every(s => s.transition.advanceAfterMs === 3500));
  await g.undo();
  await g.page(1);
  await g.set(duration, '1.20');
  await g.check(duration, 'value', '1.20');
  await hit('select video', shape(90));
  await g.selected('media');
  await g.tab('图片工具');
  await g.check(action('更换视频封面'), 'disabled', false);
  await g.tab('视频工具');
  await g.check(input('音量 (%)'), 'value', '48.00');
  await g.check(input('静音'), 'checked', true);
  await g.change(() => hit('enable loop', input('循环播放')), 'save loop');
  await g.change(() => hit('disable loop', input('循环播放')), 'clear loop');
  assert.equal((await g.drawing('90')).playback.volume, 48);
  assert.equal((await g.drawing('90')).playback.muted, true);
  const viewer = shape(90) + ' video';
  await g.wait(viewer, 'decode the editor preview');
  await g.tool('播放');
  await g.check(viewer, 'paused', false);
  await hit('pause on canvas', shape(90) + ' .office-slide-media-controls button');
  await g.check(viewer, 'paused', true);
  const panel = '.slide-trim-dialog';
  const from = panel + ' input[type=number][aria-label="起点（秒）"]';
  const to = panel + ' input[type=number][aria-label="终点（秒）"]';
  const length = panel + ' output[aria-label="时长（秒）"]';
  const open = async start => {
    await g.tool('裁剪视频');
    await g.check(to, 'value', '3.20');
    await g.check(from, 'value', start);
  };
  const slider = panel + ' input.trim-start';
  const drag = async seconds => {
    const box = await g.box(slider);
    const x = box.x + 8, y = box.y + box.height / 2;
    const target = { x: x + (box.width - 16) * seconds / 3.2, y };
    await g.mouse('mousePressed', { x, y });
    await g.mouse('mouseMoved', target);
    await g.mouse('mouseReleased', target);
    await g.nextFrame();
  };
  const rev = (await g.status()).revision;
  await open('0.00');
  await drag(.77);
  assert.ok(Math.abs(Number(await g.prop(from, 'value')) - .77) < .01);
  await context.valueOf(from, '.77');
  await g.check(length, 'value', '2.43');
  await mouseClick(panel + ' button[aria-label="预览裁剪区间"]');
  await g.check(panel + ' video', 'paused', false);
  await evaluate('window.trimPlayer = ' + ui(panel + ' video'));
  await g.cancel();
  assert.ok(await evaluate('window.trimPlayer.paused && !window.trimPlayer.hasAttribute("src")'));
  assert.equal((await g.status()).revision, rev);
  await open('0.00');
  await context.valueOf(from, '4');
  assert.ok(Number(await g.prop(length, 'value')) > 0);
  await context.valueOf(from, '.77');
  await g.check(from, 'value', '0.77');
  await g.check(length, 'value', '2.43');
  await shot('ribbon-video-trim');
  await g.change(() => hit('commit clip once', panel + ' button[type=submit]'), 'write 770 ms trim to AST');
  await context.waitForForm();
  assert.equal((await g.status()).revision, rev + 1);
  await open('0.77');
  await g.cancel();
  await hit('select text', shape(2));
  assert.equal(await g.prop(tabId('media'), 'isConnected'), undefined);
  assert.equal(await g.prop(tabId('picture'), 'isConnected'), undefined);
  await saveDocument();
  await reopenSavedOffice(ribbonMedia[0], '.slide-surface');
  const transition = (await g.deck()).slides[0].transition;
  assert.deepEqual([transition.durationMs, transition.advanceOnClick, transition.advanceAfterMs], [1200, true, undefined]);
  assert.deepEqual((await g.drawing('90')).mediaTrim, { startMs: 770, endMs: 0 });
  passed('TR-01', 'TR-07', 'TR-09', 'SH-03', 'VD-01', 'VD-02', 'VD-03', 'VD-04', 'VD-06');
}

export async function checkRibbonPictures(context) {
  const { evaluate, hit, mouseClick, passed, saveDocument, reopenSavedOffice, shot, ui, until, valueOf } = context;
  const g = await driver(context, ribbonPictures[0]);
  const initial = (await g.status()).revision;
  await hit('select the right-hand picture', shape(6));
  await g.selected('picture');
  await g.check(input('高度 (厘米)'), 'value', '6.51');
  await g.check(input('宽度 (厘米)'), 'value', '12.30');
  await g.check(input('锁定纵横比'), 'checked', true);
  await g.tab('开始');
  await hit('keep the selection', shape(6));
  await g.selected('home');
  await hit('switch to text', shape(2));
  assert.equal(await g.prop(tabId('picture'), 'isConnected'), undefined);
  await hit('return to the right-hand picture', shape(6));
  await g.selected('picture');
  assert.equal((await g.status()).revision, initial);
  const outer = (await g.drawing('6')).bounds;
  await g.set(input('宽度 (厘米)'), '6.15');
  const resized = (await g.drawing('6')).bounds;
  assert.equal(resized.width, 2214000);
  assert.equal(resized.height, Math.round(outer.height * resized.width / outer.width));
  await g.undo();
  assert.deepEqual((await g.drawing('6')).bounds, outer);
  const beforePreview = (await g.status()).revision;
  const panel = 'dialog.slide-compress[open] ';
  const option = name => panel + 'button[aria-label="' + name + '"]';
  const records = panel + '.slide-compress-row';
  const count = () => evaluate('document.querySelectorAll(' + JSON.stringify(records + ':not([hidden])') + ').length');
  const selected = () => evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(records + ':has(input:checked)') + '), n => n.dataset.picture)');
  const dimensions = panel + '.slide-compress-preview img[alt="预览"]';
  const param = (selector, value) => evaluate('(() => {const f=' + ui(panel + selector) + '; f.value=' + JSON.stringify(value) +
    '; f.dispatchEvent(new Event("input", {bubbles:true}))})()');
  const open = async () => {
    await mouseClick(action('图片压缩'));
    await g.wait(dimensions, 'render a real compression preview');
    assert.equal(await count(), 5);
    assert.deepEqual(await selected(), ['256:6']);
    await valueOf(panel + '.slide-compress-rail select', '1024');
    assert.equal(await count(), 0);
    await valueOf(panel + '.slide-compress-rail select', '0');
    assert.equal(await count(), 5);
    await hit('inspect the selected location', records + '[data-picture="256:6"] button');
    await param('.slide-compress-inputs select', '0');
    await param('input[aria-label="最长边（像素）"]', '96');
    await g.check(dimensions, 'naturalWidth', 96);
    await g.check(option('压缩'), 'disabled', false);
  };
  await open();
  await g.cancel();
  await g.wait(option('继续编辑'), 'offer to abandon edits');
  await mouseClick(option('继续编辑'));
  await g.check(dimensions, 'naturalWidth', 96);
  await g.cancel();
  await g.wait(option('放弃并退出'), 'confirm discard');
  await mouseClick(option('放弃并退出'));
  assert.equal((await g.status()).revision, beforePreview);
  await open();
  await shot('ribbon-compression-five-locations');
  const parts = async () => (await g.deck()).slides.flatMap(s => s.elements.filter(o => o.type === 'image').map(o => o.resourceId));
  const before = await parts();
  await g.change(() => hit('commit only selected picture', option('压缩')), 'replace selected image');
  const after = await parts();
  assert.equal(after.length, 5);
  assert.notEqual(after[1], before[1]);
  assert.deepEqual(after.filter((_, i) => i !== 1), before.filter((_, i) => i !== 1));
  await g.undo();
  assert.deepEqual(await parts(), before);
  await g.redo();
  await saveDocument();
  await reopenSavedOffice(ribbonPictures[0], '.slide-surface');
  assert.deepEqual(await parts(), after);
  passed('PI-01', 'PI-02', 'PI-09', 'PI-12');
  await g.edit();
  await hit('select cropped original', shape(5));
  await g.selected('picture');
  const crop = (await g.drawing('5')).crop;
  const erase = panel + 'input[aria-label="删除图片裁剪区域"]';
  const openLeft = async () => {
    await g.tool('图片压缩');
    await g.wait(dimensions, 'show the cropped original');
    assert.deepEqual(await selected(), ['256:5']);
    await g.check(erase, 'checked', false);
    await g.check(panel + '.slide-compress-inputs select', 'value', '150');
    await g.check(records + '[data-picture="256:8"] input', 'disabled', true);
    await param('.slide-compress-inputs select', '0');
    for (const value of ['120', '220', '96']) await param('input[aria-label="最长边（像素）"]', value);
    await g.check(dimensions, 'naturalWidth', 96);
    await g.check(dimensions, 'naturalHeight', 52);
    assert.equal(await g.prop(panel + '.slide-compress-preview img[alt="原图"]', 'naturalWidth'), 576);
  };
  await openLeft();
  await g.change(() => hit('compress while preserving crop', option('压缩')), 'compress original');
  assert.deepEqual((await g.drawing('5')).crop, crop);
  assert.equal((await parts())[1], after[1]);
  await g.undo();
  await openLeft();
  await hit('only discard the cropped edges of the chosen location', erase);
  await g.check(dimensions, 'naturalHeight', 59);
  assert.match(await g.prop(panel + '.slide-compress-settings', 'textContent'), /无法再扩大裁剪范围/);
  await g.change(() => hit('discard edges', option('压缩')), 'crop and replace atomically');
  assert.deepEqual((await g.drawing('5')).crop, { left: 0, top: 0, right: 0, bottom: 0 });
  assert.deepEqual((await parts()).slice(1), after.slice(1));
  await g.undo();
  assert.deepEqual((await g.drawing('5')).crop, crop);
  assert.deepEqual(await parts(), after);
  passed('PI-10', 'PI-11');
}

export async function checkRibbonHome(context) {
  const { evaluate, hit, mouseClick, passed, resize, shot, ui, until } = context;
  const g = await driver(context, ribbonObjects[0]);
  const quick = name => '.office-quick-actions button[aria-label="' + name + '"]';
  let revision = (await g.status()).revision;
  await hit('select title', shape(2));
  const tabNames = await evaluate('Array.from(document.querySelectorAll(".office-slide-head [role=tab]"), n => n.textContent)');
  assert.deepEqual(tabNames, ['开始', '插入', '设计', '切换', '动画', '放映', '审阅', '视图', '工具', '绘图工具', '文本工具']);
  const groups = await evaluate('Array.from(document.querySelectorAll("[data-slide-ribbon=home] .office-group-slot:not([inert]) > .office-tool-group[role=group]"), n => n.ariaLabel)');
  assert.deepEqual(groups.slice(0,7), ['剪贴板', '放映', '幻灯片', '字体', '段落', '绘图', '查找与选择']);
  const title = await g.drawing('2'), subtitle = await g.drawing('3');
  const size = input('字号');
  await g.check(size, 'value', '34');
  await g.check(quick('撤销'), 'disabled', true);
  await g.check(quick('重做'), 'disabled', true);
  for (const tab of ['开始', '动画', '文本工具']) {
    await g.tab(tab);
    for (const name of ['保存', '打印', '打印预览', '撤销', '重做']) await g.wait(quick(name), 'keep ' + name + ' in ' + tab);
  }
  await mouseClick(quick('打印预览'));
  await g.wait('.office-slide-print-preview[open]', 'render preview without sending to a printer');
  await hit('dismiss preview', '.office-slide-print-preview[open] button[aria-label="关闭"]');
  await g.tab('开始');
  const inline = ribbon + '.office-command-inline';
  await mouseClick(inline);
  await context.call('Input.insertText', { text: '版式' });
  await g.wait('.office-command-result[aria-label="版式"]', 'find layout commands');
  await g.cancel();
  await g.selected('home');
  const manage = quick('自定义快速访问工具栏');
  const item = '[role=menuitem][aria-label="版式 · 开始"]';
  await mouseClick(manage);
  await hit('pin layout', item);
  await g.wait(quick('版式'), 'show the custom pinned command');
  assert.equal((await g.status()).revision, revision);
  await context.reopenSavedOffice(ribbonObjects[0], '.slide-surface');
  await g.edit();
  await g.tab('开始');
  await hit('reselect title', shape(2));
  await g.wait(quick('版式'), 'restore quick access after reopen');
  revision = (await g.status()).revision;
  await mouseClick(manage);
  await hit('unpin layout', item);
  assert.equal(await g.prop(quick('版式'), 'isConnected'), undefined);
  for (const width of [1028, 1552, 1028, 1552]) {
    await resize(width, 960);
    await g.nextFrame();
    await g.wait(size, 'preserve font command');
    await g.wait(action('查找'), 'preserve find command');
    await g.wait(action('从当前页放映'), 'preserve slideshow command');
    assert.equal(await g.prop(size, 'value'), '34');
    await shot('ribbon-home-' + width);
  }
  assert.equal((await g.status()).revision, revision);
  await g.change(() => mouseClick(action('增大字号')), 'increase font to next step');
  await g.check(size, 'value', '36');
  await g.check(quick('撤销'), 'disabled', false);
  await g.tab('文本工具');
  await g.change(() => mouseClick(action('减小字号')), 'decrease font to next step');
  await g.check(size, 'value', '32');
  await g.tab('开始');
  await g.check(size, 'value', '32');
  await g.change(() => hit('set paragraph alignment', action('右对齐')), 'align selected title');
  await g.tab('文本工具');
  await g.check(action('右对齐'), 'ariaPressed', 'true');
  assert.equal((await g.drawing('3')).text, subtitle.text);
  await g.undo(); await g.undo(); await g.undo();
  await g.check(quick('重做'), 'disabled', false);
  assert.equal((await g.drawing('2')).text, title.text);
  passed('QA-01', 'QA-02', 'QA-03', 'QA-04', 'HM-05', 'TX-02');
  await g.tab('开始');
  const first = surface(1) + ' td[data-slide-cell="5:cell:1:0"]';
  await mouseClick(first);
  await g.tab('表格工具');
  await g.check(size, 'value', '17');
  await g.change(() => hit('increase cell font', action('增大字号')), 'format only North Pier');
  await g.change(() => hit('bold cell', action('加粗')), 'bold only North Pier');
  await g.tab('开始');
  await g.check(size, 'value', '18');
  await g.check(action('加粗'), 'ariaPressed', 'true');
  await mouseClick(surface(1) + ' td[data-slide-cell="5:cell:1:1"]');
  await g.check(size, 'value', '17');
  await g.undo(); await g.undo();
  await mouseClick(first);
  await g.tab('表格工具');
  await g.check(size, 'value', '17');
  const width = input('列宽 (厘米)');
  const before = (await g.drawing('5')).columns.map(c => c.width);
  await g.set(width, '7.10');
  const after = (await g.drawing('5')).columns.map(c => c.width);
  assert.deepEqual(after, [2556000, ...before.slice(1)]);
  await g.undo();
  await g.check(width, 'value', '7.34');
  const getCell = async () => (await g.drawing('5')).rows[1].cells[0];
  await g.change(() => hit('right-align first cell', action('右对齐')), 'change cell alignment');
  await g.change(() => hit('bottom-align first cell', action('底端对齐')), 'change vertical alignment');
  assert.equal((await getCell()).verticalAlignment, 'bottom');
  await g.undo();
  await g.check(action('右对齐'), 'ariaPressed', 'true');
  await g.undo();
  await g.set(ribbon + 'select[aria-label="单元格文字方向"]', 'vertical');
  assert.equal((await getCell()).textDirection, 'vertical');
  assert.notEqual((await g.drawing('5')).rows[1].cells[1].textDirection, 'vertical');
  await g.undo();
  const menuSelect = async label => {
    await g.tool('选择');
    await hit(label, '[role=menuitem][aria-label="' + label + '"]');
    await g.nextFrame();
    return evaluate('Array.from(document.querySelectorAll("td[data-slide-cell-range]"), c => c.textContent.trim())');
  };
  const revisionBeforeRange = (await g.status()).revision;
  assert.deepEqual(await menuSelect('选择列'), ['Station', 'North Pier', 'Outer Bay', 'Tide Beacon', 'Total']);
  assert.deepEqual(await menuSelect('选择行'), ['North Pier', '42', '2', 'Verified']);
  assert.equal((await menuSelect('选择整表')).length, 20);
  assert.equal((await g.status()).revision, revisionBeforeRange);
  await mouseClick(first);
  await g.tab('表格样式');
  const initial = await g.drawing('5');
  for (const [label, attr] of [['首列', 'firstColumn'], ['末列', 'lastColumn'], ['末行', 'lastRow'], ['隔列底色', 'bandedColumns']]) {
    await g.change(() => hit('toggle ' + attr, input(label)), 'update conditional style');
    assert.equal((await g.drawing('5'))[attr], !initial[attr]);
    assert.equal((await g.drawing('5')).bandedRows, initial.bandedRows);
    await g.undo();
  }
  await g.tab('表格工具');
  await g.wait(first + '[aria-selected=true]', 'retain the selected cell');
  await hit('select title', shape(2));
  assert.equal(await g.prop(tabId('table'), 'isConnected'), undefined);
  assert.equal(await g.prop(tabId('table-style'), 'isConnected'), undefined);
  passed('TB-03', 'TB-04', 'TB-05', 'TB-06', 'TB-07', 'TB-08', 'TB-10');
}

export async function checkRibbonTransitions(context) {
  const { call, evaluate, hit, passed, saveDocument, reopenSavedOffice, shot, ui, until } = context;
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'no-preference' }] });
  const g = await driver(context, ribbonObjects[0]);
  const preset = name => ribbon + '[data-transition-preset="' + name + '"]';
  const effect = async (n, name, property) => {
    await g.change(() => hit('choose ' + name, preset(name)), 'write ' + name);
    await g.check(preset(name), 'ariaPressed', 'true');
    await g.tool('预览切换');
    const frames = await until(() => evaluate(ui(surface(n)) + '?.getAnimations()[0]?.effect.getKeyframes()'), 'preview ' + name);
    assert.notEqual(frames[0][property], frames.at(-1)[property]);
    await g.tool('停止切换预览');
    return frames;
  };
  await g.page(2);
  await g.tab('切换');
  await effect(2, 'wheel', '--ooxml-slide-wheel-reveal');
  assert.equal((await g.deck()).slides[1].transition.spokes, 8);
  await g.set(ribbon + 'select[aria-label="辐条数"]', '3');
  await shot('ribbon-wheel');
  const current = async () => (await g.deck()).slides[1].transition;
  assert.equal((await current()).spokes, 3);
  await g.undo();
  assert.equal((await current()).spokes, 8);
  await g.undo();
  assert.equal((await current())?.type ?? 'none', 'none');
  for (const name of ['blinds', 'comb']) {
    const horizontal = await effect(2, name, 'clipPath');
    await g.set(ribbon + 'select[aria-label="切换方向"]', 'vert');
    await g.tool('预览切换');
    const first = await until(() => evaluate(ui(surface(2)) + '?.getAnimations()[0]?.effect.getKeyframes()[0].clipPath'), 'preview vertical');
    assert.notEqual(first, horizontal[0].clipPath);
    await g.tool('停止切换预览');
    assert.equal((await current()).direction, 'vert');
  }
  await effect(2, 'dissolve', 'maskImage');
  assert.equal((await current()).direction, undefined);
  await g.page(3);
  await effect(3, 'newsflash', 'rotate');
  await g.undo();
  assert.equal((await current()).type, 'dissolve');
  await g.redo();
  await saveDocument();
  await reopenSavedOffice(ribbonObjects[0], '.slide-surface');
  assert.deepEqual((await g.deck()).slides.slice(1).map(s => s.transition.type), ['dissolve', 'newsflash']);
  passed('TR-04', 'TR-05', 'TR-06');
}

export async function checkRibbonReview(context) {
  const { evaluate, hit, passed, shot, ui, until, waitForForm } = context;
  const g = await driver(context, ribbonObjects[0]);
  const first = await g.status();
  const marker = n => surface(n) + ' [data-slide-comment-marker]';
  const list = async () => (await g.deck()).slides.map(slide => slide.modernComments?.length ?? 0);
  const start = async () => {
    await g.tool('新建批注');
    await g.wait(form + ' textarea', 'start typing a comment');
    assert.equal(await evaluate('document.activeElement === ' + ui(form + ' textarea')), true);
  };
  const add = async text => {
    await start();
    assert.equal(await g.prop(form+' textarea','value'),'');
    await g.change(() => evaluate('(() => {const f = ' + ui(form) + ';f.querySelector("textarea").value = '
      + JSON.stringify(text) + '; f.requestSubmit()})()'), 'add only one thread');
    await waitForForm();
  };
  await hit('anchor comment to title', shape(2));
  await g.tab('审阅');
  for (const label of ['上一条批注', '下一条批注', '删除批注']) await g.check(action(label), 'disabled', true);
  await start();
  await context.call('Input.insertText',{text:'Unsent draft'});
  await g.check(form+' textarea','value','Unsent draft');
  await shot('ribbon-review-draft');
  await g.cancel();
  assert.deepEqual(await list(),[0,0,0]);
  assert.equal((await g.status()).revision, first.revision);
  await g.tab('插入');
  await add('North Pier');
  await g.wait(marker(1), 'first slide comment');
  assert.deepEqual(await list(), [1, 0, 0]);
  assert.equal((await g.deck()).slides[0].modernComments[0].anchor.shapeId, '2');
  await g.tab('审阅');
  const withComment = await g.status();
  const detail = n => surface(n) + ' [data-slide-comment-detail]';
  const bounds = await g.box(shape(2));
  await g.tool('显示批注标记');
  assert.equal(await g.existing(marker(1)), false);
  await g.check(action('显示批注标记'), 'ariaPressed', 'false');
  await g.tool('显示高级标记');
  await g.wait(detail(1), 'show a detailed marker while pins remain hidden');
  assert.match(await g.prop(detail(1),'textContent'), /.+ · North Pier/);
  assert.equal(await g.existing(marker(1)), false);
  assert.deepEqual(await g.box(shape(2)),bounds);
  await g.tool('显示批注标记');
  await g.wait(marker(1), 'restore comment marker');
  assert.ok(await g.existing(detail(1)));
  await g.tool('显示高级标记');
  assert.equal(await g.existing(detail(1)), false);
  assert.deepEqual(await g.box(shape(2)),bounds);
  assert.equal((await g.status()).revision, withComment.revision);
  await g.page(3);
  await g.check(action('删除批注'), 'disabled', true);
  await add('Last slide');
  assert.equal((await g.deck()).slides[2].modernComments[0].anchor?.shapeId,undefined);
  assert.deepEqual(await list(), [1, 0, 1]);
  await g.tool('上一条批注');
  await g.wait(marker(1) + '[aria-pressed=true]', 'return to the first thread');
  await g.wait('.slide-comment-card[data-word-comment-active=true]', 'synchronize comments pane');
  await g.tool('下一条批注');
  await g.wait(marker(3) + '[aria-pressed=true]', 'select last thread');
  await shot('ribbon-review');
  await g.tool('下一条批注');
  await g.wait(marker(1) + '[aria-pressed=true]', 'wrap to the first thread');
  await g.tool('上一条批注');
  await g.wait(marker(3) + '[aria-pressed=true]', 'wrap to the last thread');
  const active = '.slide-comment-card[data-word-comment-active=true]';
  const menu = label => '.overlay-layer [role="menuitem"][aria-label=' + JSON.stringify(label) + ']';
  await hit('reply after navigation',active + ' button[aria-label="更多批注操作"]');
  await hit('write reply',menu('回复批注'));
  await g.wait(form+' textarea','reply input');
  await context.call('Input.insertText',{text:'Agreed on slide 3'});
  await g.change(()=>hit('post reply',form+' button[type=submit]'),'add reply');
  await waitForForm();
  const checkReply = async () => {
    const thread = (await g.deck()).slides[2].modernComments[0];
    assert.equal(thread.text,'Last slide');
    assert.equal(thread.replies[0].text,'Agreed on slide 3');
  };
  await checkReply();
  await add('Another thread');
  assert.deepEqual(await list(),[1,0,2]);
  const remove = async (name, count, replies, cancel=false) => {
    const baseline = await g.status();
    if (name==='删除批注') await g.tool(name);
    else {
      await g.tool('批量删除批注');
      await hit(name,menu(name));
    }
    const dlg='.form-popover[aria-label="'+name+'"]';
    await g.wait(dlg,'confirm correct scope');
    assert.equal(await g.prop(dlg+' input','value'),count+' 条批注，含 '+replies+' 条回复');
    if (cancel) {
      await g.cancel();
      await waitForForm();
      assert.equal((await g.status()).revision,baseline.revision);
      return;
    }
    await g.change(()=>hit('confirm removal',dlg+' button[type=submit]'),'remove threads in one revision');
    await waitForForm();
  };
  for(const [label,count,expected] of [
    ['删除当前幻灯片中所有标记',2,[1,0,0]],
    ['删除演示文稿中所有标记',3,[0,0,0]]
  ]){
    await g.page(3);
    await remove(label,count,1,true);
    await checkReply();
    assert.deepEqual(await list(),[1,0,2]);
    await remove(label,count,1);
    assert.deepEqual(await list(),expected);
    await g.undo();
    await checkReply();
    assert.deepEqual(await list(),[1,0,2]);
    await g.redo();
    assert.deepEqual(await list(),expected);
    await g.undo();
    await checkReply();
  }
  await g.undo();
  assert.deepEqual(await list(),[1,0,1]);
  await g.page(3);
  await hit('select the thread with its reply',marker(3));
  await remove('删除批注',1,1,true);
  await checkReply();
  await remove('删除批注',1,1);
  await g.wait(marker(1) + '[aria-pressed=true]', 'automatically select remaining thread');
  assert.deepEqual(await list(), [1, 0, 0]);
  await g.undo();
  assert.deepEqual(await list(), [1, 0, 1]);
  await g.redo();
  await g.tool('上一条批注');
  await g.wait(marker(1) + '[aria-pressed=true]', 'only first thread remains');
  await remove('删除批注',1,0);
  for (const label of ['上一条批注', '下一条批注', '删除批注']) await g.check(action(label), 'disabled', true);
  assert.deepEqual(await list(), [0, 0, 0]);
  await g.undo();
  const bottom = '.slide-status-tools button[aria-label="批注窗格"]';
  await g.check(bottom, 'ariaPressed', 'true');
  const stageWidth = () => evaluate(ui(surface(1))+'.closest(".document-body").getBoundingClientRect().width');
  const compact = await stageWidth();
  await hit('close comments at bottom', bottom);
  await until(async()=>await stageWidth()>compact,'recover stage space');
  await g.check(bottom, 'ariaPressed', 'false');
  await hit('show comments at bottom', bottom);
  await g.wait('.slide-comment-card', 'reopen the same comment');
  await until(async()=>await stageWidth()===compact, 'restore the previous pane width');
  await hit('close via comments pane header', '.office-properties .office-side-title button[aria-label="关闭窗格"]');
  await g.check(bottom, 'ariaPressed', 'false');
  assert.ok(!await g.existing('.slide-comment-card'));
  await context.saveDocument();
  await context.reopenSavedOffice(ribbonObjects[0],'.slide-surface');
  assert.deepEqual(await list(),[1,0,0]);
  assert.equal((await g.deck()).slides[0].modernComments[0].anchor.shapeId,'2');
  passed('RV-01', 'RV-02', 'RV-03', 'RV-04', 'VW-08', 'U-D17');
}

export async function checkRibbonInsert(context) {
  const { evaluate, hit, passed, saveDocument, reopenSavedOffice, ui, until, waitForForm } = context;
  const g = await driver(context, ribbonObjects[0]);
  const original = await g.deck();
  const submit = async (values, label) => {
    await g.wait(form, label + ' form');
    await g.change(() => evaluate('(() => {const f = ' + ui(form)
      + ';Array.from(f.querySelectorAll("input,select")).forEach((el,i)=>el.value=('
      + JSON.stringify(values) + ')[i]);f.requestSubmit()})()'), label);
    await waitForForm();
  };
  const card = '.office-slide-layout-option';
  const alternate = card + ':not([aria-current=true]):not([data-layout-part=""])';
  await g.page(2);
  await g.tab('设计');
  const first = await g.status();
  await g.tool('幻灯片母版');
  await g.selected('slide-master');
  await g.tool('关闭母版视图');
  await g.selected('design');
  await g.wait(surface(2), 'return to page 2 in Design');
  assert.equal((await g.status()).revision, first.revision);
  await g.tool('版式');
  await g.wait(card + '[aria-current=true]', 'read current layout');
  assert.equal(await g.prop(card + '[aria-current=true]', 'dataset.layoutPart'), original.slides[1].layout.partPath);
  const newLayout = await g.prop(alternate, 'dataset.layoutPart');
  await g.change(() => hit('switch layout from design', alternate), 'change only page 2');
  const changed = await g.deck();
  assert.deepEqual(changed.slideSize, original.slideSize);
  assert.deepEqual(changed.slides.map(s => s.layout.partPath), [original.slides[0].layout.partPath, newLayout, original.slides[2].layout.partPath]);
  await g.tab('开始');
  await g.check(action('版式'), 'dataset.layoutPart', newLayout);
  await g.undo();
  passed('DS-03', 'DS-04');
  await g.tab('插入');
  await g.tool('新建幻灯片选项');
  await g.wait(alternate, 'choose a layout from Insert');
  await g.cancel();
  assert.equal((await g.deck()).slides.length, 3);
  await g.tool('新建幻灯片选项');
  const inserted = await g.prop(alternate, 'dataset.layoutPart');
  await g.change(() => hit('insert one page', alternate), 'insert after current page');
  const deck = await g.deck();
  assert.equal(deck.slides.length, 4);
  assert.equal(deck.slides[2].layout.partPath, inserted);
  await g.tab('开始');
  await g.change(() => g.tool('新建幻灯片'), 'repeat with same layout');
  const repeated = await g.deck();
  assert.equal(repeated.slides.length, 5);
  assert.equal(repeated.slides[3].layout.partPath, inserted);
  await g.undo();
  await g.undo();
  passed('IN-01');
  await g.page(1);
  await g.tab('放映');
  await g.tool('演讲备注');
  const editor = '.office-slide-notes-page[open] textarea';
  await g.wait(editor, 'edit presentation notes');
  const message = 'Discuss the first station';
  await evaluate('(() => { const e = ' + ui(editor) + '; e.value=' + JSON.stringify(message)
    + '; e.dispatchEvent(new Event("input",{bubbles:true})) })()');
  await g.change(() => hit('apply speaker notes', '.office-slide-notes-page[open] button[aria-label="应用备注"]'), 'write notes from Show');
  await until(() => evaluate('!' + ui(editor)), 'close notes page');
  assert.equal((await g.deck()).slides[0].notes.text, message);
  const notesToggle = '.slide-status-tools button[aria-label="显示讲者备注"]';
  const notes = '.office-notes:not([hidden]) textarea[aria-label="讲者备注"]';
  if (!await g.existing(notes)) await hit('open notes pane', notesToggle);
  await g.check(notes, 'value', message);
  await hit('hide notes at bottom', notesToggle);
  await g.check(notesToggle, 'ariaPressed', 'false');
  await hit('show notes at bottom', notesToggle);
  await g.check(notes, 'value', message);
  await g.page(2);
  assert.notEqual(await g.prop(notes, 'value'), message);
  await g.undo();
  assert.equal((await g.deck()).slides[0].notes?.text, original.slides[0].notes?.text);
  passed('SH-02');
  await g.page(1);
  await hit('select title for actions', shape(2));
  await g.tab('插入');
  await g.tool('页眉和页脚');
  await submit(['Document footer', 'yes', 'none', '', 'current'], 'apply current footer and numbering');
  const footer = s => s.elements.find(item => item.placeholder?.type === 'ftr')?.text;
  const numbered = s => s.elements.some(item => item.placeholder?.type === 'sldNum');
  const updated = await g.deck();
  assert.equal(footer(updated.slides[0]), 'Document footer');
  assert.equal(numbered(updated.slides[0]), true);
  assert.equal(footer(updated.slides[1]), footer(original.slides[1]));
  assert.equal(numbered(updated.slides[1]), numbered(original.slides[1]));
  assert.equal((await g.drawing('2')).text, original.slides[0].elements.find(s => s.id === '2').text);
  await g.tool('页眉和页脚');
  await g.check(form + ' input', 'value', 'Document footer');
  await g.cancel();
  await g.undo();
  await g.redo();
  await g.tool('页眉和页脚');
  await submit(['Field review','yes','fixed','2026-12-16','exceptFirst'],'all slide footers except first');
  const checkFields = d => {
    assert.deepEqual(d.slides.map(footer),[undefined,'Field review','Field review']);
    assert.deepEqual(d.slides.map(numbered),[false,true,true]);
    assert.deepEqual(d.slides.map(s=>s.elements.find(item=>item.placeholder?.type==='dt')?.text),
      [undefined,'2026-12-16','2026-12-16']);
  };
  checkFields(await g.deck());
  await g.undo();
  assert.equal(footer((await g.deck()).slides[0]),'Document footer');
  await g.redo();
  checkFields(await g.deck());
  passed('IN-05');
  const targets = original.slides.slice(1).map(s => s.id);
  await hit('select title again', shape(2));
  await g.tab('插入');
  await g.tool('动作设置');
  await submit(targets, 'apply two independent events');
  const checkTargets = async () => {
    await g.tool('动作设置');
    await g.wait(form + ' select', 'open actions');
    assert.deepEqual(await evaluate('Array.from(' + ui(form) + '.querySelectorAll("select"), s=>s.value)'), targets);
    await g.cancel();
  };
  await checkTargets();
  await saveDocument();
  await reopenSavedOffice(ribbonObjects[0], '.slide-surface');
  await g.edit();
  checkFields(await g.deck());
  await hit('select saved title', shape(2));
  await g.tab('插入');
  await checkTargets();
  await g.tool('动作设置');
  await submit(['', targets[1]], 'remove only click event');
  const title = await g.drawing('2');
  assert.ok(!title.clickAction);
  assert.equal(title.hoverAction.target, original.slides[2].partPath);
  passed('IN-06');
}

export async function checkRibbonPlayback(context) {
  const { evaluate, hit, mouseClick, passed, shot, ui, until, waitForForm, saveDocument, reopenSavedOffice } = context;
  const g = await driver(context, ribbonMedia[0]);
  const video = stage + ' [data-presentation-shape="90"]';
  const player = video + ' video';
  const start = ribbon + 'select[aria-label="开始方式"]';
  const toggle = name => g.change(() => hit('toggle ' + name, input(name)), name);
  const settings = async () => {
    await hit('select the movie', shape(90));
    await g.selected('media');
  };
  const present = async () => {
    await g.tab('放映');
    await g.tool('从当前页放映');
    await g.wait(video, 'place video on current slide');
  };
  const leave = async () => {
    await hit('return to editing', close);
    await g.wait(shape(90), 'select the video again');
    await g.tab('视频工具');
  };
  await settings();
  await g.check(start, 'value', 'click');
  await g.set(start, 'auto');
  await g.page(2); await g.page(1);
  await settings();
  await g.check(start, 'value', 'auto');
  await toggle('未播放时隐藏');
  await g.tool('播放开始方式');
  await g.wait(form + ' input', 'edit the existing start delay');
  await g.change(() => evaluate('(() => {const f=' + ui(form) + '; f.querySelector("input").value="900";f.requestSubmit()})()'), 'delay video');
  await waitForForm();
  await present();
  const frame = video + ' .office-slide-media-frame';
  await g.check(frame, 'style.visibility', 'hidden');
  await g.check(player, 'paused', false);
  await g.check(frame, 'style.visibility', '');
  await leave();
  await toggle('未播放时隐藏');
  await g.set(start, 'click');
  await toggle('全屏播放');
  await toggle('播完返回开头');
  await g.check(input('循环播放'), 'checked', false);
  await g.tool('剪裁媒体');
  await g.wait(form + ' input', 'edit clip start');
  await g.change(() => evaluate('(() => {const f=' + ui(form) + ';f.querySelector("input").value="770";f.requestSubmit()})()'), 'trim for rewind');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(ribbonMedia[0], '.slide-surface');
  await g.edit();
  await settings();
  await g.check(start, 'value', 'click');
  await g.check(input('播完返回开头'), 'checked', true);
  await g.check(input('全屏播放'), 'checked', true);
  await present();
  await g.wait(video + ' .office-slide-play', 'wait for user click');
  assert.equal(await g.prop(player, 'isConnected'), undefined);
  const box = await g.box(video);
  await mouseClick(video + ' .office-slide-play');
  await g.wait(video + '.slide-media-maximized', 'maximize only during playback');
  assert.ok((await g.box(video)).width > box.width * 1.5);
  await shot('ribbon-movie');
  await g.cancel();
  await g.check(player, 'paused', true);
  await g.check(stage, 'dataset.slideId', '256');
  assert.equal((await g.box(video)).width, box.width);
  await leave();
  await toggle('全屏播放');
  await present();
  await mouseClick(video + ' .office-slide-play');
  await g.check(player, 'paused', false);
  assert.equal((await g.box(video)).width, box.width);
  await until(() => evaluate('(() => { const p = ' + ui(player) + '; return p?.paused && Math.abs(p.currentTime - .77)<.02 })()'),
    'rewind the trimmed movie without replaying');
  await leave();
  passed('VD-05', 'VD-07', 'VD-08', 'VD-09');
}

export async function checkRibbonStyle(context) {
  const { evaluate, hit, mouseClick, passed, shot, ui, until, waitForForm } = context;
  const g = await driver(context, ribbonPictures[0]);
  await hit('select right image', shape(6));
  await g.selected('picture');
  const original = await g.drawing('6');
  const adjacent = await g.drawing('5');
  await g.check(action('拼接所选图片'), 'disabled', true);
  await g.check(action('组合'), 'disabled', true);
  await g.check(action('替换图片'), 'disabled', false);
  await g.wait(action('在画布上裁剪'), 'reach split crop control');
  await shot('ribbon-picture-tools');
  const before = (await g.status()).revision;
  const canvasCrop = async () => {
    await mouseClick(action('在画布上裁剪'));
    await g.wait('.office-slide-crop-box', 'enter crop using primary button');
    await g.cancel();
    await until(() => evaluate('!' + ui('.office-slide-crop-box')), 'cancel crop handles');
  };
  await canvasCrop();
  assert.equal((await g.status()).revision, before);
  const set = async (command, value) => {
    await g.tool(command);
    await g.wait(form + ' input', command + ' input');
    await g.change(() => evaluate('(() => { const f=' + ui(form) + '; f.querySelector("input").value='
      + JSON.stringify(value) + ';f.requestSubmit() })()'), command);
    await waitForForm();
  };
  await set('裁剪', '12.5');
  await canvasCrop();
  assert.equal((await g.drawing('6')).crop.left, 12.5);
  await g.undo();
  passed('PI-03');
  const click = label => g.change(() => g.tool(label), label);
  for (const label of ['增加亮度', '增加亮度', '降低对比度']) await click(label);
  const lum = async () => (await g.drawing('6')).pictureEffects.find(item => item.kind === 'lum');
  assert.equal((await lum()).brightness, 10);
  assert.equal((await lum()).contrast, -5);
  await g.tool('图片亮度');
  await g.check(form + ' input', 'value', '10');
  await g.cancel();
  await g.undo();
  assert.equal((await lum()).brightness, 10);
  assert.equal((await lum()).contrast ?? 0, 0);
  assert.deepEqual((await g.drawing('5')).pictureEffects, adjacent.pictureEffects);
  await g.undo();
  await g.undo();
  passed('PI-04');
  await g.tool('快速样式');
  await g.change(() => hit('apply picture style', '[role=menuitem][aria-label="白色相框与阴影"]'), 'style frame and shadow together');
  const styled = await g.drawing('6');
  assert.equal(styled.line.width, 5);
  assert.ok(styled.effects.some(e => e.type === 'outerShdw'));
  await click('重设样式');
  const reset = await g.drawing('6');
  assert.ok(!reset.line?.width);
  assert.ok(!reset.effects?.some(e => e.type === 'outerShdw'));
  for (const key of ['bounds', 'crop', 'resourceId']) assert.deepEqual(reset[key], original[key]);
  await g.undo();
  assert.deepEqual((await g.drawing('6')).effects, styled.effects);
  await g.undo();
  passed('PI-05');
  const order = async () => (await g.deck()).slides[0].elements.map(s => s.id);
  const initial = await order();
  await click('上移一层');
  assert.equal((await order()).indexOf('6'), initial.indexOf('6') + 1);
  await g.undo();
  assert.deepEqual(await order(), initial);
  await set('旋转', '20');
  assert.equal((await g.drawing('6')).rotation, 20);
  await g.undo();
  await evaluate(ui(shape(5)) + '.dispatchEvent(new MouseEvent("click",{bubbles:true,shiftKey:true}))');
  await g.check(action('组合'), 'disabled', false);
  await g.check(action('拼接所选图片'), 'disabled', false);
  await g.tool('拼接所选图片');
  const stitch = 'dialog[open][aria-label="拼接所选图片"]';
  await g.wait(stitch + ' canvas', 'open stitch preview');
  await hit('cancel stitch preview', stitch + ' footer button[aria-label="取消"]');
  await until(() => evaluate('!' + ui(stitch)), 'close stitch preview');
  assert.deepEqual(await order(), initial);
  await click('组合');
  assert.equal((await order()).length, initial.length - 1);
  await g.undo();
  assert.deepEqual(await order(), initial);
  await g.selected('picture');
  passed('PI-06', 'PI-08');
}

export async function checkRibbonView(context) {
  const { evaluate, hit, passed, resize, shot, ui, until, valueOf } = context;
  const g = await driver(context, ribbonObjects[0]);
  const revision = (await g.status()).revision;
  await g.page(2);
  await g.tab('视图');
  const upper = input('显示比例');
  const lower = '.slide-status-tools input[data-zoom]';
  await g.wait(upper, 'find zoom command in View');
  await valueOf(upper, '125%');
  await g.check(lower, 'value', '125%');
  await g.check(upper, 'value', '125%');
  const wide = await g.box(surface(2));
  await valueOf(lower, '100');
  await g.check(upper, 'value', '100%');
  assert.ok(Math.abs((await g.box(surface(2))).width * 1.25 - wide.width) < 2);
  await g.tool('适应窗口');
  await g.check(action('适应窗口'), 'ariaPressed', 'true');
  const fit = await g.prop(upper, 'value');
  await resize(1028, 960);
  await until(async () => (await g.prop(upper, 'value')) !== fit, 'refit after resizing the available paper');
  assert.equal(await g.prop(lower, 'value'), await g.prop(upper, 'value'));
  await g.wait(surface(2), 'stay on chart');
  await resize(1552, 990);
  await g.nextFrame();
  await shot('ribbon-view');
  assert.equal((await g.status()).revision, revision);
  passed('VW-04');
  const create = '.office-nav .office-slide-nav-add';
  await g.wait(create, 'offer new slide without hovering');
  await hit('insert below current slide', create);
  await g.change(() => hit('choose blank slide', '.office-slide-layout-option'), 'insert a single slide');
  await g.wait('.office-nav [data-slide-number="3"][aria-current=page]', 'make the new slide current');
  assert.equal((await g.deck()).slides.length, 4);
  await g.undo();
  assert.equal((await g.deck()).slides.length, 3);
  await g.wait('.office-nav [data-slide-number="2"][aria-current=page]', 'restore prior chart');
  passed('VW-07');
  await g.page(1);
  const bottom = name => '.slide-status-tools button[aria-label="' + name + '"]';
  await hit('open sorter from the bottom bar', bottom('幻灯片浏览'));
  const second = '.office-slide-sorter[open] [data-sorter-slide="257"]';
  await g.wait(second, 'find the chart in the sorter');
  await evaluate(ui(second) + '.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}))');
  await g.wait(surface(2), 'navigate from sorter to chart');
  await hit('present from the status bar', bottom('从当前页放映'));
  await g.check(stage, 'dataset.slideId', '257');
  await hit('exit current slide', close);
  await g.wait(surface(2), 'come back to the chart');
  await hit('show presentation options', bottom('放映起点'));
  await hit('present from the start', '[role=menuitem][aria-label="从头放映"]');
  await g.check(stage, 'dataset.slideId', '256');
  await hit('exit show', close);
  await g.selected('view');
  await g.wait(surface(2), 'exit on original slide');
  passed('VW-09');
}

export async function checkRibbonTable(context) {
  const { evaluate, hit, mouseClick, passed, shot, ui, until, valueOf } = context;
  const g = await driver(context, ribbonObjects[0]);
  const table = () => g.drawing('5');
  const first = surface(1) + ' td[data-slide-cell="5:cell:1:0"]';
  const value = async (row, col) => (await table()).rows[row].cells[col];
  const original = await table();
  await mouseClick(first);
  await g.tab('表格工具');
  const before = await g.status();
  await g.tool('删除');
  await g.cancel();
  assert.equal((await g.status()).revision, before.revision);
  for (const name of ['列', '行']) {
    await g.tool('删除');
    await g.change(() => hit('delete one track', '[role=menuitem][aria-label="删除' + name + '"]'), 'delete a single ' + name);
    const changed = await table();
    assert.equal(changed.rows.length, original.rows.length - Number(name === '行'));
    assert.equal(changed.columns.length, original.columns.length - Number(name === '列'));
    assert.equal(changed.rows[1].cells[0].text, name === '列' ? '42' : 'Outer Bay');
    await g.undo();
    await g.wait(first, 'restore first cell');
    await mouseClick(first);
    await g.tab('表格工具');
  }
  passed('TB-09');
  await g.tab('表格样式');
  const cards = ribbon + '.office-mini-table';
  const pick = cards + '[aria-pressed=false]:not([data-table-style=""])';
  const chosen = await g.prop(pick, 'dataset.tableStyle');
  assert.ok(chosen);
  assert.ok(await evaluate('document.querySelectorAll(' + JSON.stringify(cards) + ').length >= 2'));
  await g.change(() => hit('previewed table style', pick), 'apply style from mini table');
  assert.equal((await table()).styleId.toUpperCase(), chosen.toUpperCase());
  await g.check(cards + '[aria-pressed=true]', 'dataset.tableStyle', chosen);
  await g.undo();
  assert.equal((await table()).styleId, original.styleId);
  passed('TB-11');
  const initial = (await g.status()).revision;
  const pen = input('画笔线宽 (磅)');
  await valueOf(pen, '2');
  await g.tool('画笔线型');
  await mouseClick('.slide-table-pen-list button[aria-label="虚线"]');
  await g.check(pen, 'value', '2.00');
  assert.equal((await g.status()).revision, initial);
  const overlay = shape(5) + ' .office-slide-table-tool';
  const edge = async row => {
    const cell = await g.box(surface(1) + ' td[data-slide-cell="5:cell:' + row + ':0"]');
    const point = { x: cell.right, y: cell.y + cell.height / 2 };
    await g.mouse('mouseMoved', point);
    await g.wait(overlay + '[data-table-tool-edge="column:1:' + row + '"]', 'highlight single edge of row ' + row);
    await g.change(async () => {
      await g.mouse('mousePressed', point);
      await g.mouse('mouseReleased', point);
    }, 'commit one border segment');
  };
  await g.tool('绘制边框');
  for (const row of [1, 2]) {
    await g.wait(overlay + '[data-table-tool=border]', 'keep drawing');
    await edge(row);
    const penLine = (await value(row, 0)).borders.right;
    assert.equal(penLine.width, 2);
    assert.equal(penLine.dash, 'dash');
    assert.deepEqual((await value(row, 1)).borders.left, penLine);
  }
  await g.cancel();
  await g.tool('擦除边框');
  await g.wait(overlay + '[data-table-tool=erase]', 'use segment eraser');
  await shot('ribbon-table-pen');
  await edge(1);
  assert.equal((await value(1, 0)).borders.right.kind, 'none');
  assert.equal((await value(1, 1)).borders.left.kind, 'none');
  assert.equal((await value(2, 0)).borders.right.width, 2);
  assert.equal((await value(1, 0)).text, 'North Pier');
  await g.cancel();
  await g.undo();
  assert.equal((await value(1, 0)).borders.right.width, 2);
  await mouseClick(first);
  await g.tab('表格样式');
  await g.check(pen, 'value', '2.00');
  passed('TB-12', 'TB-13');
  const color = () => value(1, 0).then(cell => cell.textBody.paragraphs[0].runs[0].color);
  await g.set(input('文字填充'), '#cd321f');
  assert.equal((await color()).toLowerCase(), '#cd321f');
  assert.deepEqual((await value(1, 0)).fill, original.rows[1].cells[0].fill);
  assert.deepEqual((await value(1, 1)).textBody, original.rows[1].cells[1].textBody);
  await g.undo();
  passed('TB-14');
}

export async function checkRibbonParagraph(context) {
  const { evaluate, hit, mouseClick, passed, ui, until, waitForForm } = context;
  const g = await driver(context, ribbonObjects[0]);
  await hit('choose title', shape(2));
  const button = name => '[role=menuitem][aria-label="' + name + '"]';
  const paragraph = async () => (await g.drawing('2')).textBody.paragraphs[0];
  const start = await paragraph();
  const change = name => g.change(() => g.tool(name), name);
  const submit = async (number, type) => {
    await g.wait(form, 'edit ' + number);
    await g.change(() => evaluate('(() => {const f=' + ui(form)
      + '; f.querySelector("input").value=' + JSON.stringify(number)
      + (type ? ';f.querySelector("select").value=' + JSON.stringify(type) : '')
      + '; f.requestSubmit()})()'), 'commit paragraph properties');
    await waitForForm();
  };
  await change('增加缩进');
  assert.equal((await paragraph()).marginLeft, (start.marginLeft ?? 0) + 18);
  await change('减少缩进');
  assert.equal((await paragraph()).marginLeft ?? 0, start.marginLeft ?? 0);
  assert.equal((await paragraph()).indent, start.indent);
  await change('切换项目符号');
  assert.equal((await paragraph()).bullet.kind, 'character');
  await change('增加缩进');
  assert.equal((await paragraph()).level, 1);
  await change('减少缩进');
  await g.check(action('减少缩进'), 'disabled', true);
  const revision = (await g.status()).revision;
  await g.tool('编号样式');
  await hit('set start at', button('设置起始编号'));
  assert.equal((await g.status()).revision, revision);
  await submit('3');
  assert.equal((await paragraph()).bullet.explicitStart, 3);
  await g.undo();
  assert.equal((await paragraph()).bullet.kind, 'character');
  assert.equal((await paragraph()).level ?? 0, 0);
  await change('切换项目符号');
  passed('HM-06', 'HM-07');
  await g.tool('常用行距');
  await g.change(() => hit('select one and half', button('1.5 倍')), 'set 150%');
  assert.deepEqual((await paragraph()).lineSpacing, { kind: 'percent', value: 150 });
  await g.tool('行距');
  await submit('40', 'points');
  await g.tool('行距');
  await g.check(form + ' input', 'value', '40');
  await g.check(form + ' select', 'value', 'points');
  await g.cancel();
  assert.equal((await paragraph()).runs[0].fontSize, start.runs[0].fontSize);
  await g.undo();await g.undo();
  passed('HM-08');
  const next = await g.drawing('3');
  await mouseClick(action('格式刷'));
  await g.wait('.document-body[data-slide-brush=format]', 'start painter');
  await g.cancel();
  await g.check(action('格式刷'), 'ariaPressed', 'false');
  await mouseClick(action('格式刷'));
  await g.change(() => mouseClick(shape(3) + ' .slide-text-paragraph span'), 'apply formatting to the next shape');
  assert.equal((await g.drawing('3')).text, next.text);
  await g.undo();
  passed('HM-01');
  await g.tool('查找');
  await g.wait(form + ' input', 'find content, not commands');
  await evaluate('(() => {const f=' + ui(form) + ';f.querySelector("input").value="North Pier";f.requestSubmit()})()');
  await g.wait('[role=menuitem]', 'select a search hit');
  await hit('locate the table text', '[role=menuitem]');
  await g.wait(surface(1) + ' td[data-slide-cell="5:cell:1:0"][aria-selected=true]', 'select North Pier');
  await g.tool('选择窗格');
  await hit('select title from pane', '.office-slide-selection-list [data-slide-object="2"] .office-nav-item');
  await g.check(input('字号'), 'value', '34');
  passed('HM-12');
}

export async function checkRibbonDrawing(context) {
  const { evaluate, hit, mouseClick, passed, ui, until, shot } = context;
  const g = await driver(context, ribbonObjects[0]);
  const list = async () => (await g.deck()).slides[0].elements;
  const count = (await list()).length;
  const title = await g.drawing('2');
  const draw = async () => {
    const b = await g.box(surface(1));
    const p = (x, y) => ({x: b.x + b.width*x, y:b.y + b.height*y});
    await g.mouse('mousePressed', p(.70,.89));
    await g.mouse('mouseMoved', p(.78,.92));
    await g.mouse('mouseReleased', p(.9,.96));
  };
  await g.tab('审阅');
  await mouseClick(action('画笔'));
  await g.change(draw, 'draw ink from Review');
  await g.cancel();
  await g.undo();
  assert.equal((await list()).length, count);
  passed('QA-05');
  await g.tab('开始');
  const rectangle = async () => {
    await g.tool('形状');
    await hit('pick rectangle', '.office-slide-shape-picker [data-slide-shape-preset=rect]');
    await g.nextFrame();
  };
  await rectangle();
  await g.cancel();
  assert.equal((await list()).length, count);
  await hit('choose title', shape(2));
  await rectangle();
  await g.change(draw, 'draw from Home');
  assert.equal((await list()).length, count + 1);
  assert.deepEqual((await g.drawing('2')).fill, title.fill);
  await g.undo();
  passed('HM-09');
  await hit('select heading', shape(2));
  await g.tab('绘图工具');
  await shot('ribbon-draw');
  const order = async () => (await list()).map(item => item.id);
  const initial = await order();
  await g.change(() => mouseClick(action('上移一层')), 'move a single drawing up by one');
  assert.equal((await order()).indexOf('2'), initial.indexOf('2') + 1);
  await g.undo();
  assert.deepEqual(await order(), initial);
  await g.set(input('宽度 (厘米)'), '29.50');
  const resized = await g.drawing('2');
  assert.equal(resized.bounds.width, 295 * 36000);
  assert.equal(resized.bounds.x, title.bounds.x);
  assert.equal(resized.bounds.y, title.bounds.y);
  assert.equal(resized.rotation, title.rotation);
  await g.undo();
  assert.deepEqual((await g.drawing('2')).bounds, title.bounds);
  await rectangle();
  await g.change(draw, 'draw another rectangle from Drawing Tools');
  await g.undo();
  passed('TX-06', 'TX-07', 'TX-08');
}

export async function checkRibbonEffects(context) {
  const { call, evaluate, hit, passed, saveDocument, reopenSavedOffice, ui, until, waitForForm } = context;
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'no-preference' }] });
  const g = await driver(context, ribbonObjects[0]);
  await hit('choose title', shape(2));
  await g.tab('动画');
  const effects = async () => (await g.deck()).slides[0].animations;
  const card = name => ribbon + '[data-animation-preset="' + name + '"]';
  const names = ['blinds', 'wipe', 'box', 'crawl-in', 'strips', 'diamond', 'wheel'];
  const checkPreview = async name => {
    const prop = name === 'crawl-in' ? 'translate' : 'clipPath';
    await until(() => evaluate(ui(shape(2)) + '.getAnimations().some(a => new Set(a.effect.getKeyframes().map(f => f.' + prop + ')).size > 1)'),
      'preview ' + name + ' with distinct keyframes');
    await g.tool('停止动画预览');
  };
  for (const name of names) {
    await g.change(() => hit('choose ' + name, card(name)), 'add ' + name);
    await checkPreview(name);
    await g.check(card(name), 'ariaPressed', 'true');
  }
  const verify = async () => assert.deepEqual((await effects()).map(e => [e.preset, e.targetShapeId]), names.map(p => [p, '2']));
  await verify();
  await saveDocument();
  await reopenSavedOffice(ribbonObjects[0], '.slide-surface');
  await verify();
  await g.edit();
  await hit('reselect title', shape(2));
  await g.tab('动画');
  await g.tool('预览动画');
  await checkPreview('wheel');
  passed('AN-03');
  await g.tool('动画属性');
  await g.check(form + ' input[aria-label="重复次数"]', 'value', '1');
  await g.cancel();
  const build = async value => {
    await g.tool('文本属性');
    await g.wait(form + ' select', 'select text grouping');
    await g.change(() => evaluate('(() => {const f=' + ui(form) + ';f.querySelector("select").value="' + value
      + '";f.requestSubmit()})()'), 'change build');
    await waitForForm();
  };
  await build('p');
  assert.equal((await effects()).at(-1).paragraphBuild, 'p');
  await g.tool('文本属性');
  await g.check(form + ' select', 'value', 'p');
  await g.cancel();
  await build('whole');
  assert.equal((await effects()).at(-1).paragraphBuild, undefined);
  await hit('choose subtitle without animations', shape(3));
  await g.check(action('文本属性'), 'disabled', true);
  passed('AN-06');
  await g.change(() => hit('same name on another object', card('wheel')), 'add second wheel');
  await hit('reselect first', shape(2));
  await g.change(() => g.tool('删除动画'), 'remove only title wheel');
  assert.deepEqual((await effects()).filter(item => item.preset === 'wheel').map(item => item.targetShapeId), ['3']);
  await hit('choose unanimated footer', shape(4));
  await g.check(action('删除动画'), 'disabled', true);
  await g.tool('选择要删除的动画');
  await g.wait('[role=menuitem][aria-label*="轮子"]', 'distinguish the remaining wheel');
  await g.cancel();
  assert.equal((await effects()).length, names.length);
  passed('AN-07');
}

async function submitRibbonForm(context, g, values) {
  const { evaluate, ui, waitForForm } = context;
  await g.wait(form, 'open the properties');
  await g.change(() => evaluate('(() => {const f=' + ui(form)
    + ';const inputs=Array.from(f.querySelectorAll("input,select,textarea"));'
    + JSON.stringify(values) + '.forEach((v,i)=>{ if(v!==null)inputs[i].value=v }); f.requestSubmit()})()'), 'apply ' + values.join(' '));
  await waitForForm();
}

export async function checkRibbonGallery(context) {
  const { hit, passed, saveDocument, reopenSavedOffice, shot } = context;
  const g = await driver(context, ribbonObjects[0]);
  const original = await g.drawing('2');
  const first = async () => (await g.drawing('2')).textBody.paragraphs[0].runs[0];
  const elements = async () => (await g.deck()).slides[0].elements;
  const n = (await elements()).length;
  await hit('choose title', shape(2));
  await g.tab('文本工具');
  await g.wait(action('蓝色艺术字'), 'show WordArt presets');
  await g.change(() => g.tool('蓝色艺术字'), 'apply to existing text');
  assert.equal((await first()).textOutline.color.toUpperCase(), '#133E67');
  assert.equal((await g.drawing('2')).text, original.text);
  assert.equal((await elements()).length, n);
  assert.deepEqual((await g.drawing('2')).bounds, original.bounds);
  await g.undo();
  assert.deepEqual((await g.drawing('2')).textBody, original.textBody);
  passed('TX-03');
  await g.tool('文字轮廓');
  await submitRibbonForm(context, g, ['#ff0000', '2']);
  assert.equal((await first()).textOutline.color.toLowerCase(), '#ff0000');
  await g.tab('绘图工具');
  await g.wait(action('蓝色形状样式'), 'show shape styles');
  await g.change(() => g.tool('蓝色形状样式'), 'apply a fill and a line as one command');
  const styled = await g.drawing('2');
  assert.equal(styled.fill.color.toUpperCase(), '#27679D');
  assert.equal(styled.line.color.toUpperCase(), '#133E67');
  assert.equal(styled.text, original.text);
  await g.check(action('蓝色形状样式'), 'ariaPressed', 'true');
  assert.equal((await first()).textOutline.color.toLowerCase(), '#ff0000');
  await shot('ribbon-shape-styles');
  await g.undo();
  assert.deepEqual((await g.drawing('2')).line, original.line);
  assert.equal((await first()).textOutline.color.toLowerCase(), '#ff0000');
  await g.undo();
  assert.deepEqual((await g.drawing('2')).textBody, original.textBody);
  passed('TX-04', 'TX-05');
  await g.tab('插入');
  await g.tool('新建图示');
  await submitRibbonForm(context, g, ['North', 'South']);
  const diagram = (await elements()).at(-1);
  assert.equal(diagram.type, 'diagram');
  assert.deepEqual(diagram.diagram.nodes.filter(item => item.editable).map(item => item.text), ['North', 'South']);
  assert.equal((await g.drawing('2')).text, original.text);
  await g.undo();
  assert.equal((await elements()).length, n);
  passed('IN-02');
  await g.tab('插入');
  await g.tool('图标');
  await g.change(() => hit('insert offline star', '[role=menuitem][aria-label="星形"]'), 'embed a local icon');
  const picture = (await elements()).at(-1);
  assert.equal(picture.type, 'image');
  assert.equal(picture.bounds.width, picture.bounds.height);
  await g.undo();
  assert.equal((await elements()).length, n);
  passed('IN-03');
  await g.tab('插入');
  await g.tool('插入对象');
  await g.wait('[role=menuitem][aria-label*="不能在幻灯片内编辑"]', 'state the attachment limitation');
  await g.cancel();
  assert.equal((await elements()).length, n);
  passed('IN-08');
  await g.tool('插入公式');
  await g.check(form + ' input', 'value', 'x^2/2');
  await g.cancel();
  const fraction = async () => {
    await g.tool('常用公式结构');
    await hit('fraction', '[role=menuitem][aria-label="分式"]');
    await g.check(form + ' input', 'value', 'a/b');
  };
  await fraction();
  await g.cancel();
  assert.equal((await elements()).length, n);
  await fraction();
  await submitRibbonForm(context, g, ['x/y']);
  await saveDocument();
  await reopenSavedOffice(ribbonObjects[0], '.slide-surface');
  assert.ok((await elements()).at(-1).textBody.paragraphs[0].runs.some(r => r.math));
  passed('IN-04');
}

export async function checkRibbonLinks(context) {
  const { call, evaluate, hit, passed, saveDocument, reopenSavedOffice, ui } = context;
  const g = await driver(context, ribbonObjects[0]);
  await g.tab('审阅');
  const revision = (await g.status()).revision;
  for (const path of ['审阅', '文件']) {
    if (path === '审阅') await g.tool('文档加密');
    else {
      await hit('open file menu', '.office-file-menu');
      await hit('choose protection', '[role=menuitem][aria-label="保护演示文稿副本"]');
    }
    await g.wait('.office-package-protection[open][aria-label="保护演示文稿副本"]', 'encrypt a copy');
    await g.cancel();
  }
  assert.equal((await g.status()).revision, revision);
  passed('RV-07');
  await g.tab('插入');
  await hit('choose title', shape(2));
  await g.tool('对象超链接');
  const url = 'https://example.org/slide', word = 'https://example.com/station';
  await submitRibbonForm(context, g, [url]);
  const editor = shape(2) + ' ' + slideTextEditor;
  await context.mouseClick(shape(2) + ' .slide-text-paragraph span');
  for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: 'F2', code: 'F2', windowsVirtualKeyCode: 113 });
  await g.wait(editor, 'start range selection');
  await evaluate(selectSlideText(ui(editor), 9, 16));
  await g.wait(action('文字超链接'), 'offer link only on the selection');
  await g.tool('文字超链接');
  await submitRibbonForm(context, g, [word]);
  const verify = async () => {
    const title = await g.drawing('2');
    assert.equal(title.clickAction.target, url);
    assert.deepEqual(title.textBody.paragraphs[0].runs.map(run => [run.text, run.hyperlink?.target]),
      [['Editable ', undefined], ['station', word], [' table', undefined]]);
  };
  await verify();
  await saveDocument();
  await reopenSavedOffice(ribbonObjects[0], '.slide-surface');
  await verify();
  passed('IN-07');
}

export const ribbonDesign = ['pptx-54-theme-gallery-and-font-replacement.pptx'];

export async function checkRibbonDesign(context) {
  const { saveDocument, reopenSavedOffice, passed } = context;
  const g = await driver(context, ribbonDesign[0]);
  await g.tab('设计');
  const page = async () => (await g.deck()).slides[0];
  const palette = async () => (await g.deck()).masters[0].theme.colors;
  const initial = await page();
  const before = await palette();
  await g.tool('自定义主题');
  await g.check(form + ' input[type=color]', 'value', before.accent1.toLowerCase());
  await g.cancel();
  assert.deepEqual(await palette(), before);
  await g.tool('自定义主题');
  await submitRibbonForm(context, g, ['#285ba9']);
  assert.equal((await palette()).accent1.toLowerCase(), '#285ba9');
  await g.tool('统一字体');
  await submitRibbonForm(context, g, ['Verdana']);
  const fonts = async () => (await g.deck()).masters[0].theme.fonts;
  assert.equal((await fonts()).minorLatin, 'Verdana');
  await g.change(() => g.tool('隐藏背景图形'), 'hide master drawings');
  await g.check(action('隐藏背景图形'), 'ariaPressed', 'true');
  assert.ok(initial.inheritedElements.some(o => o.inheritedFrom === 'master'));
  const check = async () => {
    const p = await page();
    assert.equal(p.showMasterShapes, false);
    assert.ok(!p.inheritedElements.some(o => o.inheritedFrom === 'master'));
    assert.deepEqual(p.elements.map(o => o.id), initial.elements.map(o => o.id));
    assert.equal((await g.deck()).slides[1].showMasterShapes, true);
    assert.equal((await palette()).accent1.toLowerCase(), '#285ba9');
    assert.equal((await fonts()).minorLatin, 'Verdana');
  };
  await check();
  await g.undo();
  assert.ok((await page()).inheritedElements.some(o => o.inheritedFrom === 'master'));
  await g.redo();
  await saveDocument();
  await reopenSavedOffice(ribbonDesign[0], '.slide-surface');
  await check();
  passed('DS-02', 'DS-05', 'DS-07');
}

export async function checkRibbonBackground(context) {
  const { hit, passed, valueOf, shot } = context;
  const g = await driver(context, ribbonObjects[0]);
  await g.tab('设计');
  await g.tool('设置背景格式');
  const panel = '.office-slide-background-picker';
  const color = panel + ' input[aria-label="背景颜色"]';
  const type = panel + ' select[aria-label="填充类型"]';
  await g.check(color, 'value', '#f6f8f9');
  await hit('dock editor', panel + ' button[aria-label="固定到右侧"]');
  await g.wait('.office-docked-background', 'keep panel in inspector');
  await g.check(type, 'value', 'solid');
  await g.check(panel + ' input[aria-label="透明度（%）"]', 'value', '0');
  await valueOf(type, 'gradient');
  await valueOf(panel + ' input[aria-label="渐变角度"]', '42');
  await valueOf(color, '#113366');
  await g.page(2);
  await g.check(type, 'value', 'solid');
  assert.notEqual(await g.prop(color, 'value'), '#113366');
  await g.page(1);
  await valueOf(type, 'gradient');
  await valueOf(panel + ' input[aria-label="渐变角度"]', '42');
  await valueOf(color, '#113366');
  await shot('ribbon-background');
  const backgrounds = async () => (await g.deck()).slides.map(p => p.directBackground?.fill);
  const before = await backgrounds();
  await g.change(() => hit('apply to all', panel + ' button[aria-label="全部应用"]'), 'apply a single batch');
  assert.ok((await backgrounds()).every(fill => fill.kind === 'gradient' && fill.angle === 42 && fill.stops[0].color.toUpperCase() === '#113366'));
  passed('DS-06');
  await g.page(2);
  await g.change(() => hit('reset only second', panel + ' button[aria-label="重置本页背景"]'), 'clear direct background');
  assert.deepEqual((await backgrounds()).map(v => v?.kind), ['gradient', undefined, 'gradient']);
  await g.undo();
  assert.ok((await backgrounds()).every(fill => fill.kind === 'gradient'));
  await g.undo();
  assert.deepEqual(await backgrounds(), before);
  passed('DS-08');
}

export async function checkRibbonShow(context) {
  const { hit, passed, until, evaluate, ui, valueOf, shot } = context;
  const g = await driver(context, ribbonObjects[0]);
  await g.tab('放映');
  await g.wait(ribbon + '.office-slide-display', 'show display selector');
  await until(() => evaluate('Boolean(' + ui(ribbon + '.office-slide-display option') + ')'), 'list local display targets');
  const before = (await g.status()).revision;
  await g.tool('演讲者视图');
  await g.wait(form + ' select[aria-label="放映屏幕"]', 'check display');
  await g.cancel();
  assert.ok(!await g.existing(stage));
  passed('SH-01');
  const dialog = '.office-slide-countdown[open]';
  await g.page(2);
  const start = async seconds => {
    await g.tool('倒计时');
    await valueOf(dialog + ' input[aria-label="分"]', '0');
    await valueOf(dialog + ' input[aria-label="秒"]', String(seconds));
    await hit('start countdown', dialog + ' button[type=submit]');
    await g.wait(dialog + ' output:not([hidden])', 'display remaining seconds');
  };
  await start(10);
  await g.cancel();
  assert.ok(!await g.existing(stage));
  await start(1);
  await g.check(stage, 'dataset.slideId', '257');
  await hit('close show', close);
  assert.equal((await g.status()).revision, before);
  passed('SH-05');
  const choice = name => '[role=menuitem][aria-label="' + name + '"]';
  await g.tool('自定义放映');
  await hit('new show', choice('新建放映方案'));
  await submitRibbonForm(context, g, ['Review', '3,1']);
  const order = async () => (await g.deck()).customShows[0].slideIds;
  assert.deepEqual(await order(), ['258', '256']);
  await g.tool('自定义放映');
  await hit('play show', choice('放映 · Review'));
  await g.check(stage, 'dataset.slideId', '258');
  await evaluate(ui(stage) + '.click()');
  await g.check(stage, 'dataset.slideId', '256');
  await hit('close', close);
  await g.tool('自定义放映');
  await hit('edit show', choice('编辑 · Review'));
  await submitRibbonForm(context, g, ['Review', '1,3']);
  assert.deepEqual(await order(), ['256', '258']);
  assert.deepEqual((await g.deck()).slides.map(s => s.id), ['256', '257', '258']);
  passed('SH-04');
  await g.tab('视图');
  await g.page(1);
  await g.tool('重排窗口');
  await hit('dock vertically', choice('垂直平铺'));
  const second = '.office-slide-companion[open]';
  const next = second + ' button[aria-label="下一页"]:not(:disabled)';
  await g.wait('.office-workspace .office-slide-docked-view[open]', 'dock second view');
  for (const n of [2, 3]) {
    await hit('next in companion', next);
    await g.wait(second + ' .slide-surface[data-document-page="' + n + '"]:not([hidden])', 'second view page ' + n);
  }
  await g.wait('.office-center ' + surface(1), 'keep main page');
  await shot('ribbon-docked');
  await hit('restore floating', second + ' button[aria-label="恢复浮动窗口"]');
  await until(() => evaluate('!' + ui('.office-workspace .office-slide-docked-view')), 'undock');
  await hit('close only second view', second + ' button[aria-label="关闭"]');
  await g.wait(surface(1), 'unchanged primary page');
  passed('VW-06');
}

export async function checkRibbonChart(context) {
  const { hit, passed, valueOf, shot, saveDocument, reopenSavedOffice } = context;
  const g = await driver(context, ribbonObjects[0]);
  await g.page(2);
  await hit('chart', shape(5, 2));
  await g.tab('图表工具');
  const pick = ribbon + '.office-chart-current';
  const chart = async () => (await g.deck()).slides[1].elements.find(item => item.id === '5');
  const original = await chart();
  const read = async () => (await chart()).chartAppearance;
  await valueOf(pick, 'point::1:0');
  await g.check(action('设置所选内容格式'), 'disabled', false);
  await g.tool('设置所选内容格式');
  await submitRibbonForm(context, g, ['#bb2377']);
  assert.deepEqual((await read()).series[1].pointColors, { 0: '#BB2377' });
  assert.deepEqual((await chart()).series, original.series);
  await valueOf(pick, 'point::1:0');
  await g.change(() => g.tool('重置所选内容格式'), 'clear the single point');
  assert.deepEqual((await read()).series, original.chartAppearance.series);
  await valueOf(pick, 'series::0:');
  await g.tool('设置所选内容格式');
  await g.wait(form + ' input[aria-label="系列填充"]', 'switch from point to series');
  await g.cancel();
  passed('CH-03');
  await g.wait(action('渐变') + ' canvas', 'render gradients in the top bar');
  await g.change(() => g.tool('渐变'), 'apply native style 26');
  assert.equal((await read()).style, 26);
  await g.check(action('渐变'), 'ariaPressed', 'true');
  await shot('ribbon-chart');
  await g.undo();
  assert.equal((await read()).style, original.chartAppearance.style);
  passed('CH-04');
  await g.change(() => g.tool('紧凑绘图区'), 'apply compact layout');
  assert.equal((await read()).layout.width, .65);
  assert.deepEqual((await chart()).series, original.series);
  await g.undo();
  assert.deepEqual((await read()).layout, original.chartAppearance.layout);
  passed('CH-06');
  const revision = (await g.status()).revision;
  await g.tool('选择数据');
  const panel = '.office-chart-source-menu';
  await g.wait(panel + ' select', 'open series references');
  for (const item of original.series) {
    await valueOf(panel + ' select', String(item.index));
    assert.ok((await g.prop(panel, 'textContent')).includes(item.valueFormula));
  }
  await g.cancel();
  assert.equal((await g.status()).revision, revision);
  await g.check(action('编辑图表数据'), 'disabled', false);
  passed('CH-07');
  await g.set(ribbon + 'select[aria-label="图表类型"]', 'line');
  const verify = async () => {
    const changed = await chart();
    assert.equal(changed.chartType, 'line');
    const project = c => c.series.map(({ name, categories, values }) => ({ name, categories, values }));
    assert.deepEqual(project(changed), project(original));
    assert.deepEqual(changed.chartAppearance.legend, original.chartAppearance.legend);
  };
  await verify();
  await saveDocument();
  await reopenSavedOffice(ribbonObjects[0], '.slide-surface');
  await verify();
  passed('CH-05');
}

async function chooseLocal(context, path) {
  const { evaluate, until, ui, project } = context;
  const picker = '.path-picker[open]';
  const address = ui(picker + ' .path-picker-toolbar input');
  const row = ui(picker + ' .path-picker-row[data-path=' + JSON.stringify(path) + ']');
  await until(() => evaluate('Boolean(' + address + ')'), 'open file picker');
  await evaluate('(() => {const field=' + address + ';field.value=' + JSON.stringify(project) + ';field.form.requestSubmit()})()');
  await context.waitForFolder(project);
  await until(() => evaluate('Boolean(' + row + ')'), 'list local file ' + path);
  await evaluate(row + '.click()');
  await until(() => evaluate('!' + ui(picker + ' .path-picker-accept') + '.disabled'), 'enable file selection');
  await evaluate(ui(picker + ' .path-picker-accept') + '.click()');
  await until(() => evaluate('!' + ui(picker)), 'close local picker');
}

export async function checkRibbonFiles(context) {
  const { project, hit, passed } = context;
  const path = join(project, 'local-picture.png');
  const canvas = createCanvas(188, 84);
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#237686';
  ctx.fillRect(0, 0, 188, 84);
  writeFileSync(path, canvas.toBuffer('image/png'));
  const g = await driver(context, ribbonPictures[0]);
  const count = async () => (await g.deck()).slides[0].elements.length;
  const title = await g.drawing('2');
  const image = await g.drawing('6');
  const n = await count();
  const cancel = async name => {
    const before = (await g.status()).revision;
    await g.tool(name);
    await g.wait('.path-picker[open]', 'pick a file');
    await g.cancel();
    assert.equal((await g.status()).revision, before);
  };
  const choose = async name => g.change(async () => { await g.tool(name); await chooseLocal(context, path) }, name);
  await hit('choose title', shape(2));
  await cancel('图片');
  await choose('图片');
  assert.equal(await count(), n + 1);
  assert.deepEqual((await g.drawing('2')).fill, title.fill);
  await g.undo();
  passed('HM-11');
  await hit('choose original', shape(6));
  await g.tab('图片工具');
  await cancel('图片');
  await choose('图片');
  assert.equal(await count(), n + 1);
  assert.equal((await g.drawing('6')).resourceId, image.resourceId);
  await g.undo();
  await hit('choose original again', shape(6));
  await g.tab('图片工具');
  await cancel('替换图片');
  await choose('替换图片');
  assert.equal(await count(), n);
  assert.notEqual((await g.drawing('6')).resourceId, image.resourceId);
  await g.undo();
  assert.equal((await g.drawing('6')).resourceId, image.resourceId);
  passed('PI-07');
}

export async function checkRibbonProof(context) {
  const { tree, project, hit, passed, saveDocument, reopenSavedOffice, evaluate, ui, call } = context;
  const name = ribbonObjects[0], path = join(project, name);
  const other = join(project, 'review-copy.pptx');
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const d = createPptxDocumentSession(path, readFileSync(path));
  const phrase = '臺灣與漢字 / ABC 123';
  d.apply({ kind: 'presentation.setShapeText', shapeId: '2', slideId: '256', paragraphs: [{ runs: [{ text: phrase, fontSize: 34, bold: true }] }] });
  writeFileSync(path, d.serialize());
  d.apply({ kind: 'presentation.setShapeText', shapeId: '2', slideId: '257', paragraphs: [{ runs: [{ text: 'Updated station' }] }] });
  const source = d.serialize();
  d.close();
  writeFileSync(other, source);
  const g = await driver(context, name);
  const revision = (await g.status()).revision;
  await g.tab('审阅');
  await g.tool('文档比对');
  await g.wait('.path-picker[open]', 'choose a comparison copy');
  await g.cancel();
  assert.equal((await g.status()).revision,revision);
  await g.tool('文档比对');
  await chooseLocal(context, other);
  const panel = '.office-slide-comparison[open]';
  await g.wait(panel + ' [data-page="2"]', 'show altered slide');
  assert.equal(await g.prop(panel + ' .slide-comparison-body', 'childElementCount'), 1);
  assert.ok((await g.prop(panel, 'textContent')).includes('Updated station'));
  const colors=await evaluate('Array.from('+ui(panel+' [data-page="2"]')+'.querySelectorAll("span"),n=>getComputedStyle(n).backgroundColor)');
  assert.equal(colors.length,2);
  assert.notEqual(colors[0],colors[1]);
  await hit('locate difference', panel + ' [data-page="2"] button');
  await g.wait(surface(2), 'jump to changed title');
  assert.equal((await g.status()).revision, revision);
  assert.deepEqual(readFileSync(other), Buffer.from(source));
  passed('RV-05');
  await g.page(1);
  await g.tab('审阅');
  await context.mouseClick(shape(2) + ' .slide-text-paragraph span');
  const editor = shape(2) + ' ' + slideTextEditor;
  for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: 'F2', code: 'F2', windowsVirtualKeyCode: 113 });
  await g.wait(editor, 'select Chinese characters');
  await evaluate(selectSlideText(ui(editor), 0, 5));
  await g.nextFrame();
  await g.change(() => g.tool('繁转简'), 'convert selected Chinese characters');
  const converted = await g.drawing('2');
  assert.equal(converted.text, '台湾与汉字 / ABC 123');
  assert.equal(converted.textBody.paragraphs[0].runs[0].bold, true);
  await g.painted();
  await g.cancel();
  await g.undo();
  assert.equal((await g.drawing('2')).text, phrase);
  passed('RV-06');
  await g.tab('审阅');
  await g.change(() => g.tool('定稿'), 'mark a test copy final');
  const banner='.office-slide-final:not([hidden])';
  await g.wait(banner, 'display marked final status');
  await g.undo();
  await context.until(async()=>!await g.existing(banner),'undo marked final');
  await g.redo();
  await g.wait(banner,'redo marked final');
  await saveDocument();
  await reopenSavedOffice(name, '.slide-surface');
  await g.wait('.office-slide-final:not([hidden])', 'read persisted final flag');
  await g.edit();
  await g.change(() => hit('resume editing', '.office-slide-final button'), 'remove final marker');
  await hit('select restored title', shape(2));
  await g.tab('开始');
  await g.change(() => g.tool('增大字号'), 'edit after unmarking final');
  assert.equal((await g.drawing('2')).textBody.paragraphs[0].runs[0].fontSize, 36);
  await saveDocument();
  await reopenSavedOffice(name,'.slide-surface');
  assert.equal(await g.existing(banner),false);
  assert.equal((await g.drawing('2')).textBody.paragraphs[0].runs[0].fontSize,36);
  passed('RV-08');
}

export async function checkRibbonLocal(context) {
  const { call, evaluate, hit, passed, ui, until } = context;
  const g = await driver(context, ribbonObjects[0]);
  const elements = async () => (await g.deck()).slides[0].elements;
  const original = await elements();
  const title = await g.drawing('2');
  await hit('title', shape(2));
  await g.tool('文本框');
  await g.wait('.document-body[data-slide-draw-tool=textBox]', 'start a box from Home');
  const b = await g.box(surface(1));
  const p = (x, y) => ({ x: b.x + x * b.width, y: b.y + y * b.height });
  await g.mouse('mousePressed', p(.16, .76));
  await g.mouse('mouseMoved', p(.61, .84));
  await g.mouse('mouseReleased', p(.61, .84));
  const placed = surface(1) + ' [data-slide-text-placement] ' + slideTextEditor;
  await g.wait(placed, 'focus the new text box');
  await call('Input.insertText', { text: 'Local textbox' });
  await g.change(async () => {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent', { type, key:'Enter', code:'Enter', windowsVirtualKeyCode:13, modifiers:2 });
  }, 'commit placed text');
  await g.cancel();
  assert.equal((await elements()).length, original.length + 1);
  const added = (await elements()).find(item => item.text === 'Local textbox');
  await hit('select placed text', shape(added.id));
  assert.equal((await g.drawing('2')).text, title.text);
  await g.undo();
  assert.equal((await elements()).length, original.length);
  passed('HM-10');
  await g.tab('开始');
  // Keep the real system clipboard untouched while exercising native object serialization.
  await evaluate('Object.defineProperty(navigator,"clipboard",{configurable:true,value:{items:[],async write(items){this.items=items},async read(){return this.items}}});true');
  try {
    await hit('choose title to copy', shape(2));
    const revision = (await g.status()).revision;
    await g.tool('复制');
    await until(() => evaluate('navigator.clipboard.items.length === 1'), 'serialize selection into private clipboard');
    await g.tool('粘贴选项');
    await g.wait('[role=menuitem][aria-label="粘贴对象"]', 'offer object paste');
    await g.cancel();
    assert.equal((await g.status()).revision, revision);
    await g.change(() => g.tool('粘贴'), 'paste once');
    assert.equal((await elements()).length, original.length + 1);
    await g.undo();
    assert.equal((await elements()).length, original.length);
    await evaluate('navigator.clipboard.items=[]');
    await g.tool('粘贴');
    await g.nextFrame();
    assert.equal((await elements()).length, original.length);
    await g.cancel();
    passed('HM-02');
  } finally { await evaluate('delete navigator.clipboard') }
}

export async function checkRibbonModes(context) {
  const { call, evaluate, hit, passed, mousePoint, ui, until } = context;
  const g = await driver(context, ribbonObjects[0]);
  const option = key => ribbon + '[data-transition-preset="' + key + '"]';
  await g.tab('切换');
  await g.check(option('none'), 'ariaPressed', 'true');
  await g.change(() => hit('apply fade', option('fade')), 'give first slide a transition');
  await g.check(option('fade'), 'ariaPressed', 'true');
  await g.page(1);
  const status = await g.status();
  const at = await mousePoint('.office-nav [data-slide-number="2"]');
  for (const type of ['mousePressed', 'mouseReleased']) {
    await call('Input.dispatchMouseEvent', { type, ...at, button: 'left', buttons: type === 'mousePressed' ? 1 : 0, clickCount: 1, modifiers: 4 });
  }
  await g.wait(surface(2), 'move to second slide without clearing first');
  await g.check(option('none'), 'ariaPressed', 'false');
  await g.check(option('fade'), 'ariaPressed', 'false');
  await g.tool('切换图库');
  await g.wait('.office-slide-transition-gallery .office-slide-gallery-mixed', 'show mixed transition status');
  assert.ok(!await g.existing('.office-slide-transition-gallery [aria-pressed=true]'));
  await g.cancel();
  assert.equal((await g.status()).revision, status.revision);
  passed('TR-03');
  await g.tab('视图');
  await g.page(2);
  await g.tool('幻灯片浏览');
  const second = '.office-slide-sorter[open] [data-sorter-slide="257"]';
  await g.wait(second, 'select current slide in sorter');
  await evaluate(ui(second) + '.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}))');
  await g.wait(surface(2), 'go back to main editor');
  await g.tool('备注页');
  await g.wait('.office-slide-notes-page[open] textarea', 'open notes');
  await g.cancel();
  await g.tool('阅读视图');
  await g.wait('.document-mode[aria-label="编辑"]:not([aria-busy])', 'enter reading mode');
  await g.wait(surface(2), 'read second page');
  await hit('back to normal editing view', '.document-mode[aria-label="编辑"]');
  await g.wait('.document-mode[aria-label="只读"]:not([aria-busy])', 'resume editing the same slide');
  await g.wait(surface(2), 'preserve active page');
  passed('VW-03');
  await g.tab('视图');
  for (const name of ['标尺','网格','属性窗格']) {
    const active = await g.prop(action(name), 'ariaPressed');
    assert.ok(['true','false'].includes(active), name);
    await g.tool(name);
    await g.check(action(name), 'ariaPressed', active === 'true' ? 'false' : 'true');
    await g.tool(name);
    await g.check(action(name), 'ariaPressed', active);
  }
  await g.change(() => g.tool('显示参考线'), 'turn on guides');
  const guides = await evaluate('document.querySelectorAll(' + JSON.stringify(surface(2) + ' [data-slide-guide-index]') + ').length');
  assert.ok(guides > 0);
  await g.change(() => g.tool('显示参考线'), 'hide guides');
  await g.change(() => g.tool('显示参考线'), 'restore guides');
  await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(surface(2) + ' [data-slide-guide-index]') + ').length === ' + guides), 'no duplicated guides');
  passed('VW-05');
}

export async function checkRibbonBuild(context) {
  const { tree, project, hit, passed } = context;
  const name = ribbonPictures[0], path = join(project, name);
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const d = createPptxDocumentSession(path, readFileSync(path));
  const slideId = '256', shapeId = '2';
  d.apply({ kind: 'presentation.setShapeText', slideId, shapeId,
    paragraphs: ['First','Second'].map(text => ({ runs: [{ text }] })) });
  d.apply({ kind: 'presentation.addAnimation', slideId, shapeId, preset: 'fly-in' });
  writeFileSync(path, d.serialize());
  d.close();
  const g = await driver(context, name);
  await hit('title with two paragraphs', shape(2));
  assert.equal((await g.drawing('2')).textBody.paragraphs.length, 2);
  await g.tab('动画');
  await g.tool('文本属性');
  await submitRibbonForm(context, g, ['p']);
  await g.tool('动画窗格');
  const options = '[data-slide-animation] button[aria-label="动画选项"]';
  for (const value of ['p', 'whole']) {
    if (value === 'whole') {
      await g.tool('文本属性');
      await submitRibbonForm(context, g, ['whole']);
    }
    await hit('read build back in the animation pane', options);
    await g.check(form + ' select[aria-label="文字构建"]', 'value', value);
    await g.cancel();
  }
  await hit('picture without text', shape(6));
  await g.tab('动画');
  await g.check(action('文本属性'), 'disabled', true);
  passed('AN-06');
}


export async function checkRibbonRecord(context) {
  const { evaluate, hit, passed, ui, until, valueOf } = context;
  const g = await driver(context, ribbonObjects[0]);
  const revision = (await g.status()).revision;
  await g.page(2);
  await g.tab('放映');
  const dialog = '.office-slide-recording[open]';
  const bar = '.office-slide-recording-bar';
  const click = name => hit(name, dialog + ' button[aria-label="' + name + '"]');
  const cancel = async () => {
    await g.cancel();
    await until(() => evaluate('!document.querySelector("[data-slide-recording]")'), 'dismiss recording setup');
    assert.ok(await evaluate('window.testCaptures.every(s => !s.active)'));
    await g.wait(surface(2), 'stay on slide two');
    assert.equal((await g.status()).revision, revision);
  };
  // Feed actual MediaRecorder a deterministic moving canvas. Never acquire the machine's display or audio.
  await evaluate(`(() => {
    window.testCaptures = [];
    window.recordingUrl = URL.createObjectURL;
    URL.createObjectURL = function(source) {
      const url = window.recordingUrl.call(URL,source);
      if (source?.type === 'video/webm') window.testRecording = {url,source};
      return url;
    };
    window.testRecordingDenied = false;
    window.testMicRequests = 0;
    Object.defineProperty(navigator.mediaDevices, 'getUserMedia', { configurable:true, value: async () => {
      window.testMicRequests++;
      throw new Error('Audio is not needed for this test');
    }});
    Object.defineProperty(navigator.mediaDevices, 'getDisplayMedia', { configurable:true, value: async opts => {
      if (opts.audio || window.testRecordingDenied) throw new DOMException('Denied', 'NotAllowedError');
      const canvas = document.createElement('canvas');
      canvas.width = 640;
      canvas.height = 360;
      const ctx = canvas.getContext('2d');
      // The synthetic source starts with an opaque scene, like a shared
      // desktop. A delayed timer must not supply a transparent first frame.
      ctx.fillStyle = '#345678';
      ctx.fillRect(0,0,640,360);
      const stream = canvas.captureStream(30);
      window.testCaptures.push(stream);
      let i = 1;
      const id = setInterval(() => {
        if (!stream.active) {clearInterval(id);return}
        ctx.fillStyle = i++ % 2 === 0 ? '#345678' : '#ef9834';
        ctx.fillRect(0,0,640,360);
      }, 33);
      return stream;
    }});
    return true;
  })()`);
  try {
    await g.tool('演讲实录');
    await g.check(dialog + ' input[type=checkbox]', 'checked', false);
    await cancel();
    assert.equal(await evaluate('window.testCaptures.length'), 0);
    await g.tool('屏幕录制');
    await evaluate('window.testRecordingDenied = true');
    await click('选择屏幕与区域');
    await until(() => evaluate(ui(dialog + ' [role=status]') + '?.textContent.includes("未获授权")'), 'explicit permission feedback');
    assert.equal(await evaluate('window.testCaptures.length'), 0);
    await evaluate('window.testRecordingDenied = false');
    const crop = async () => {
      await click('选择屏幕与区域');
      const bound = name => dialog + ' input[aria-label="' + name + '（%）"]';
      await g.wait(bound('左'), 'preview selected display');
      await valueOf(bound('左'), '25');
      await evaluate(ui(bound('左')) + '.dispatchEvent(new Event("input",{bubbles:true}))');
      await g.check(dialog + ' button[aria-label="开始录制"]', 'disabled', true);
      await valueOf(bound('宽'), '50');
      await evaluate(ui(bound('宽')) + '.dispatchEvent(new Event("input",{bubbles:true}))');
      await g.check(dialog + ' button[aria-label="开始录制"]', 'disabled', false);
    };
    await crop();
    await cancel();
    for (const live of [false,true]) {
      if (live) {
        await g.tool('保留放映墨迹');
        await g.check(action('保留放映墨迹'), 'ariaPressed', 'true');
      }
      await g.tool(live ? '演讲实录' : '屏幕录制');
      if (!live) await crop();
      await click('开始录制');
      await g.wait(bar, 'show elapsed time and stop affordance');
      if (live) {
        await g.check(stage, 'dataset.slideId', '257');
        await hit('annotate the recording', '.office-slideshow[open] button[aria-label="放映墨迹笔"]');
        const b = await g.box(stage + ' .slide-surface');
        const pt = (x,y) => ({ x:b.left+b.width*x, y:b.top+b.height*y });
        await g.mouse('mousePressed', pt(.2,.7));
        await g.mouse('mouseMoved', pt(.35,.65));
        await g.mouse('mouseReleased', pt(.5,.7));
        await until(() => evaluate('Boolean(' + ui(stage + ' .office-slide-ink-layer polyline') + ')'), 'draw in the recorded slide');
      }
      await until(() => evaluate(ui(bar + ' output') + '?.value > "00:00"'), 'advance recording timer');
      // Watch the first presentation of the blob. readyState alone does not
      // guarantee that Chromium has submitted the decoded frame for drawing.
      await evaluate(`(() => {
        window.testRecordingFrame = undefined;
        document.addEventListener('loadedmetadata', function observe(event) {
          const video = event.target;
          if (!(video instanceof HTMLVideoElement) || !video.controls ||
              video.currentSrc !== window.testRecording?.url) return;
          document.removeEventListener('loadedmetadata',observe,true);
          video.requestVideoFrameCallback((_,meta) => {
            window.testRecordingFrame = {src:video.currentSrc,time:meta.mediaTime,count:meta.presentedFrames};
          });
        },true);
        return true;
      })()`);
      await hit('stop recording', bar + ' button[aria-label="停止录制"]');
      await g.wait(dialog + ' button[aria-label="保存视频"]', 'offer to save locally');
      const video = dialog + ' video[controls]';
      await until(() => evaluate(ui(video) + '?.readyState >= 2'), 'decode recorded WebM for preview');
      const width = await g.prop(video, 'videoWidth');
      assert.ok(live ? width > 0 : width === 320, 'respect the selected crop');
      if(context.savedChecklistSamples){
        // The capture source above is a generated canvas. Keep the actual
        // encoded stream for an independent decoder, even if preview fails.
        const movie=await evaluate(`(async()=>{
          const {source:blob,url}=window.testRecording;
          if(url!==${ui(video)}.currentSrc)throw Error('Recording source mismatch');
          return new Promise((resolve,reject)=>{
            const reader=new FileReader();
            reader.onload=()=>resolve(reader.result.split(',')[1]);
            reader.onerror=()=>reject(reader.error);
            reader.readAsDataURL(blob);
          });
        })()`);
        const bytes=Buffer.from(movie,'base64');
        assert.equal(bytes.subarray(0,4).toString('hex'),'1a45dfa3');
        writeFileSync(join(context.savedChecklistSamples,live?'presentation.webm':'region.webm'),bytes);
      }
      await until(() => evaluate('window.testRecordingFrame?.src === ' + ui(video) + '.currentSrc'), 'present the first frame of the recorded WebM');
      // Read the paused frame at its native resolution to verify the whole crop.
      const firstFrame = await evaluate(`(() => {
        const video = ${ui(video)};
        const canvas = document.createElement("canvas");
        const w = canvas.width = video.videoWidth, h = canvas.height = video.videoHeight;
        const ctx = canvas.getContext('2d',{willReadFrequently:true});
        ctx.drawImage(video,0,0);
        const pixels = ctx.getImageData(0,0,w,h).data;
        let red = 0, opaque = 0;
        for (let i = 0; i < pixels.length; i += 4) {
          red += pixels[i];
          if (pixels[i+3] === 255) opaque++;
        }
        return {paused:video.paused, time:video.currentTime, red:red/(w*h), opaque:opaque/(w*h),
          presented:window.testRecordingFrame.count, mediaTime:window.testRecordingFrame.time};
      })()`);
      console.log('Recording preview',live ? 'presentation' : 'region',JSON.stringify(firstFrame));
      assert.ok(firstFrame.paused && firstFrame.time === 0 && firstFrame.mediaTime === 0 && firstFrame.presented === 1,
        'inspect the first frame without seeking');
      assert.ok(firstFrame.opaque === 1 && firstFrame.red > 25, 'record the generated scene instead of a blank frame');
      assert.ok(await evaluate('window.testCaptures.every(s => !s.active)'));
      await cancel();
      if (live) {
        await g.check(action('保留放映墨迹'), 'ariaPressed', 'true');
        assert.ok(!(await g.deck()).slides[1].elements.some(s => s.type === 'ink'));
      }
      passed(live ? 'SH-06' : 'SH-07');
    }
    assert.equal(await evaluate('window.testMicRequests'), 0);
  } finally {
    await evaluate('URL.createObjectURL=window.recordingUrl;delete window.testRecording;delete window.testRecordingFrame;delete window.recordingUrl;'+
      'delete navigator.mediaDevices.getDisplayMedia;delete navigator.mediaDevices.getUserMedia;true');
  }
}


export async function checkRibbonRoster(context) {
  const { hit, passed } = context;
  const g = await driver(context, ribbonObjects[0]);
  const old = (await g.deck()).slides;
  const card = n => '.office-slide-layout-picker [data-layout-part="ppt/slideLayouts/slideLayout' + n + '.xml"]';
  for (const name of ['新建幻灯片','版式','重置占位符位置','新建分节','管理分节']) {
    await g.wait(action(name), 'find ' + name + ' in the Home ribbon');
  }
  await g.tool('新建幻灯片选项');
  await g.change(() => hit('insert title-only page', card(2)), 'insert after first');
  await g.wait(surface(2), 'select the inserted page');
  const page = async () => (await g.deck()).slides[1];
  const title = async () => (await page()).elements.find(s => s.placeholder?.type === 'title');
  const first = await title();
  await hit('select the new title', shape(first.id, 2));
  await g.tab('绘图工具');
  await g.set(input('宽度 (厘米)'), '18.50');
  assert.equal((await title()).bounds.width, 185 * 36000);
  await g.tab('开始');
  await g.tool('版式');
  await g.change(() => hit('use title and body', card(3)), 'apply layout to new page');
  assert.equal((await title()).bounds.width, 185 * 36000);
  await g.change(() => g.tool('重置占位符位置'), 'reset the local override');
  const layout = (await g.deck()).layouts.find(l => l.partPath.endsWith('/slideLayout3.xml'));
  assert.deepEqual((await title()).bounds, layout.elements.find(s => s.placeholder?.type === 'title').bounds);
  const after = (await g.deck()).slides;
  for (const i of [0, 1, 2]) assert.deepEqual(after[i ? i + 1 : 0].elements.map(s => s.bounds), old[i].elements.map(s => s.bounds));
  await g.tool('新建分节');
  await submitRibbonForm(context, g, ['Daily section']);
  const section = (await g.deck()).sections.find(s => s.name === 'Daily section');
  assert.deepEqual(section.slideIds, after.slice(1).map(s => s.id));
  const menu = action('管理分节');
  await g.check(menu, 'dataset.slideSectionId', section.id);
  await g.page(1);
  assert.notEqual(await g.prop(menu, 'dataset.slideSectionId'), section.id);
  await g.page(2);
  await g.check(menu, 'dataset.slideSectionId', section.id);
  await g.tool('管理分节');
  await g.wait('[role=menuitem][aria-label="重命名分节"]', 'show new section commands');
  await g.cancel();
  await g.undo();
  await g.undo();
  assert.equal((await title()).bounds.width, 185 * 36000);
  passed('HM-04');
}
export async function checkPictureBudgetDesktop(context) {
  const { hit,evaluate,ui,until,saveDocument,reopenSavedOffice,project,savedChecklistSamples,passed } = context;
  const { unzipSync } = await import('fflate');
  const { loadImage } = await import('@napi-rs/canvas');
  const g = await driver(context,ribbonPictures[0]);
  const file = join(project,ribbonPictures[0]);
  const original = unzipSync(readFileSync(file));
  const refs = async ()=>(await g.deck()).slides.flatMap(s=>s.elements.filter(e=>e.type==='image').map(e=>e.resourceId));
  const before = await refs(), start = await g.status();
  const panel = '.slide-compress[open] ';
  const control = name=>panel+'[aria-label="'+name+'"]';
  const choice = (caption,v) => evaluate('(()=>{const c='+ui(control(caption))+';c.value='+JSON.stringify(v)+';c.dispatchEvent(new Event("input",{bubbles:true}))})()');
  const row = panel+'.slide-compress-row';
  const summary = async () => {
    await until(()=>evaluate('!'+ui(panel+'output')+'?.value.includes("试算中")'),'finish measuring selected pictures');
    return evaluate('Array.from(document.querySelectorAll('+JSON.stringify(row+':has(input:checked)')+'),n=>[n.dataset.picture,Number(n.dataset.outputBytes)])');
  };
  const open = async () => {
    await hit('select first shared location to split',shape(6));
    await g.selected('picture');
    await g.tool('图片压缩');
    await g.wait(panel+'.slide-compress-preview img[alt=预览]','selected picture preview');
    assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(row)+').length'),5);
    assert.deepEqual((await summary()).map(a=>a[0]),['256:6']);
  };
  await open();
  const dpi = [];
  for(const rate of ['96','150','220','300']) {
    await choice('分辨率',rate);
    await summary();
    const image = panel+'.slide-compress-preview img[alt=预览]';
    const size = await until(()=>evaluate(ui(image)+'?.naturalWidth'),'encode '+rate+' dpi preview');
    assert.ok(size<=576);
    dpi.push([rate,size]);
  }
  await choice('压缩方式','each');
  await g.check(control('分辨率'),'disabled',true);
  await choice('目标体积','0.001');
  assert.equal((await summary())[0][1],3891);
  await g.check(control('压缩'),'disabled',true);
  assert.ok((await g.prop(panel+'.slide-compress-settings','textContent')).includes('保留原图'));
  await choice('目标体积','1.9');
  const one = await summary();
  assert.ok(one[0][1]>0 && one[0][1]<1.9*1024,JSON.stringify(one));
  await hit('select all pictures',control('全部'));
  const all = await summary();
  assert.ok((await g.drawing('8')).locks.noCrop);
  assert.ok(await evaluate(ui(row+'[data-picture="256:8"] input')+'.disabled'));
  assert.deepEqual(all.map(a=>a[0]),['256:5','256:6','257:5','257:6']);
  assert.ok(all.length===4 && all.every(([,bytes])=>bytes>0 && bytes<1.9*1024),JSON.stringify(all));
  await choice('压缩方式','total');
  await choice('目标体积','6');
  const total = await summary();
  assert.ok(total.length===4 && total.reduce((n,v)=>n+v[1],0)<6144,JSON.stringify(total));
  await choice('体积单位','1048576');
  await summary();
  await g.check(control('压缩'),'disabled',true);
  await g.cancel();
  await hit('discard compression preview',control('放弃并退出'));
  assert.deepEqual(await refs(),before);
  assert.equal((await g.status()).revision,start.revision);
  await open();
  await choice('压缩方式','each');
  await choice('目标体积','1.9');
  assert.deepEqual(await summary(),one);
  const result = await evaluate(ui(panel+'.slide-compress-preview img[alt=预览]')+'.src');
  const message = panel+'.slide-compress-confirm:not([hidden]) strong';
  await hit('ask to replace selected reference',control('压缩'));
  assert.match(await g.prop(message,'textContent'),/替换 1 处图片/);
  await hit('return to preview before committing',control('返回预览'));
  assert.deepEqual(await refs(),before);
  assert.equal((await g.status()).revision,start.revision);
  await hit('compress one picture',control('压缩'));
  await g.change(()=>hit('commit selected reference',control('确认替换')),'selected image source changes');
  const after = await refs();
  assert.notEqual(after[1],before[1]);
  assert.deepEqual(after.filter((_,i)=>i!==1),before.filter((_,i)=>i!==1));
  await g.undo();
  assert.deepEqual(await refs(),before);
  await g.redo();
  assert.deepEqual(await refs(),after);
  await saveDocument();
  await reopenSavedOffice(ribbonPictures[0],surface(1));
  assert.deepEqual(await refs(),after);
  const saved = unzipSync(readFileSync(file));
  const bytes = Buffer.from(saved[after[1]]);
  assert.equal(bytes.length,one[0][1]);
  assert.deepEqual(bytes,Buffer.from(result.split(',')[1],'base64'));
  for(const path of [before[0],before.at(-1),'ppt/slides/slide2.xml','ppt/slides/_rels/slide2.xml.rels'])
    assert.deepEqual(saved[path],original[path]);
  const image = await loadImage(bytes);
  assert.ok(image.width<=576 && Math.abs(image.height-image.width*312/576)<=1);
  if(savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples,'picture-budget.json'),JSON.stringify({before,after,one,all,total,dpi,
      actualBytes:bytes.length,width:image.width,height:image.height}));
    writeFileSync(join(savedChecklistSamples,'picture-budget.pptx'),readFileSync(file));
  }
  await g.edit();
  await open();
  await hit('include all unlocked uses',control('全部'));
  await choice('压缩方式','total');
  await choice('目标体积','6');
  const predictions = await summary();
  await hit('compress selection',control('压缩'));
  assert.match(await g.prop(message,'textContent'),/替换 4 处图片/);
  await g.change(()=>hit('apply combined budget',control('确认替换')),'commit all four eligible locations');
  const compact = await refs();
  assert.equal(compact[2],after[2]);
  await g.undo();
  assert.deepEqual(await refs(),after);
  await g.redo();
  assert.deepEqual(await refs(),compact);
  await saveDocument();
  await reopenSavedOffice(ribbonPictures[0],surface(1));
  assert.deepEqual(await refs(),compact);
  const archive = unzipSync(readFileSync(file));
  assert.deepEqual(archive[before[2]],original[before[2]]);
  const lengths = compact.filter((_,i)=>i!==2).map(part=>archive[part].length);
  assert.deepEqual(lengths,predictions.map(p=>p[1]));
  assert.ok(lengths.reduce((a,b)=>a+b,0)<6144);
  if(savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples,'total-budget.json'),JSON.stringify({predictions,compact,lengths}));
    writeFileSync(join(savedChecklistSamples,'total-budget.pptx'),readFileSync(file));
  }
  passed('U-S33 U-S35 U-S36 U-S37 U-S38 actual bytes and shared references');
}
export async function checkRibbonSpelling(context) {
  const { tree, project, hit, passed, saveDocument, reopenSavedOffice, evaluate, ui, until, shot }=context;
  const name=ribbonObjects[0], path=join(project,name);
  const {createPptxDocumentSession}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const d=createPptxDocumentSession(path,readFileSync(path));
  const title='Please recieve 123';
  for(const [slideId,text] of [['256',title],['257','Zzzzonshore']]){
    d.apply({kind:'presentation.setShapeText',shapeId:'2',slideId,paragraphs:[{runs:[{text,fontSize:34,bold:true}]}]});
  }
  writeFileSync(path,d.serialize());d.close();
  const g=await driver(context,name);
  await g.tab('审阅');
  const rev=(await g.status()).revision;
  const dialog='.office-slide-spelling[open]';
  const choice=dialog+' select[aria-label="设置拼写检查语言"]';
  const issue=dialog+' [data-page="1"] button[data-spelling-suggestion="receive"]';
  const miss=dialog+' [data-page="2"]';
  const ignore=dialog+' li:has([data-spelling-suggestion="receive"]) button[aria-label="忽略"]';
  const open=async()=>{
    await g.tool('当前页拼写检查');
    await g.wait(issue,'native spelling suggestions');
    await until(()=>evaluate('CSS.highlights.get("office-slide-spelling")?.size>0'),'underlined misspelling');
  };
  await g.tool('设置拼写检查语言');
  await g.wait(choice,'select proofing language');
  await context.valueOf(choice,'en-GB');
  await g.wait(issue,'British English suggestions');
  assert.equal(await g.existing(miss),false);
  await context.valueOf(dialog+' select[aria-label="拼写检查范围"]','all');
  await g.wait(miss,'include slide two');
  assert.match(await g.prop(dialog,'textContent'),/Zzzzonshore/);
  await shot('spell-all');
  await hit('locate the second slide',miss+' button');
  await g.wait(surface(2),'jump from issue to slide 2');
  await g.page(1);
  await g.tab('审阅');
  await open();
  assert.equal(await g.prop(choice,'value'),'en-GB');
  await hit('ignore misspelling',ignore);
  assert.equal(await g.existing(issue),false);
  await hit('close without change',dialog+' button[aria-label="关闭"]');
  await until(()=>evaluate('!CSS.highlights.has("office-slide-spelling")'),'clear the temporary highlight');
  assert.equal((await g.status()).revision,rev);
  await open();
  await shot('spell-suggestions');
  await g.change(()=>hit('choose native suggestion',issue),'correct one editable run');
  const verify=async text=>{
    const shape=await g.drawing('2');
    assert.equal(shape.text,text);
    assert.equal(shape.textBody.paragraphs[0].runs[0].bold,true);
    assert.equal((await g.deck()).slides[1].elements.find(item=>item.id==='2').text,'Zzzzonshore');
  };
  await verify('Please receive 123');
  await g.undo();await verify(title);
  await g.redo();await verify('Please receive 123');
  await saveDocument();await reopenSavedOffice(name,'.slide-surface');
  await verify('Please receive 123');
  passed('U-I01','U-I02');
}
export async function checkRibbonChinese(context) {
  const { tree,project,hit,passed,saveDocument,reopenSavedOffice,evaluate,ui,call }=context;
  const name=ribbonObjects[0],path=join(project,name);
  const {createPptxDocumentSession}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const d=createPptxDocumentSession(path,readFileSync(path));
  const title='漢字臺灣 123 連結', url='https://example.invalid/review';
  const target={shapeId:'2',slideId:'256'};
  d.apply({kind:'presentation.setShapeText',...target,paragraphs:[{runs:[{text:title,fontSize:32,bold:true}]}]});
  d.apply({kind:'presentation.setTextHyperlink',...target,range:{start:9,end:11},hyperlink:{kind:'external',target:url}});
  d.apply({kind:'presentation.setTableCellCharacters',slideId:'256',shapeId:'5',cellId:'5:cell:1:0',
    replacements:[{paragraphIndex:0,runIndex:0,expected:'North Pier',text:'圖書館 42'}]});
  writeFileSync(path,d.serialize());d.close();
  const g=await driver(context,name);
  const next=(await g.deck()).slides[1].elements.find(s=>s.id==='2').text;
  const verify=async (prefix,place='圖書館')=>{
    const heading=await g.drawing('2');
    assert.equal(heading.text,prefix+' 123 連結');
    const runs=heading.textBody.paragraphs[0].runs;
    assert.ok(runs[0].bold);
    assert.ok(JSON.stringify(runs.at(-1)).includes(url),JSON.stringify(runs));
    assert.equal((await g.drawing('5')).rows[1].cells[0].text,place+' 42');
    assert.equal((await g.deck()).slides[1].elements.find(s=>s.id==='2').text,next);
  };
  await verify('漢字臺灣');
  await g.tab('审阅');
  await context.mouseClick(shape(2)+' .slide-text-paragraph span');
  const editor=shape(2)+' '+slideTextEditor;
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await g.wait(editor,'enter mixed linked text');
  await evaluate(selectSlideText(ui(editor),0,2));
  await g.nextFrame();
  await g.change(()=>g.tool('繁转简'),'convert only the selected run segment');
  await verify('汉字臺灣');
  await g.painted();
  await g.cancel();
  await g.undo();await verify('漢字臺灣');
  await g.redo();await verify('汉字臺灣');
  await hit('select the whole title',shape(2));
  await g.tab('审阅');
  await g.change(()=>g.tool('繁转简'),'convert selected object only');
  await verify('汉字台湾');
  await g.undo();await verify('汉字臺灣');
  await g.redo();await verify('汉字台湾');
  await g.change(()=>g.tool('简转繁'),'convert selected object back');
  await verify('漢字臺灣');
  await g.page(2);await g.page(1);
  await g.tab('审阅');
  const rect=await g.box(surface(1));
  const blank={x:rect.left+4,y:rect.top+4};
  await g.mouse('mousePressed',blank);
  await g.mouse('mouseReleased',blank);
  await g.nextFrame();
  assert.match(await g.prop(action('繁转简'),'dataset.hint'),/当前页/);
  await g.change(()=>g.tool('繁转简'),'convert slide title and table in a single revision');
  await verify('汉字台湾','图书馆');
  await g.undo();await verify('漢字臺灣');
  await g.redo();await verify('汉字台湾','图书馆');
  await saveDocument();await reopenSavedOffice(name,'.slide-surface');
  await verify('汉字台湾','图书馆');
  passed('U-I06');
}
export async function checkRibbonSettings(context) {
  const {call,evaluate,hit,mouseClick,passed,shot,ui,until,toggleMax}=context;
  const { applyLiveWorkbenchTheme }=await import('./check-pptx-visual-theme-desktop.mjs');
  const g=await driver(context,ribbonObjects[0]);
  const initial=await g.status();
  const select=tabId('home');
  const body=ribbon+' .office-ribbon-body';
  const bar=ribbon+' .office-quick-actions';
  const quick=label=>bar+' button[aria-label="'+label+'"]';
  const menu=label=>'.overlay-layer [role^=menuitem][aria-label="'+label+'"]';
  const names=()=>evaluate('Array.from('+ui(bar)+'.children).filter(el=>el.getClientRects().length).map(n=>n.ariaLabel)');
  const baseline=['保存','输出为 PDF','打印','打印预览','撤销','重做','自定义快速访问工具栏'];
  const settings=async(right=false)=>{
    if(right){
      const p=await context.mousePoint(select);
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...p,button:'right',clickCount:1});
    }else await mouseClick(quick(baseline.at(-1)));
    await g.wait(menu('显示功能区'),'access ribbon preferences');
  };
  const choose=async(label,value)=>{
    await settings();
    await g.check(menu(label),'ariaChecked',String(value));
    await hit(label,menu(label));
    await g.nextFrame();
  };
  const visible=body+' .office-group-slot[data-office-group="inline"] .office-group-caption';
  const groups=body+' .office-ribbon-groups';
  assert.deepEqual(await names(),baseline);
  assert.equal(await g.existing(visible),false);
  const height=(await g.box(body)).height;
  await settings(true);
  for(const label of ['显示功能区','功能区按钮居中','功能区自动折叠'])await g.check(menu(label),'ariaChecked','true');
  await g.check(menu('显示功能区分组名'),'ariaChecked','false');
  await shot('ribbon-context');
  await hit('show group labels',menu('显示功能区分组名'));
  await g.wait(visible,'reserve line for labels');
  assert.ok((await g.box(body)).height>height);
  await choose('显示功能区分组名',true);
  assert.equal((await g.box(body)).height,height);
  await choose('显示功能区',true);
  assert.equal(await g.existing(body),false);
  await choose('显示功能区',false);
  await g.wait(visible.split(' .office-group-slot')[0],'restore unfolded strip');
  await g.tab('审阅');
  const gap=async()=> (await g.box(groups+' .office-group-track')).left-(await g.box(groups)).left;
  assert.ok(await gap()>3);
  await choose('功能区按钮居中',true);
  assert.ok(Math.abs(await gap())<1);
  await choose('功能区按钮居中',false);
  assert.ok(await gap()>3);
  await g.tab('开始');
  await toggleMax(false);
  await until(async()=>(await g.box(body)).width<800,'narrow the ribbon');
  const count=()=>evaluate(ui(body)+'.querySelectorAll(".office-group-slot[data-office-group=inline]").length');
  await g.nextFrame();
  await until(async()=>await count()<6,'automatic collapse after width change');
  const small=await count();
  await choose('功能区自动折叠',true);
  assert.ok(await count()>small);
  assert.ok(await g.prop(groups,'scrollWidth')>await g.prop(groups,'clientWidth'));
  await choose('功能区自动折叠',false);
  await until(async()=>await count()===small,'restore the same inline groups');
  await toggleMax(true);
  await until(async()=>await count()>small,'restore a wide workbench');
  const change=async(current)=>{
    await settings();
    await hit('select quick commands',menu('快速访问工具栏'));
    await g.check(menu('输出为 PDF'),'ariaChecked',String(current));
    await hit('change PDF visibility',menu('输出为 PDF'));
    assert.equal(await g.existing(quick('输出为 PDF')),!current);
  };
  await change(true);
  await change(false);
  const modal='.office-slide-quick-editor[open]';
  const button=label=>modal+' button[aria-label="'+label+'"]';
  const customize=async()=>{
    await settings();
    await hit('customize order',menu('自定义命令'));
    await g.wait(modal,'open quick commands editor');
  };
  const identities = () => evaluate('Array.from(' + ui(modal) +
    '.querySelectorAll("[data-quick-id]"), row => [row.dataset.quickId, row.querySelector("label").textContent])');
  const expected = ['save','pdf','print','preview','undo','redo'].map((id,index) => [id,baseline[index]]);
  const swap=async ok=>{
    await customize();
    assert.deepEqual(await identities(), expected);
    await hit('move PDF export',button('上移 输出为 PDF'));
    assert.deepEqual(await identities(), [expected[1],expected[0],...expected.slice(2)]);
    await hit('confirm or cancel',button(ok?'确定':'取消'));
  };
  await swap(false);assert.deepEqual(await names(),baseline);
  await swap(true);assert.deepEqual(await names(),[baseline[1],baseline[0],...baseline.slice(2)]);
  await customize();
  assert.deepEqual(await identities(), [expected[1],expected[0],...expected.slice(2)]);
  await hit('restore defaults',button('重置'));
  assert.deepEqual(await identities(), expected);
  await hit('apply defaults',button('确定'));
  assert.deepEqual(await names(),baseline);
  for (const label of ['打印','打印预览']) {
    await mouseClick(quick(label));
    const preview = '.office-slide-print-preview[open]';
    await g.wait(preview, 'open the slide print panel from ' + label);
    await hit('return without printing', preview + ' button[aria-label="关闭"]');
    await until(async () => !await g.existing(preview), 'close the slide print panel');
  }
  await mouseClick(quick('输出为 PDF'));
  await g.wait('.pptx-publish[open]','open the PDF output panel from quick access');
  await g.cancel();
  await until(async()=>!await g.existing('.pptx-publish[open]'),'dismiss the output panel');
  const paint=[];
  for(const theme of ['light','dark']){
    await applyLiveWorkbenchTheme(context,theme);
    await g.tab('开始');
    await g.nextFrame();
    const style=await evaluate('getComputedStyle('+ui(body)+').backgroundColor');
    paint.push(style);
    assert.equal(await g.existing(visible),false);
    await shot('ribbon-'+theme);
  }
  assert.notEqual(paint[0],paint[1]);
  assert.equal((await g.status()).revision,initial.revision);
  await hit('select original bold title',shape(2));
  await g.tab('开始');
  const titleStyle=async bold=>{
    const title=shape(2)+' .slide-text-paragraph span';
    await g.check(action('加粗'),'ariaPressed',String(bold));
    await until(()=>evaluate('(+getComputedStyle('+ui(title)+').fontWeight>=600)==='+bold),'synchronize rendered weight');
    assert.equal(Boolean((await g.drawing('2')).textBody.paragraphs[0].runs[0].bold),bold);
    assert.equal(await g.existing(shape(2)+'.office-active-object'),true);
    return evaluate('getComputedStyle('+ui(action('加粗'))+').backgroundColor');
  };
  const selected=await titleStyle(true);
  await g.change(()=>mouseClick(action('加粗')),'toggle bold off');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:5,y:5});
  const normal=await titleStyle(false);
  assert.notEqual(normal,selected);
  await g.undo();await titleStyle(true);
  await g.redo();await titleStyle(false);
  await context.saveDocument();
  await context.reopenSavedOffice(ribbonObjects[0],'.slide-surface');
  await g.edit();
  await hit('inspect title after reopen',shape(2));
  await g.tab('开始');await titleStyle(false);
  passed('U-A03','U-A07','U-A08','U-A10','U-A21','U-A22','U-A23','U-A24','U-A25','U-A26');
}
export async function checkRibbonTools(context){
  const {evaluate,call,hit,mouseClick,passed,ui,until,project}=context;
  const {mkdirSync,readdirSync}=await import('node:fs');
  const {unzipSync}=await import('fflate');
  const g=await driver(context,ribbonObjects[0]);
  await g.page(2);
  await hit('select the chart slide title',shape(2,2));
  const status=await g.status();
  const stillSelected=async()=>{
    await g.wait(shape(2,2)+'.office-active-object','keep title selected on slide two');
    assert.equal((await g.status()).revision,status.revision);
  };
  const pictures=[];
  const outlines=[];
  for(const entry of ['工具','文件','查找命令']){
    const invoke=async label=>{
      if(entry==='工具'){
        await g.tab(entry);await g.tool(label);
      }else if(entry==='文件'){
        const item=label==='按换页计时导出视频'?'输出为视频':label;
        await hit('open file menu','.office-file-menu');
        await hit(item,'[role=menuitem][aria-label="'+item+'"]');
      }else{
        await g.tab('开始');
        const input=ribbon+'.office-command-inline';
        await mouseClick(input);
        await call('Input.insertText',{text:label});
        const match='.office-command-result[aria-label="'+label+'"]';
        await g.wait(match,'find '+label);
        await hit(label,match);
      }
    };
    const folder=join(project,'review-'+entry);
    mkdirSync(folder,{recursive:true});
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
    const output=async suffix=>until(()=>{
      const name=readdirSync(folder).find(file=>file.endsWith(suffix));
      if(!name)return;
      const bytes=readFileSync(join(folder,name));
      if(suffix==='.png'?bytes.subarray(-12).includes('IEND'):bytes.subarray(-22).includes(Buffer.from([80,75,5,6])))return bytes;
    },'finish downloading '+suffix);
    try{
      await invoke('导出当前幻灯片图像');
      pictures.push(await output('.png'));
      await stillSelected();
      await invoke('导出备注和页面摘要');
      const contents=unzipSync(await output('.docx'));
      outlines.push(Buffer.from(contents['word/document.xml']).toString());
      await stillSelected();
    }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
    await invoke('按换页计时导出视频');
    await g.wait(form+' input[aria-label="无计时页的停留毫秒数"]','video timing');
    await g.cancel();
    await stillSelected();
    await invoke('对象清单');
    const objects='.office-resource-list';
    await g.wait(objects+' button','list all slides');
    assert.equal(await g.prop(objects,'childElementCount'),3);
    await g.cancel();
    await stillSelected();
    const pane='.office-properties .office-side-title button[aria-label="关闭窗格"]';
    if(await g.existing(pane))await hit('start with properties closed',pane);
    await invoke('属性窗格');
    await g.wait(pane,'show properties');
    await hit('return from properties',pane);
    await stillSelected();
  }
  assert.ok(pictures[0].length>1000);
  assert.match(outlines[0],/页面摘要/);
  for(let i=1;i<3;i++){
    assert.equal(Buffer.compare(pictures[i],pictures[0]),0);
    assert.equal(outlines[i],outlines[0]);
  }
  passed('U-I09');
}
