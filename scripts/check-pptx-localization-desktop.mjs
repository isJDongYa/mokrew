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
import { commitSlideText } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const shapes = 'pptx-18-canvas-geometry-and-groups.pptx';
export const pptxLocalizationFixtures = [shapes];
const longName = 'اختبار 32 pt · 压力阀门检查与长期维护计划 · Bilingual valve calibration documentation 2026';
const pane = '.office-properties:not([hidden])';
const row = pane + ' .office-slide-selection-list [data-slide-object="4"] .office-nav-item';
const name = row + ' .office-slide-object-name';
const rename = pane + ' [data-slide-object="4"] input';
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';

export async function checkPptxLocalizationDesktop(context) {
  const { call, evaluate, hit, mouseClick, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { deck, drawing, open, history, nextFrame, painted, status, tab, tool, wait } = pptxGuideDesktopDriver(context);
  const localized = {
    'zh-CN': { settings: '设置', general: '常规', language: '语言', close: '关闭管理中心',
      view: '视图', objects: '选择窗格', properties: '属性窗格', width: '宽（pt）', angle: '角度（°）' },
    'en-US': { settings: 'Settings', general: 'General', language: 'Language', close: 'Close management center',
      view: 'View', objects: 'Selection pane', properties: 'Properties pane', width: 'Width (pt)', angle: 'Angle (°)' },
  };
  const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const changeLanguage = async (from, to) => {
    const current = localized[from];
    await hit('open the workbench management center', '#activity [data-rail-view="account"]');
    await hit('open the localized settings', '.management-home ' + button(current.settings));
    await hit('choose the General settings page', '.settings-tabs ' + button(current.general));
    await valueOf('.management select[aria-label=' + JSON.stringify(current.language) + ']', to);
    await mouseClick('.management-footer .primary-button:not(:disabled)');
    await until(() => evaluate('document.documentElement.lang === ' + JSON.stringify(to)), 'mount the requested workbench language');
    await hit('close management in the new language', '.management-header ' + button(localized[to].close));
  };
  const selectionPane = async locale => {
    if (!await evaluate(`Boolean(${ui(row)})`)) {
      const captions = localized[locale];
      await tab(captions.view);
      await tool(captions.objects);
    }
    await wait(row, 'show the native drawing in the localized selection pane');
  };
  const metrics = () => evaluate(`(() => {
    const text = ${ui(name)}, row = ${ui(row)}, icon = row.querySelector('.icon');
    const bounds = row.getBoundingClientRect(), label = text.getBoundingClientRect(), image = icon.getBoundingClientRect();
    return { label: text.textContent, direction: getComputedStyle(text).direction, ellipsis: getComputedStyle(text).textOverflow,
      rowHeight: bounds.height, rowWidth: bounds.width, labelWidth: text.clientWidth, naturalWidth: text.scrollWidth,
      iconWidth: image.width, gap: label.left - image.right, contained: label.right <= bounds.right + 1 };
  })()`);
  const formatNumbers = async locale => {
    const labels = localized[locale];
    await tab(labels.view);
    await tool(labels.properties);
    await wait(pane + ' .office-slide-geometry-fields', 'show localized numeric fields for the same selected drawing');
    return evaluate(`[${JSON.stringify(labels.width)}, ${JSON.stringify(labels.angle)}].map(label => {
      const field = document.querySelector('.office-properties .office-slide-geometry-fields input[aria-label=' + JSON.stringify(label) + ']');
      return { label, value: field.valueAsNumber, height: field.getBoundingClientRect().height, direction: getComputedStyle(field).direction };
    })`);
  };
  const file = join(project, shapes);
  const source = readFileSync(file);
  await resize(1640, 980);
  await open(shapes);
  const initial = await drawing('4');
  const layout = (await deck()).slides[0].layout.partPath;
  await selectionPane('zh-CN');
  await mouseClick(row);
  const before = await metrics();
  const original = await status();
  await key('F2', 113);
  await wait(rename, 'open the selected object name field');
  await call('Input.insertText', { text: longName });
  assert.equal(await evaluate(`getComputedStyle(${ui(rename)}).direction`), 'rtl');
  assert.equal((await drawing('4')).name, initial.name);
  assert.equal((await status()).revision, original.revision);
  await commitSlideText(context);
  await until(async () => (await drawing('4')).name === longName, 'preserve the authored RTL, CJK and Latin string byte-for-byte');
  await painted();
  const renamed = await metrics();
  assert.equal(renamed.direction, 'rtl');
  assert.equal(renamed.ellipsis, 'ellipsis');
  assert.ok(renamed.naturalWidth > renamed.labelWidth && renamed.contained);
  assert.equal(renamed.rowHeight, before.rowHeight);
  assert.equal(renamed.iconWidth, before.iconWidth);
  assert.ok(renamed.gap >= 4);
  await call('DOM.enable');
  await call('CSS.enable');
  const dom = await call('DOM.getDocument', { depth: 0 });
  const resolved = await call('DOM.querySelector', { nodeId: dom.root.nodeId, selector: name });
  const platformFonts = (await call('CSS.getPlatformFontsForNode', { nodeId: resolved.nodeId })).fonts;
  assert.ok(platformFonts.filter(font => font.glyphCount > 0).length >= 2, JSON.stringify(platformFonts));
  await history('撤销');
  await until(async () => (await drawing('4')).name === initial.name, 'restore the original drawing name');
  await painted();
  await history('重做');
  await until(async () => (await drawing('4')).name === longName, 'restore the exact right-to-left name');
  await painted();
  const zhNumbers = await formatNumbers('zh-CN');
  assert.ok(zhNumbers.every(item => item.direction === 'ltr' && Number.isFinite(item.value)));
  await saveDocument();
  const originalZip = unzipSync(source), savedZip = unzipSync(readFileSync(file));
  assert.deepEqual(Object.keys(savedZip).sort(), Object.keys(originalZip).sort());
  assert.deepEqual(Object.keys(originalZip).filter(part => !Buffer.from(savedZip[part]).equals(Buffer.from(originalZip[part]))), ['ppt/slides/slide1.xml']);

  await reopenSavedOffice(shapes, paper);
  await changeLanguage('zh-CN', 'en-US');
  const existing = '.tab button.title[aria-label=' + JSON.stringify(shapes) + ']';
  await hit('reactivate the saved presentation after relabeling the workbench', existing);
  await wait(paper, 'restore the same canvas in English');
  const readerMode = '.document-mode[aria-pressed="false"]:not([aria-busy])';
  if (await evaluate(`Boolean(${ui(readerMode)})`)) await hit('edit in English', readerMode);
  await wait('.document-mode[aria-pressed="true"]:not([aria-busy])', 'enter editing after the locale switch');
  await painted();
  await selectionPane('en-US');
  await mouseClick(row);
  await resize(988, 768);
  await nextFrame();
  const narrow = await metrics();
  assert.equal(narrow.rowHeight, before.rowHeight);
  assert.equal(narrow.iconWidth, before.iconWidth);
  assert.ok(narrow.contained && narrow.naturalWidth > narrow.labelWidth && narrow.gap >= 4);
  await shot('pptx-ui-033-rtl-object-name-in-english-narrow-dock');
  await resize(1640, 980);
  const enNumbers = await formatNumbers('en-US');
  assert.deepEqual(enNumbers.map(item => [item.value, item.height, item.direction]), zhNumbers.map(item => [item.value, item.height, item.direction]));
  const reopened = await drawing('4');
  assert.equal(reopened.name, longName);
  assert.deepEqual(reopened.bounds, initial.bounds);
  assert.equal((await deck()).slides[0].layout.partPath, layout);
  await tab('Slide show');
  await tool('From current slide');
  const stage = '.office-slideshow[open] [data-presentation-shape="4"]';
  await wait(stage, 'paint the saved shape in the English audience workflow');
  await hit('close the English audience window', '.office-slideshow[open] ' + button('Close'));

  await changeLanguage('en-US', 'zh-CN');
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples,'pptx-ui-033-rtl-object-name-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-ui-033-localization-proof.json'), JSON.stringify({
      before, renamed, narrow, platformFonts, zhNumbers, enNumbers, layout,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-033 Chinese and English controls, RTL label isolation, mixed glyph fallback, units and reopened playback');
}
