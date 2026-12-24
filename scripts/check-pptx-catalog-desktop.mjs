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

const examples = [
  ['pptx-37-strict-channel-survey.pptx', 'ppt/slideMasters/slideMaster1.xml'],
  ['pptx-36-dispatch-package.pptx', 'package/hall/inspection.xml'],
  ['pptx-41-sync-and-programmable-tags.pptx', 'ppt/slideUpdateInfo/slideUpdateInfo1.xml'],
  ['pptx-42-notes-and-handout-masters.pptx', 'ppt/handoutMasters/handoutMaster1.xml'],
  ['pptx-52-native-review-anchors.pptx', 'ppt/review-roster.xml'],
];
const opaque = 'comparison-36-opaque-mce-lexicals.pptx';
const captions = 'pptx-55-audio-video-captions.pptx';
export const pptxCatalogFixtures = [...examples.map(([name]) => name), opaque, captions];
const first = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const panel = '.presentation-package-dialog[open]';
const content = panel + ' .workbook-package-records';
const select = panel + ' select[aria-label="XML 部件"]';

export async function checkPptxCatalogDesktop(context) {
  const { project, openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, valueOf, resize, shot,
    toggleMax, passed, savedChecklistSamples } = context;
  const edit = () => hit('edit the selected presentation', '.document-mode[aria-label="编辑"]');
  const tab = name => hit('open the package ' + name + ' inspection', panel + ' [data-presentation-package-section="' + name + '"]');
  const open = async name => {
    await hit('show the presentation File actions', ribbon + ' .office-file-menu');
    await hit('inspect the native package', '[role=menuitem][aria-label="检查演示文稿封装"]');
    await tab(name);
  };
  const close = () => hit('close the package inspector', panel + ' button[aria-label="关闭"]');
  const query = async value => {
    await valueOf(panel + ' input[type=search]', value);
    await hit('filter the native package for ' + value, panel + ' button[aria-label="查找"]');
  };
  const seen = (target, phrase) => until(() => evaluate(ui(target) + '?.textContent.includes(' + JSON.stringify(phrase) + ')'), 'render ' + phrase);
  const fill = () => until(() => evaluate(`(() => {
    const slide = ${ui(first)};
    return slide && getComputedStyle(slide).backgroundColor === 'rgb(185, 212, 227)';
  })()`), 'draw the native saved slide background');
  const parts = file => unzipSync(readFileSync(join(project, file)));

  await resize(1560, 980);
  for (const [name, target] of examples) {
    const source = parts(name);
    await openOffice(name, first);
    await until(() => evaluate(`Boolean(${ui(first + ' [data-slide-text-object]')})`), 'draw the presentation native objects');
    await edit();
    await open('relationships');
    await query(target);
    await seen(content + ' [data-package-field="resolvedTarget"]', target);
    await close();
    await hit('open the native Design controls', ribbon + ' [role=tab][aria-label="设计"]');
    await valueOf(ribbon + ' input[aria-label="背景颜色"]', '#b9d4e3');
    await fill();
    await saveDocument();
    await reopenSavedOffice(name, first);
    await fill();
    const saved = parts(name);
    const changed = Object.keys(source).filter(part => !Buffer.from(source[part]).equals(Buffer.from(saved[part])));
    assert.equal(changed.length, 1, name);
    assert.match(Buffer.from(saved[changed[0]]).toString(), /B9D4E3/u, name);
    if (changed[0] !== target) assert.deepEqual(saved[target], source[target], target);
    await shot('checklist-pptx-v001-reopened-' + name.slice(5, 7));
    await toggleMax(false);
  }
  passed('PPTX-V001');

  await openOffice(opaque, first);
  await seen(first, 'Dock transfer inspection');
  await edit();
  await open('source-elements');
  await until(() => evaluate(ui(select) + '?.options.length > 0'), 'list actual parts in the source XML index');
  await valueOf(select, 'package/hall/inspection.xml');
  await query('mc:Fallback');
  await seen(content + ' code', 'mc:Fallback');
  await seen(content + ' [data-package-field="name"]', '{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback');
  await tab('source-attributes');
  await query('@q:stamp');
  await seen(content + ' [data-package-field="raw"]', '&#x41;');
  await seen(content + ' [data-package-field="quote"]', "'");
  await seen(content + ' [data-package-field="value"]', 'A');
  await seen(content + ' [data-package-field="path"]', 'Fallback[1]');
  assert.ok(Number(await evaluate(ui(content + ' [data-package-field="line"]') + '.textContent')) >= 1);
  assert.ok(Number(await evaluate(ui(content + ' [data-package-field="column"]') + '.textContent')) >= 1);
  await shot('checklist-pptx-v004-lexical-attribute-before-native-save');
  await close();
  await hit('open Home editing controls', ribbon + ' [role=tab][aria-label="开始"]');
  await hit('replace slide text natively', ribbon + ' button[aria-label="替换文字"]');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const [search, replacement] = form.querySelectorAll('input');
    search.value = 'Dock transfer inspection';
    replacement.value = 'Dock transfer review verified';
    form.requestSubmit();
  })()`);
  await seen(first, 'Dock transfer review verified');
  await saveDocument();
  await reopenSavedOffice(opaque, first);
  await seen(first, 'Dock transfer review verified');
  await edit();
  await open('source-attributes');
  await until(() => evaluate(ui(select) + '?.options.length > 0'), 'list source parts after native save and reopen');
  await valueOf(select, 'package/hall/inspection.xml');
  await query('@q:stamp');
  await seen(content + ' [data-package-field="raw"]', '&#x41;');
  await seen(content + ' [data-package-field="path"]', 'Fallback[1]');
  await shot('checklist-pptx-v004-lexical-attribute-after-native-reopen');
  passed('PPTX-V003');
  await close();
  await toggleMax(false);

  const track = '{http://schemas.microsoft.com/office/powerpoint/2017/3/main}track';
  const pathCell = content + ' [data-package-field="path"]';
  const chooseCaptionPart = async () => {
    await until(() => evaluate(ui(select) + '?.options.length > 0'), 'list the caption slide source part');
    await valueOf(select, 'ppt/slides/slide1.xml');
  };
  await openOffice(captions, first);
  await edit();
  await open('source-elements');
  await chooseCaptionPart();
  await query('name=' + track);
  await seen(pathCell, 'tracksInfo');
  const trackPath = await evaluate(ui(pathCell) + '.textContent');
  assert.ok(trackPath.length > 512);
  const captionLanguage = async () => {
    await query('name=lang parent=' + track + ' path=' + trackPath);
    await seen(content + ' [data-package-field="raw"]', 'zh-CN');
    assert.equal(await evaluate(ui(pathCell) + '.textContent'), trackPath);
    assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(content + ' article')}).length`), 1);
  };
  await tab('source-attributes');
  await captionLanguage();
  await shot('pptx-caption-source-full-path-before');
  await close();
  await hit('open the caption slide design controls', ribbon + ' [role=tab][aria-label="设计"]');
  await valueOf(ribbon + ' input[aria-label="背景颜色"]', '#b9d4e3');
  await fill();
  await saveDocument();
  await reopenSavedOffice(captions, first);
  await fill();
  await edit();
  await open('source-attributes');
  await chooseCaptionPart();
  await captionLanguage();
  await shot('pptx-caption-source-full-path-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, captions), join(savedChecklistSamples, 'pptx-55-caption-source-full-path-reopened.pptx'));
  }
  console.log('PPTX native caption source full path survived AST edit, save and cold reopen');
  await close();
  await toggleMax(false);
}
