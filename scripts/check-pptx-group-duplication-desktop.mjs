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

const file = 'pptx-85-nested-connected-drawing-groups.pptx';
export const pptxGroupDuplicationFixtures = [file];
const originalGroup = 'Checkpoint assembly';
const copyName = originalGroup + ' (Copy)';
const canvasPage = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const reader = '.document-reading-controls:not([hidden])';
const button = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';

export async function checkPptxGroupDuplicationDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf, waitForForm } = context;
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const tab = label => hit('open ' + label, ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']');
  const page = async () => (await deck()).slides.at(-1);
  const byName = async name => (await page()).elements.find(item => item.name === name);
  const nested = group => group.children.find(item => item.type === 'group');
  const line = group => nested(group).children.find(item => item.name === 'Internal workflow');
  const member = group => nested(group).children.find(item => item.name === 'Blueprint intake');
  const secondMember = group => nested(group).children.find(item => item.name === 'Quality review');
  const readObject = id => canvasPage(3) + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']';
  const drawObject = id => canvasPage(3) + ' [data-slide-shape=' + JSON.stringify(id) + ']';
  const path = group => readObject(line(group).id) + ' > .office-slide-geometry > path[d]';
  const rect = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    if (!node) return;
    const { width, height, x, y } = node.getBoundingClientRect();
    return { width, height, x, y };
  })()`);
  function checkConnections(group) {
    assert.equal(line(group).startConnection.shapeId, member(group).id);
    assert.equal(line(group).endConnection.shapeId, secondMember(group).id);
    const outside = group.children.find(item => item.name === 'Connection outside assembly');
    assert.equal(outside.startConnection.shapeId, secondMember(group).id);
    assert.equal(outside.endConnection.shapeId, '75');
  }
  const visible = (selector, value) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(value) + ')'),
    'canvas paints ' + value);
  async function replace(find, value) {
    await tab('开始');
    await hit('open the native Replace tool on the active slide', button('替换文字'));
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const [search, text] = form.querySelectorAll('input');
      search.value = ${JSON.stringify(find)};
      text.value = ${JSON.stringify(value)};
      form.requestSubmit();
    })()`);
    await waitForForm();
  }

  await resize(1640, 1050);
  await openOffice(file, canvasPage(1));
  await hit('enter presentation editing', 'button.document-mode[aria-label="编辑"]');
  await hit('open the authored connected-group slide', '.office-nav [data-slide-number="3"]');
  let source = await until(() => byName(originalGroup), 'read the connected source group');
  await visible(drawObject(member(source).id), 'Blueprint intake');
  await replace('Blueprint intake', 'Draft intake');
  await visible(drawObject(member(source).id), 'Draft intake');
  await hit('select the real source group', drawObject(source.id));
  await tab('对象格式');
  await hit('copy the selected group from the ribbon', button('复制对象'));
  let copy = await until(() => byName(copyName), 'read the AST compound drawing inserted by the ribbon');
  checkConnections(copy);
  assert.notEqual(nested(copy).id, nested(source).id);
  assert.notEqual(line(copy).id, line(source).id);
  await visible(drawObject(member(copy).id), 'Draft intake');

  await hit('select the copied outer group independently', drawObject(copy.id));
  await tab('对象格式');
  await hit('separate the copy visually with native group geometry', button('位置与尺寸'));
  await valueOf('.form-popover input[aria-label="X（英寸）"]', '5.35');
  await valueOf('.form-popover input[aria-label="Y（英寸）"]', '3.15');
  await hit('apply the independent group transform', '.form-popover button[type=submit]');
  await waitForForm();
  copy = await until(async () => {
    const current = await byName(copyName);
    return current?.bounds.x === 4892040 ? current : false;
  }, 'the copied group has a separate position in the current AST');
  await until(async () => {
    const [before, after] = await Promise.all([rect(path(source)), rect(path(copy))]);
    return before && after && before.width > 5 && after.width > 5 && after.x - before.x > 100;
  }, 'the original and copied internal connector SVGs paint in separate positions');
  await shot('checklist-pptx-85-group-copy-live-connected-canvas');
  await saveDocument();
  await reopenSavedOffice(file, canvasPage(1));
  if (await evaluate('Boolean(' + ui(reader + ' button[aria-label="单页查看"]') + ') && ' +
    ui(reader + ' button[aria-label="单页查看"]') + '?.getAttribute("aria-pressed") !== "true"')) {
    await hit('render one complete native slide', reader + ' button[aria-label="单页查看"]');
  }
  await valueOf(reader + ' .slide-picker', '3');
  source = await byName(originalGroup);
  copy = await byName(copyName);
  checkConnections(source);
  checkConnections(copy);
  await visible(readObject(member(copy).id), 'Draft intake');
  await until(async () => {
    const [before, after] = await Promise.all([rect(path(source)), rect(path(copy))]);
    return before && after && before.width > 5 && after.width > 5 && after.x - before.x > 100;
  }, 'both original and copied SVG connector strokes are visible after independent reopen');
  const saved = unzipSync(readFileSync(join(project, file)));
  const markup = Buffer.from(saved[(await page()).partPath]).toString();
  assert.match(markup, new RegExp('<a:stCxn\\b[^>]*id="' + member(copy).id + '"'));
  assert.match(markup, new RegExp('<a:endCxn\\b[^>]*id="' + secondMember(copy).id + '"'));
  await shot('checklist-pptx-85-group-copy-reopened-connected-canvas');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, 'pptx-85-group-copy-desktop-reopened.pptx'));
  }
  await toggleMax(false);
  passed('PPTX-E516');
}
