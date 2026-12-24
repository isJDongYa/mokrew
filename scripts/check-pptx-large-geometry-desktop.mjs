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

const file = 'pptx-70-large-composite-geometry.pptx';
const page = index => '.office-workspace .office-center .document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const reader = '.document-reading-controls:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const statusTools = '.slide-status-tools:not([hidden])';
const dialog = '.presentation-schema-dialog[open]';
const source = 'ppt/slides/composite160.xml';
export const pptxLargeGeometryFixtures = [file];

export async function checkPptxLargeGeometryDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, valueOf, ui, hit, resize, shot, until, passed,
    toggleMax, project, savedChecklistSamples, waitForForm } = context;
  const seen = (selector, text, timeout) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'render ' + text, timeout);
  const edit = () => hit('edit the actual large native presentation', '.document-mode[aria-label="编辑"]');
  const schema = async expected => {
    await hit('open the presentation File actions', ribbon + ' .office-file-menu');
    await hit('validate the native composite package', '[role=menuitem][aria-label="验证 XML 模式"]');
    await seen(dialog + ' [role=status]', expected, 30000);
  };
  const close = () => hit('close the native XML diagnosis', dialog + ' button[aria-label="关闭"]');
  const paper = '.slide-surface[data-document-page="160"]';
  const jump = (scope, index) => valueOf(scope + ' input[aria-label="页码"]', String(index));

  await resize(1580, 980);
  await openOffice(file, page(1));
  await seen(reader + ' .pdf-total', '/ 160');
  await edit();
  await schema('Transitional · 已检查 199 个 XML 部件 · 1 个部件有错误');
  await seen(dialog + ' .word-schema-issues code', 'ppt/slides/composite160.xml');
  await seen(dialog + ' .word-schema-issues code', '/p:spPr/a:xfrm/a:ext');
  await seen(dialog + ' .word-schema-issues', "attribute 'cy'");
  await shot('checklist-pptx-70-source-geometry-diagnostic');
  await close();

  await jump(statusTools, 160);
  const marker = page(160) + ' [data-slide-shape="9001"]';
  await hit('select the original native geometry object on page 160', marker);
  await hit('open the actual geometry editor', ribbon + ' [role=tab][data-office-tab="shape"]');
  await hit('repair the invalid native extent', ribbon + ' button[aria-label="位置与尺寸"]');
  await valueOf('.form-popover input[aria-label="高（英寸）"]', '1.2');
  await hit('apply the corrected height using the native AST', '.form-popover button[type=submit]');
  await waitForForm();
  await seen(page(160), 'Survey bounds marker');
  await until(() => evaluate(ui(marker) + '?.getBoundingClientRect().height >= 24'), 'paint a repaired positive extent on the original canvas');
  await schema('Transitional · 已检查 199 个 XML 部件 · 模式验证通过');
  await shot('checklist-pptx-70-native-geometry-repair-validates');
  await close();
  const before = unzipSync(readFileSync(join(project, file)));
  await saveDocument();
  const after = unzipSync(readFileSync(join(project, file)));
  assert.equal(Object.keys(after).length, 389);
  for (const part of Object.keys(before)) if (part !== source) assert.deepEqual(after[part], before[part], part);
  assert.match(Buffer.from(after[source]).toString(), /cx="4500000" cy="1097280"/u);
  await reopenSavedOffice(file, page(1));
  await jump(reader, 160);
  await seen(page(160), 'Survey bounds marker');
  await until(() => evaluate(`Boolean(${ui(paper + ' [data-slide-text-object="slide:9001"]')})`), 'reopen repaired native geometry in the independent reader');
  await shot('checklist-pptx-70-composite-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, 'comparison-70-composite-geometry-repaired.pptx'));
  }
  passed('PPTX-V021');
  await toggleMax(false);
}
