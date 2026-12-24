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

const file = 'pptx-71-transitional-survey-panel.pptx';
const page = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const oldImage = page + ' [data-legacy-vml] img';
const panel = page + ' [data-slide-text-object="slide:401"]';
const guides = page + ' .office-slide-guide';
const form = '.form-popover';
export const pptxTransitionalCompatibilityFixtures = [file];

export async function checkPptxTransitionalCompatibilityDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, valueOf, ui, hit, resize, shot, until, passed,
    toggleMax, project, savedChecklistSamples, call } = context;
  const seen = (selector, text) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'render ' + text);
  const old = () => until(() => evaluate(`(() => {
    const image = ${ui(oldImage)};
    return image?.complete && image.naturalWidth > 0 && image.naturalHeight > 0 && image.getBoundingClientRect().width > 25;
  })()`), 'paint the source picture reached by the historical DrawingML and VML relationship chain');
  async function geometry() {
    await seen(panel, 'Calibrated view');
    const [x, y, width, height, left, top] = await evaluate(`(() => {
      const canvas = ${ui(page)}.getBoundingClientRect();
      const element = ${ui(panel)};
      const bounds = element.getBoundingClientRect();
      const text = getComputedStyle(element.querySelector('.slide-text-box'));
      return [(bounds.left-canvas.left)/canvas.width, (bounds.top-canvas.top)/canvas.height,
        bounds.width/canvas.width, bounds.height/canvas.height, parseFloat(text.paddingLeft)/canvas.width,
        parseFloat(text.paddingTop)/canvas.width];
    })()`);
    assert.ok(Math.abs(x - .3) < .003 && Math.abs(y - .173148) < .003, `Physical-unit offsets on the actual slide ${x}, ${y}`);
    assert.ok(Math.abs(width - .1875) < .003 && Math.abs(height - .1) < .003, `Native extents ${width}, ${height}`);
    assert.ok(Math.abs(left - .01875) < .002 && Math.abs(top - .00295276) < .002, `Physical-unit text insets ${left}, ${top}`);
  }
  await resize(1580, 980);
  await openOffice(file, page);
  await old();
  await geometry();
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(oldImage) + ').length'), 1);
  await shot('checklist-pptx-71-old-drawing-relationships-and-units');

  const before = unzipSync(readFileSync(join(project, file)));
  await hit('open the native editor on the Transitional package', '.document-mode[aria-label="编辑"]');
  await hit('read the document’s historical show settings', ribbon + ' [role=tab][aria-label="放映"]');
  await hit('show native settings and omitted default values', ribbon + ' button[aria-label="设置放映"]');
  const option = title => evaluate(ui(form + ' select[aria-label=' + JSON.stringify(title) + ']') + '?.value');
  assert.deepEqual(await Promise.all(['放映类型', '循环播放', '使用换页计时', '显示对象动画'].map(option)), ['browse', 'no', 'yes', 'yes']);
  await shot('checklist-pptx-71-implied-show-settings');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await until(() => evaluate('!'+ui(form)), 'dismiss the settings without edits');
  await hit('open the native view tools', ribbon + ' [role=tab][aria-label="视图"]');
  await hit('toggle the author’s own native guides', ribbon + ' button[aria-label="显示参考线"]');
  await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(guides) + ').length === 2'), 'paint both authored guides after changing a native view property');
  await shot('checklist-pptx-71-historical-view-state');
  await hit('open slide design', ribbon + ' [role=tab][aria-label="设计"]');
  await valueOf(ribbon + ' input[aria-label="背景颜色"]', '#fbf2dc');
  await until(() => evaluate(`getComputedStyle(${ui(page)}).backgroundColor === "rgb(251, 242, 220)"`), 'paint a native slide edit');
  await saveDocument();
  const after = unzipSync(readFileSync(join(project, file)));
  for (const part of Object.keys(before)) {
    if (!['ppt/slides/slide1.xml','ppt/viewProps.xml'].includes(part)) assert.deepEqual(after[part], before[part], part);
  }
  const xml = part => Buffer.from(after[part]).toString();
  assert.match(xml('ppt/viewProps.xml'), /lastView="outlineView"[^>]*showComments="false"/u);
  assert.match(xml('ppt/viewProps.xml'), /<p:restoredLeft sz="23750" autoAdjust="false"\/>/u);
  assert.match(xml('ppt/viewProps.xml'), /<p:restoredTop sz="71.25%"\/>/u);
  assert.match(xml('ppt/viewProps.xml'), /<p:origin x="-2.54cm" y="-112"\/>/u);
  assert.match(xml('ppt/slides/slide1.xml'), /<comp:legacyDrawing[^>]*spid="_x0000_s1026"\/>/u);
  assert.match(xml('ppt/slides/slide1.xml'), /<a:off x="4in" y="93.5pt"\/>/u);
  await reopenSavedOffice(file, page);
  await old();
  await geometry();
  await until(() => evaluate(`getComputedStyle(${ui(page)}).backgroundColor === "rgb(251, 242, 220)"`), 'reopen the exact native revision behind the legacy picture');
  await hit('re-enter the editor to check continued view state', '.document-mode[aria-label="编辑"]');
  await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(guides) + ').length === 2'), 'reopen both author guides from native XML');
  await shot('checklist-pptx-71-transitional-saved-reopened');
  await hit('inspect the saved Transitional presentation', ribbon + ' .office-file-menu');
  await hit('verify the conformance of the saved package', '[role=menuitem][aria-label="验证 XML 模式"]');
  const schema = '.presentation-schema-dialog[open]';
  await seen(schema + ' [role=status]', 'Transitional · 已检查');
  await seen(schema + ' [role=status]', '模式验证通过');
  await shot('checklist-pptx-71-saved-transitional-schema');
  await hit('close the Transitional schema report', schema + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project,file), join(savedChecklistSamples, 'comparison-71-native-transitional-edit-reopened.pptx'));
  }
  passed('PPTX-P110','PPTX-P111','PPTX-P115','PPTX-P116');
  passed('PPTX-V514');
  await toggleMax(false);
}
