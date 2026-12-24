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
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';

const fixture = 'regressions/xsd-vml-completion/pptx-v004-vml-graphics-math-and-ink.pptx';
const name = basename(fixture);
const part = 'ppt/drawings/legacyIndicator1.vml';
const first = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const panel = '.presentation-package-dialog[open]';
const records = panel + ' .workbook-package-records';
const find = panel + ' input[type=search]';
const select = panel + ' select[aria-label="XML 部件"]';
const nextSegment = records + ' button[aria-label="读取值下一段"]';
export const pptxVmlSourceValueFixtures = [fixture];

export async function checkPptxVmlSourceValuesDesktop(context) {
  const { evaluate, hit, openOffice, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until, valueOf } = context;
  const readArchive = () => unzipSync(readFileSync(join(project, name)));
  const bytes = readArchive();
  const drawing = Buffer.from(bytes[part]).toString('utf8');
  const authored = /\bgfxdata="([A-Za-z0-9+/=]+)"/u.exec(drawing)?.[1];
  assert.ok(authored?.length > 32_768);
  const graphics = unzipSync(Buffer.from(authored, 'base64'));
  assert.ok(graphics['[Content_Types].xml'] && graphics['ppt/slides/slide1.xml']);
  const read = key => evaluate(ui(records + ' [data-package-field="' + key + '"]') + '?.textContent');
  const close = () => hit('close the VML package inspection', panel + ' button[aria-label="关闭"]');
  const paint = () => until(() => evaluate(`${ui(first)}?.textContent.includes('Legacy intake panel') &&
    getComputedStyle(${ui(first)}).backgroundColor === 'rgb(185, 212, 227)'`), 'render the saved native slide background');

  async function viewValue(snapshot) {
    await hit('edit the legacy fallback presentation', '.document-mode[aria-label="编辑"]');
    await hit('open the Presentation File actions', ribbon + ' .office-file-menu');
    await hit('inspect the legacy package', '[role=menuitem][aria-label="检查演示文稿封装"]');
    await hit('inspect source attributes', panel + ' [data-presentation-package-section="source-attributes"]');
    await until(() => evaluate(ui(select) + '?.options.length > 0'), 'list the source parts in the presentation package');
    await valueOf(select, part);
    await valueOf(find, '@o:gfxdata');
    await hit('find the declared graphics package attribute', panel + ' button[aria-label="查找"]');
    await until(async () => (await read('raw')) === authored.slice(0, 768), 'show a bounded list preview for the graphics payload');
    await hit('open the exact graphics attribute value', records + ' button[aria-label="查看属性值"]');
    await until(async () => (await read('rawLength')) === String(authored.length), 'show the length of the complete authored value');
    let raw = '';
    let decoded = '';
    while (raw.length < authored.length) {
      await until(async () => (await read('rawOffset')) === String(raw.length), 'open the expected raw segment');
      const rawPage = await read('raw');
      const decodedPage = await read('value');
      assert.ok(rawPage.length > 0 && rawPage.length <= 16_384);
      assert.equal(rawPage, authored.slice(raw.length, raw.length + rawPage.length));
      assert.equal(decodedPage, rawPage);
      raw += rawPage;
      decoded += decodedPage;
      if (raw.length < authored.length) await hit('read the next value segment', nextSegment);
    }
    assert.equal(raw, authored);
    assert.equal(decoded, authored);
    await hit('return to the start of the entire value', records + ' button[aria-label="回到值开头"]');
    await until(async () => (await read('rawOffset')) === '0', 'return to the first authored segment');
    await shot(snapshot);
    await close();
  }

  await resize(1560, 980);
  await openOffice(name, first);
  await until(() => evaluate(ui(first) + "?.textContent.includes('Legacy intake panel')"), 'render the legacy fallback slide');
  await viewValue('pptx-vml-value-before-save');
  await hit('open the legacy slide Design controls', ribbon + ' [role=tab][aria-label="设计"]');
  await valueOf(ribbon + ' input[aria-label="背景颜色"]', '#b9d4e3');
  await paint();
  await saveDocument();
  await reopenSavedOffice(name, first);
  await paint();
  assert.deepEqual(readArchive()[part], bytes[part], 'Native save retains the VML source and complete graphics package');
  await viewValue('pptx-vml-value-cold-reopen');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-vml-complete-value-reopened.pptx'));
  }
  console.log('PPTX VML long value: list preview, full base64 navigation, native slide edit, saved source and cold render passed');
  await toggleMax(false);
}
