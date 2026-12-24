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
import { dragWordParagraphText, localDocxDriver } from './check-docx-visual-desktop.mjs';

const review = 'docx-54-inspection-register.docx';
const ranges = 'docx-54-editable-ranges.docx';
const legacy = 'docx-54-legacy-removal.docx';
const paper = '.document-body .office-page[data-document-page="1"]';
const main = 'word/document.xml';
const ribbon = '.document-ribbon:not([hidden])';
const inspection = '.office-inspection-dialog[open]';
const propertyName = 'Inspection Desk Code';
const privateComment = 'Private inspection queue includes the upstream witness.';
const permissionText = 'Protected text. Flow setting. Locked tail.';
const updatedPermissionText = 'Protected text. V. Locked tail.';
const drawing = '[data-word-embedded-object="archive-capsule-preview"]';

export const wordInspectionFixtures = [review, ranges, legacy];

export async function checkDocxInspection(context) {
  const { openOffice, reopenSavedOffice, saveDocument, until, evaluate, hit, click, valueOf, toggleMax,
    project, savedChecklistSamples, shot, passed, ui, call, waitForForm, host, activeDocument } = context;
  const source = name => unzipSync(readFileSync(join(project, name)));
  const button = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
  const present = selector => until(() => evaluate('Boolean(' + ui(selector) + ')'), selector);
  const shown = (selector, label) => until(() => evaluate(ui(selector) + '?.innerText.includes(' + JSON.stringify(label) + ')'), label);
  const absent = selector => until(() => evaluate('!' + ui(selector)), 'dismiss ' + selector);
  const edit = async () => {
    if (!(await evaluate('Boolean(' + ui(ribbon) + ')'))) await hit('show Word editor', '.document-mode[aria-label="编辑"]');
    await present(ribbon);
  };
  const ribbonTab = name => hit('select ' + name, ribbon + ' [role=tab][aria-label=' + JSON.stringify(name) + ']');
  const fileAction = label => hit('open ' + label, '[role=menuitem][aria-label=' + JSON.stringify(label) + ']');
  const menu = async label => {
    await click('.office-file-menu');
    await fileAction(label);
  };
  const saveCopy = name => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, name));
  };
  const propertyForm = async (value, existing = false) => {
    await menu('自定义属性');
    const name = inspection + ' input[aria-label="属性名称"]';
    await present(name);
    if (existing) await valueOf(inspection + ' select[aria-label="现有属性"]', propertyName);
    else await valueOf(name, propertyName);
    await valueOf(inspection + ' input[aria-label="属性值"]', value);
    await click(inspection + ' button[aria-label="应用属性"]');
    await absent(inspection);
  };

  await openOffice(review, paper);
  await shown(paper, 'Gate Station Change Register');
  await edit();
  await propertyForm('Gate 54 / received');
  await saveDocument();
  await reopenSavedOffice(review, paper);
  await edit();
  await propertyForm('Gate 54 / checked', true);
  await saveDocument();
  await reopenSavedOffice(review, paper);
  await edit();
  await menu('自定义属性');
  await present(inspection + ' select[aria-label="现有属性"]');
  await valueOf(inspection + ' select[aria-label="现有属性"]', propertyName);
  const propInput = inspection + ' input[aria-label="属性值"]';
  assert.equal(await evaluate(ui(propInput) + '.value'), 'Gate 54 / checked');
  await shot('checklist-docx-54-custom-property-reopened');
  await click(inspection + ' button[aria-label="关闭"]');
  const properties = Buffer.from(source(review)['docProps/custom.xml']).toString();
  assert.match(properties, /name="Inspection Desk Code"[^>]*>[\s\S]*?Gate 54 \/ checked/u);
  saveCopy(review);
  passed('DOCX-E263');

  await ribbonTab('审阅');
  await hit('choose the final review display', button('修订显示'));
  await fileAction('最终稿');
  await until(() => evaluate(ui('.document-body') + '?.dataset.wordReviewMode === "final"'), 'display the final source projection');
  assert.doesNotMatch(await evaluate(ui(paper) + '.innerText'), /Private inspection queue/u);
  await menu('检查文档');
  await shown(inspection + ' [data-word-inspection-kind="comment"]', privateComment);
  await shown(inspection + ' [data-word-inspection-kind="revision"]', 'Nora Lew');
  await shot('checklist-docx-54-hidden-review-inspection');
  await click(inspection + ' button[aria-label="关闭"]');
  passed('DOCX-E262');
  await toggleMax(false);

  await openOffice(ranges, paper);
  await shown(paper, permissionText);
  await edit();
  await ribbonTab('审阅');
  const target = 'Array.from(document.querySelectorAll(".document-body p[data-paragraph]")).find(node => node.textContent.startsWith("Protected text."))';
  const selector='.document-body p[data-paragraph="'+await evaluate('('+target+').dataset.paragraph')+'"]';
  const select=(start,end)=>dragWordParagraphText(context,selector,permissionText,start,end);
  const {status}=localDocxDriver(context);
  const from = permissionText.indexOf('Flow');
  const to = permissionText.indexOf('. Locked tail.');
  await select(from, to);
  await hit('allow editing in the selected text', button('允许编辑选区') + ':not(:disabled)');
  await until(() => evaluate('Boolean(' + ui('.tab[data-active=true] .tab-dirty:not([hidden])') + ')'), 'stage the native permission pair');
  await hit('configure native Word read-only protection', button('设置保护') + ':not(:disabled)');
  await present('.form-popover select');
  await valueOf('.form-popover select', 'readOnly');
  await click('.form-popover button[type=submit]');
  await waitForForm();
  await hit('show the editable range in properties', '.office-file-menu');
  await fileAction('文档属性');
  await shown('.office-properties', '允许编辑的区间');
  await shown('.office-properties', '所有人');
  const key = async text => {
    const spec = { key: text, windowsVirtualKeyCode: text.charCodeAt(0) };
    await call('Input.dispatchKeyEvent', { ...spec, type:'keyDown', text });
    await call('Input.dispatchKeyEvent', { ...spec, type:'keyUp' });
  };
  const bodyState=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.word;
  const locked=await bodyState();
  const originalCopy=readFileSync(join(project,ranges));
  const beforeKey=await status();
  await select(0, 9);
  await key('X');
  await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  assert.equal((await status()).cursor,beforeKey.cursor);
  const afterKey=await bodyState();
  assert.deepEqual(afterKey.blocks,locked.blocks);
  assert.deepEqual(afterKey.editableRanges,locked.editableRanges);
  assert.deepEqual(readFileSync(join(project,ranges)),originalCopy);
  await shown('#notice', '超出了允许编辑的区间');
  await shot('protected-rejected');
  await shown(paper, permissionText);
  await select(from, to);
  await key('V');
  await shown(paper, updatedPermissionText);
  const rangesInNativeView = async () =>
    (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.editableRanges;
  const beforeSave = await rangesInNativeView();
  assert.equal(beforeSave.length, 1);
  const [allowed] = beforeSave;
  assert.equal(allowed.group, 'everyone');
  assert.equal(allowed.start.paragraphId, allowed.end.paragraphId);
  assert.equal(allowed.start.offset, from);
  assert.equal(allowed.end.offset, from + 'V'.length);
  await saveDocument();
  await reopenSavedOffice(ranges, paper);
  await shown(paper, updatedPermissionText);
  assert.deepEqual(await rangesInNativeView(), beforeSave);
  const protectedArchive = source(ranges);
  assert.match(Buffer.from(protectedArchive[main]).toString(), /<w:permStart w:id="(\d+)" w:edGrp="everyone"\/>[\s\S]*?<w:t\b[^>]*>V<\/w:t>[\s\S]*?<w:permEnd w:id="\1"\/>/u);
  assert.match(Buffer.from(protectedArchive['word/settings.xml']).toString(), /w:edit="readOnly"/u);
  saveCopy(ranges);
  await shot('checklist-docx-54-editable-region-reopened');
  passed('DOCX-P223', 'DOCX-E264');
  await toggleMax(false);

  await openOffice(legacy, paper);
  await until(() => evaluate(ui(drawing + ' img[src]') + '?.naturalWidth > 0'), 'render the authored legacy preview');
  await edit();
  await menu('检查文档');
  await hit('select only the authored embedded object', inspection + ' [data-word-legacy-object="archive-capsule-preview"] input[type=checkbox]');
  await hit('remove the selected original object', inspection + ' button[aria-label="移除选中的旧对象"]:not(:disabled)');
  await absent(inspection);
  await saveDocument();
  await reopenSavedOffice(legacy, paper);
  await absent(drawing);
  await until(() => evaluate(ui(paper + ' img[src]') + '?.naturalWidth > 0'), 'leave the ordinary document image painted');
  const after = source(legacy);
  assert.equal(after['word/embeddings/archive-report.bin'], undefined);
  assert.ok(after['word/media/image1.png']);
  assert.ok(after['word/embeddings/river-reading.xlsx']);
  assert.doesNotMatch(Buffer.from(after['word/_rels/document.xml.rels']).toString(), /rOpaqueCapsule|rOpaquePreview/u);
  saveCopy(legacy);
  await shot('checklist-docx-54-selected-legacy-object-removed');
  passed('DOCX-E275');
  await toggleMax(false);
}
