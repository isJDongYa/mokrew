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
import { createHash } from 'node:crypto';
import { writeFileSync, copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const signed = 'pptx-39-signed-dispatch-register.pptx';
const opaque = 'comparison-36-opaque-mce-lexicals.pptx';
const strict = 'pptx-37-strict-channel-survey.pptx';
const sourceTitle = 'Dock transfer inspection';
const approved = 'Transfer inspection approved';
const surface = '.slide-surface[data-document-page="1"]';
const details = '.presentation-package-dialog[open]';
const versions = '.pptx-file-versions[open]';
const properties = '.office-inspection-dialog[open][aria-label="自定义属性"]';
const ribbon = '.document-ribbon:not([hidden])';
const slidePart = 'package/hall/inspection.xml';

export const pptxPackageEditingFixtures = [signed, opaque, strict];

export async function checkPptxPackageEditingDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, resize,
    toggleMax, project, savedChecklistSamples, ui, waitForForm } = context;
  const text = (selector, phrase) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(phrase) + ')'), 'show ' + phrase);
  const present = selector => evaluate('Boolean(' + ui(selector) + ')');
  const edit = async () => {
    if (!(await present(ribbon))) await hit('enable native presentation editing', '.document-mode[aria-label="编辑"]');
    await until(() => present(ribbon + ' .office-file-menu'), 'render editing File menu');
  };
  const fileMenu = async label => {
    await hit('open presentation File menu', ribbon + ' .office-file-menu');
    await hit(label, '[role=menuitem][aria-label=' + JSON.stringify(label) + ']');
  };
  const close = dialog => hit('close the active presentation dialog', dialog + ' button[aria-label="关闭"]');
  const showSignature = async (state, phrase) => {
    await fileMenu('检查演示文稿封装');
    await hit('view package signatures', details + ' [data-presentation-package-section="signatures"]');
    await signatureState(state, phrase);
  };
  const signatureState = (state, phrase) => text(details + ' [data-signature-state=' + JSON.stringify(state) + ']', phrase);
  const image = () => until(() => evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(surface + ' img')
    + ')).some(img => img.naturalWidth > 0 && img.getBoundingClientRect().width > 0)'), 'paint the authored slide image');
  const showTop = () => evaluate(ui(surface) + '.scrollIntoView({ block: "start", inline: "nearest", behavior: "instant" })');
  const saveReceipt = (input, name) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, input), join(savedChecklistSamples, name));
  };
  const rawBranch = (filename, start, close) => {
    const xml = Buffer.from(unzipSync(readFileSync(join(project, filename)))[slidePart]);
    const first = xml.indexOf(start);
    const end = xml.indexOf(close, first);
    assert.ok(first >= 0 && end > first);
    return xml.subarray(first, end + close.length);
  };
  const fallbackBranch = () => rawBranch(opaque, '<mc:Fallback>', '</mc:Fallback>');
  const future = () => rawBranch(opaque, '<mc:Choice Requires="a q">', '</mc:Choice>');
  const approve = async () => {
    await edit();
    await hit('select native presentation Home tools', ribbon + ' [role=tab][aria-label="开始"]');
    await hit('open native presentation replace command', ribbon + ' button[aria-label="替换文字"]');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const [search, replacement] = form.querySelectorAll('input');
      search.value = ${JSON.stringify(sourceTitle)};
      replacement.value = ${JSON.stringify(approved)};
      form.requestSubmit();
    })()`);
    await waitForForm();
    await text(surface, approved);
  };
  const removeSeal = () => hit('stage explicit signature removal', details + ' button[aria-label="移除签名以编辑"]:not(:disabled)');

  await resize(1540, 960);
  await openOffice(opaque, surface);
  await text(surface, sourceTitle);
  await image();
  const fallback = fallbackBranch();
  const futureChoice = future();
  assert.match(fallback.toString(), /q:stamp = '&#x41;'/u);
  assert.match(fallback.toString(), /<!\[CDATA\[FR-91: preserve & transfer\]\]>/u);
  await approve();
  const schema = '.presentation-schema-dialog[open]';
  const readFormat = async () => {
    const reply = await context.host.runtime.dispatch('document.preview', {
      id: await context.activeDocument(), view: 'pptx-agent-ast',
      selector: { scope: 'delivery', issueKind: 'package-format', page: 1 },
    });
    return reply.content.pptx;
  };
  assert.equal((await readFormat()).format.verdict, 'not-validated');
  await fileMenu('验证 XML 模式');
  await text(schema, '原文件已有 1 条，新增 0 条');
  await text(schema, '第 1 页');
  await text(schema, 'inspection.xml.rels');
  const { format, issues, status: blocked } = await readFormat();
  assert.equal(blocked, 'blocked');
  assert.equal(format.basis, 'serialized-package');
  assert.deepEqual(format.origins, { inherited: 1, introduced: 0, unclassified: 0 });
  assert.equal(issues.items[0].target.relationshipId, 'invalidExampleUri');
  await text(schema, format.sha256.slice(0, 12));
  await shot('pptx-nt08-source-issue-after-edit');
  await close(schema);
  await saveDocument();
  const actual = createHash('sha256').update(readFileSync(join(project, opaque))).digest('hex');
  assert.equal(actual, format.sha256);
  await reopenSavedOffice(opaque, surface);
  await showTop();
  await text(surface, approved);
  await image();
  assert.deepEqual(fallbackBranch(), fallback);
  assert.deepEqual(future(), futureChoice);
  await shot('checklist-pptx-36-opaque-fallback-edit-reopened');
  await edit();
  await fileMenu('验证 XML 模式');
  await text(schema, '原文件已有 1 条，新增 0 条');
  const cold = await readFormat();
  assert.equal(cold.format.sourceHash, actual);
  assert.equal(cold.format.sha256, actual);
  assert.equal(cold.issues.items[0].diagnosticId, issues.items[0].diagnosticId);
  await close(schema);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'standard-format-delivery-desktop.json'), JSON.stringify({
      fixture: opaque, format, issues, actual, reopened: cold.format, confirmed: cold.issues.items[0].diagnosticId,
    }, null, 2) + '\n');
  }
  saveReceipt(opaque, 'pptx-36-opaque-fallback-desktop-reopened.pptx');
  await toggleMax(false);
  passed('PPTX-V017', 'PPTX-V519');

  await openOffice(strict, surface);
  await text(surface, 'Strict channel survey');
  await edit();
  const quality = '.slide-quality[open]';
  const status = async () => context.host.runtime.dispatch('document.status', { id: await context.activeDocument() });
  const docId = await context.activeDocument();
  const draft = await context.host.runtime.dispatch('document.preview', { id: docId, view: 'workbench' });
  const page = draft.content.presentation.slides[0];
  const title = page.elements.find(shape => shape.text === 'Strict channel survey');
  await context.host.runtime.dispatch('document.command', { id: docId, revision: draft.document.revision, command: {
    kind: 'presentation.setShapeTransform', slideId: page.id, shapeId: title.id, bounds: { ...title.bounds, x: -180000 },
  } });
  await until(() => present('.editor-status .slide-dirty-status:not([hidden])'), 'publish the unsaved slide change');
  const beforeReview = await status();
  await fileMenu('检查演示文稿内容');
  await text(quality, '按页面对象边界检查');
  await until(() => present(quality + ' select[aria-label="问题类型"]'), 'offer issue filters');
  assert.ok(await present(quality + ' button[aria-label="导出检查结果"]'));
  await valueOf(quality + ' select[aria-label="问题类型"]', 'overflow');
  const issue = quality + ' [data-issue="overflow"]';
  await text(issue, '0.50 cm');
  await shot('pptx-k248-slide-bounds-review');
  const downloads = mkdtempSync(join(tmpdir(), 'mokrew-pptx-review-'));
  try {
    await context.call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: downloads });
    await hit('export the filtered report for the unsaved revision', quality + ' button[aria-label="导出检查结果"]');
    const reportPath = join(downloads, strict + '.review.json');
    await until(() => existsSync(reportPath), 'write a local content inspection report');
    const report = JSON.parse(readFileSync(reportPath, 'utf8'));
    assert.equal(report.filter, 'overflow');
    assert.equal(report.issues.total, 1);
    assert.equal(report.issues.items[0].shapeId, title.id);
    assert.equal(report.issues.items[0].excess.left, 180000);
    assert.ok(report.unchecked.includes('glyph-coverage'));
  } finally {
    await context.call('Page.setDownloadBehavior', { behavior: 'default' });
    rmSync(downloads, { recursive: true, force: true });
  }
  await hit('locate the reported title on its slide', issue + ' button');
  await until(() => present(surface + ' [data-slide-shape="' + title.id + '"].office-active-object'), 'select the inspected shape');
  const afterReview = await status();
  assert.equal(beforeReview.revision, afterReview.revision);
  assert.equal(beforeReview.cursor, afterReview.cursor);
  await context.host.runtime.dispatch('document.command', { id: docId, revision: afterReview.revision, direction: 'undo' });
  await until(() => evaluate('!' + ui('.editor-status .slide-dirty-status:not([hidden])')), 'undo the temporary out-of-bounds move');
  assert.equal((await status()).dirty, false);
  const enterProperty = async (name, value, kind = 'lpwstr') => {
    await fileMenu('自定义属性');
    await until(() => present(properties + ' input[aria-label="属性名称"]'), 'mount the shared custom property dialog');
    await valueOf(properties + ' input[aria-label="属性名称"]', name);
    await valueOf(properties + ' select[aria-label="属性类型"]', kind);
    await valueOf(properties + ' input[aria-label="属性值"]', value);
    await hit('apply a typed custom presentation property', properties + ' button[aria-label="应用属性"]');
    await until(() => evaluate('!' + ui(properties)), 'close the native property form');
  };
  await enterProperty('Reviewed rows', '21', 'i4');
  await saveDocument();
  await reopenSavedOffice(strict, surface);
  await showTop();
  await text(surface, 'Strict channel survey');
  await image();
  await edit();
  await fileMenu('自定义属性');
  const existing = properties + ' select[aria-label="现有属性"]';
  await until(() => evaluate('Array.from(' + ui(existing) + '?.options ?? []).some(item => item.value === "Reviewed rows")'),
    'list the saved typed property');
  await valueOf(existing, 'Reviewed rows');
  assert.equal(await evaluate(ui(properties + ' select[aria-label="属性类型"]') + '?.value'), 'i4');
  assert.equal(await evaluate(ui(properties + ' input[aria-label="属性值"]') + '?.value'), '21');
  await shot('checklist-pptx-37-typed-custom-property-reopened');
  await close(properties);
  const nativeParts = unzipSync(readFileSync(join(project, strict)));
  assert.match(Buffer.from(nativeParts['docProps/custom.xml']).toString(), /<vt:i4>21<\/vt:i4>/u);
  assert.match(Buffer.from(nativeParts['_rels/.rels']).toString(), /purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/customProperties/u);
  assert.match(Buffer.from(nativeParts['ppt/slides/slide1.xml']).toString(), /purl\.oclc\.org\/ooxml\/presentationml\/main/u);
  await fileMenu('验证 XML 模式');
  await text(schema + ' [role=status]', 'Strict · 已检查');
  await text(schema + ' [role=status]', '模式验证通过');
  await shot('checklist-pptx-37-saved-strict-schema');
  await close(schema);
  saveReceipt(strict, 'pptx-37-custom-property-desktop-reopened.pptx');
  await toggleMax(false);
  passed('PPTX-E337', 'PPTX-V513');

  await openOffice(signed, surface);
  await edit();
  await text(surface, sourceTitle);
  await image();
  const original = readFileSync(join(project, signed));
  await showSignature('present', '当前文稿包含包签名');
  await text(details + ' .workbook-package-records', '完整性通过，证书未验证');
  await text(details + ' .workbook-package-records', slidePart);
  await text(details + ' .workbook-package-records', 'package/_rels/dispatch.xml.rels');
  await shot('checklist-pptx-39-original-coverage-before-edit');
  await removeSeal();
  await signatureState('removal-pending', '保存后将移除原签名。保存前可以撤销。');
  assert.deepEqual(readFileSync(join(project, signed)), original);
  await shot('checklist-pptx-39-signature-removal-pending');
  await close(details);
  await hit('undo unsaved signature removal', ribbon + ' .office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await showSignature('present', '当前文稿包含包签名');
  await text(details + ' .workbook-package-records', '完整性通过，证书未验证');
  await removeSeal();
  await signatureState('removal-pending', '保存后将移除原签名');
  await close(details);
  await approve();
  await saveDocument();
  await showSignature('removed', '已保存签名移除操作。');
  await shot('checklist-pptx-39-signature-removal-saved');
  await close(details);
  const after = readFileSync(join(project, signed));
  assert.notDeepEqual(after, original);
  assert.ok(Object.keys(unzipSync(after)).every(part => !part.startsWith('_xmlsignatures/')));
  await reopenSavedOffice(signed, surface);
  await showTop();
  await text(surface, approved);
  await image();
  await edit();
  await showSignature('unsigned', '当前文稿没有包签名。');
  await close(details);
  await fileMenu('文件版本');
  await text(versions, '上次保存前备份');
  await text(versions, '当前磁盘版本');
  await shot('checklist-pptx-39-available-file-history');
  await hit('restore a separate presentation copy from saved file history', versions + ' button[aria-label="恢复备份副本"]');
  await hit('save the recovered presentation to its own path', 'dialog.path-picker[open] .path-picker-accept:not(:disabled)');
  const recovered = signed.replace('.pptx', '-restored.pptx');
  await until(() => present('.tab[data-active=true] button[aria-label=' + JSON.stringify(recovered) + ']'),
    'open the independent historical presentation');
  await text(surface, sourceTitle);
  await showTop();
  await image();
  assert.deepEqual(readFileSync(join(project, recovered)), original);
  assert.deepEqual(readFileSync(join(project, signed)), after);
  await edit();
  await showSignature('present', '当前文稿包含包签名');
  await text(details + ' .workbook-package-records', '完整性通过，证书未验证');
  await shot('checklist-pptx-39-recovered-signed-register');
  await close(details);
  saveReceipt(signed, 'pptx-39-desktop-save-without-signature.pptx');
  saveReceipt(recovered, 'pptx-39-desktop-restored-original-signature.pptx');
  await toggleMax(false);
  passed('PPTX-E333', 'PPTX-E334', 'PPTX-E336', 'PPTX-C021');
}
