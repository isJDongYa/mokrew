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
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, strFromU8 } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const name = 'pptx-51-ole-embedded-linked-and-fallback.pptx';
export const pptxAttachmentsFixtures = [name];

export async function checkPptxAttachmentsDesktop(context) {
  const { call, mouseClick, openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, toggleMax,
    resize, project, savedChecklistSamples, ui, activeDocument, host, tree } = context;
  const { drawing, deck, hitShape, history, painted, status } = pptxGuideDesktopDriver(context);
  const { readOfficeFileAttachment } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/opc/ooxml/embeddedFile.js')));
  const surface = '.document-body .slide-surface';
  const page = surface + '[data-document-page="1"]:not([hidden])';
  const preview = page + ' .office-slide-object-preview[data-object-preview-status=ready] > img[alt=' + JSON.stringify(name) + ']';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const picker = '.path-picker[open]';
  const filePath = join(project,name);
  const source = readFileSync(filePath);
  const original = unzipSync(source);
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const panel = '.office-slide-embedded-panel[role="dialog"]';
  const shape = (id, index = 1) => surface + '[data-document-page="' + index + '"]:not([hidden]) [data-slide-shape="' + id + '"]';
  const press = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const choose = async point => {
    for (const [type, buttons] of [['mousePressed',1],['mouseReleased',0]]) await call('Input.dispatchMouseEvent', {
      type, ...point, button: 'left', buttons, clickCount: 1,
    });
  };
  const doubleClick = async point => {
    await choose(point);
    for (const [type, buttons] of [['mousePressed',1],['mouseReleased',0]]) await call('Input.dispatchMouseEvent', {
      type, ...point, button: 'left', buttons, clickCount: 2,
    });
  };
  const binaryObjects = [
    { id: '4', name: 'Valve workbook', part: 'ppt/embeddings/valve-workbook.xlsx' },
    { id: '5', name: 'Archived incident report', part: 'ppt/embeddings/incident-archive.bin' },
  ];
  async function nativeObject() {
    const { content } = await host.runtime.dispatch('document.preview',{ id: await activeDocument() });
    return content.presentation.slides[0].elements.find(shape => shape.name === name);
  }
  async function visibleBinaryObjects() {
    const visible = [];
    for (const object of binaryObjects) {
      const selector = `${page} [data-slide-text-object="slide:${object.id}"] [data-object-preview-status="ready"] > img`;
      await exists(selector, 'decoded native fallback for ' + object.name);
      visible.push(await evaluate(`(() => {
        const node = ${ui(selector)};
        const canvas = new OffscreenCanvas(node.naturalWidth, node.naturalHeight);
        const context = canvas.getContext('2d');
        context.drawImage(node, 0, 0);
        const bounds = node.getBoundingClientRect();
        return { name: node.alt, dimensions: [node.naturalWidth, node.naturalHeight], width: bounds.width,
          color: [...context.getImageData(0, 0, 1, 1).data] };
      })()`));
    }
    assert.deepEqual(visible.map(item => item.name), binaryObjects.map(item => item.name));
    assert.ok(visible.every(item => item.width > 100 && item.dimensions[0] > 400 && item.dimensions[1] > 200));
    return visible;
  }
  async function checkFallback() {
    await exists(preview,'inserted local attachment previews as a packaged document icon');
    const size = await evaluate(`(() => {
      const picture = ${ui(preview)};
      const rect = picture.getBoundingClientRect();
      return [picture.naturalWidth,picture.naturalHeight,rect.width,rect.height];
    })()`);
    assert.deepEqual(size.slice(0,2),[420,68]);
    assert.ok(size[2] > 130 && size[3] > 25,JSON.stringify(size));
  }

  await resize(1536,950);
  await openOffice(name,surface);
  const authoredBefore = await visibleBinaryObjects();
  await hit('enter PPTX editing mode',caption('编辑') + '.document-mode');
  await painted();
  const untouched = await status();
  const originalPage = (await deck()).slides[0];
  const coordinates = (await drawing('4')).bounds;
  const downloads = savedChecklistSamples ?? join(project, 'native-object-downloads');
  mkdirSync(downloads, { recursive: true });
  const downloaded = [];
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: downloads });
  try {
    for (const item of binaryObjects) {
      await doubleClick(await hitShape(item.id));
      await exists(panel + '[aria-label=' + JSON.stringify(item.name) + ']', 'open the native compatibility object by double-click');
      assert.match(await evaluate(`${ui(panel)}.textContent`), /画布只能显示此 OLE 对象的预览/u);
      assert.equal(await evaluate(`getComputedStyle(${ui(shape(item.id))}).outlineStyle`), 'dashed');
      assert.equal(await evaluate(`document.activeElement === ${ui(panel + ' ' + caption('下载附件'))}`), true);
      const attachment = readOfficeFileAttachment(original[item.part]);
      const output = join(downloads, attachment?.name ?? item.part.split('/').at(-1));
      await mouseClick(panel + ' ' + caption('下载附件'));
      const bytes = Buffer.from(attachment?.bytes ?? original[item.part]);
      await until(() => existsSync(output) && readFileSync(output).equals(bytes), 'download the selected original attachment payload');
      downloaded.push({ item: item.name, bytes: bytes.length, file: output.split('/').at(-1) });
      if (item.id === '4') await shot('pptx-096-embedded-workbook-source-and-fallback');
      await press('Escape', 27);
      await until(() => evaluate(`!${ui(panel)} && document.activeElement === ${ui(shape(item.id))}`),
        'restore focus to the same compatibility object');
      assert.equal(await evaluate(`getComputedStyle(${ui(shape(item.id))}).outlineStyle`), 'solid');
    }
  } finally {
    await call('Page.setDownloadBehavior', { behavior: 'default' });
  }
  const navigate = index => mouseClick('.office-nav [data-slide-number="' + index + '"]');
  await navigate(2);
  const noPreview = shape('5',2);
  await exists(noPreview + ' [data-object-preview-status="missing"]', 'show the linked object with an absent preview');
  await mouseClick(noPreview);
  await press('Enter',13);
  await exists(panel + ' ' + caption('复制源地址'), 'show the linked file alternative from the actual keyboard focus');
  assert.match(await evaluate(`${ui(panel)}.textContent`), /此对象引用外部文件/u);
  assert.equal(await evaluate(`Boolean(${ui(panel + ' ' + caption('下载附件'))})`), false);
  const origin = await evaluate('location.origin');
  await call('Browser.grantPermissions', { origin, permissions: ['clipboardReadWrite', 'clipboardSanitizedWrite'] });
  const expectedAddress = 'https://example.invalid/inspection/linked-valve.xlsx';
  try {
    await mouseClick(panel + ' ' + caption('复制源地址'));
    await until(() => evaluate(`!${ui(panel)} && document.activeElement === ${ui(noPreview)}`), 'return to the linked object after copying its source');
    const address = await evaluate('navigator.clipboard.readText()');
    assert.equal(address, expectedAddress);
  } finally {
    await call('Browser.resetPermissions');
  }
  await navigate(1);
  await painted();
  await choose(await hitShape('4'));
  await press('Enter',13);
  await exists(panel, 'reopen the same compatibility sheet with the keyboard');
  await mouseClick(panel + ' ' + caption('关闭'));
  assert.equal((await status()).revision, untouched.revision);
  await hit('switch out of the editable compatibility-object view', '.document-mode[aria-label="只读"]');
  await hit('return to the same presentation canvas', '.document-mode[aria-label="编辑"]');
  await painted();
  assert.deepEqual((await drawing('4')).bounds, coordinates);
  assert.equal((await status()).cursor, untouched.cursor);
  assert.deepEqual(readFileSync(filePath), source);

  await doubleClick(await hitShape('4'));
  await exists(panel + ' ' + caption('编辑嵌入数据'), 'workbook values are editable separately from the poster');
  await mouseClick(panel + ' ' + caption('编辑嵌入数据'));
  const valueSelector = panel + ' input[aria-label="单元格新值"]';
  const selectCell = panel + ' select[aria-label="嵌入单元格"]';
  await exists(selectCell, 'load typed worksheet cells from the live shape AST');
  const prior = await evaluate(`(() => {
    const picker = ${ui(selectCell)};
    picker.selectedIndex = Array.from(picker.options).findIndex(o => o.text.startsWith('Review!C4 '));
    picker.dispatchEvent(new Event('change'));
    return ${ui(valueSelector)}.value;
  })()`);
  assert.equal(prior, '17');
  await evaluate(ui(valueSelector) + '.value = "28"');
  await shot('pptx-266-embedded-data-panel');
  await mouseClick(panel + ' ' + caption('应用数据'));
  await until(async () => (await drawing('4')).embeddedObject.pendingWorkbook, 'apply the edited child workbook');
  const raster = shape('4') + ' .office-slide-object-preview img';
  await until(() => evaluate(ui(raster) + '?.naturalWidth === 956'), 'refresh native poster without saving the parent');
  await shot('pptx-266-embedded-native-values');
  await history('撤销');
  await until(async () => !(await drawing('4')).embeddedObject.pendingWorkbook, 'undo workbook and its picture together');
  await until(() => evaluate(ui(raster) + '?.naturalWidth !== 956'), 'restore original poster pixels');
  assert.equal((await status()).cursor, untouched.cursor);
  assert.deepEqual(readFileSync(filePath), source);

  await hit('activate Insert ribbon',ribbon + '[role=tab][data-office-tab=insert]');
  await hit('insert a chosen local file',ribbon + caption('插入附件'));
  const address = picker + ' .path-picker-toolbar input';
  const list = picker + ' .path-picker-list[aria-busy=false]';
  await exists(address,'attachment file picker opens');
  await exists(list,'attachment file picker completes loading');
  if (await evaluate(ui(address) + '.value') !== project) {
    await evaluate(ui(address) + '.value = ' + JSON.stringify(project) + ';' + ui(address) + '.form.requestSubmit()');
  }
  const row = list + ' .path-picker-row[data-path=' + JSON.stringify(filePath) + ']';
  await hit('select the authored local attachment',row);
  await exists(row + '[aria-selected=true]','local attachment is selected');
  await hit('confirm native attachment',picker + ' .path-picker-accept:not(:disabled)');
  await until(() => evaluate('!' + ui(picker)), 'native package insertion completes');
  await checkFallback();
  const item = await nativeObject();
  assert.equal(item.type,'embedded-object');
  assert.equal(item.embeddedObject.programId,'Package');
  assert.equal(item.embeddedObject.showAsIcon,true);
  assert.equal((await status()).cursor, untouched.cursor + 1);
  await shot('checklist-pptx-51-insert-local-attachment');
  await history('撤销');
  await until(async () => !await nativeObject(), 'undo the entire native attachment insertion');
  await history('重做');
  await until(async () => (await nativeObject())?.id === item.id, 'redo the native attachment with its original identity');
  await painted();
  await saveDocument();
  const saved = unzipSync(readFileSync(filePath));
  const attachment = readOfficeFileAttachment(saved[item.embeddedObject.sourcePartPath]);
  assert.equal(attachment?.name,name);
  assert.ok(Buffer.from(attachment.bytes).equals(source));
  assert.equal(strFromU8(saved['ppt/slides/slide1.xml']).includes('progId="Package" showAsIcon="1"'),true);
  for (const [part,content] of Object.entries(original)) if (![
    'ppt/slides/slide1.xml','ppt/slides/_rels/slide1.xml.rels','[Content_Types].xml',
  ].includes(part)) assert.deepEqual(saved[part],content,part);
  for (const { part } of binaryObjects) assert.deepEqual(saved[part], original[part]);
  await reopenSavedOffice(name,surface);
  await checkFallback();
  const { fallback: reopenedFallback, ...reopenedAttachment } = (await nativeObject()).embeddedObject;
  const { fallback: draftFallback, ...draftAttachment } = item.embeddedObject;
  assert.deepEqual(reopenedAttachment, draftAttachment);
  for (const key of ['name','bounds','resourceId','naturalSize','pictureSources','crop'])
    assert.deepEqual(reopenedFallback[key], draftFallback[key], key);
  assert.equal((await deck()).slides[0].layout.partPath, originalPage.layout.partPath);
  const authoredAfter = await visibleBinaryObjects();
  assert.deepEqual(authoredAfter.map(({ name, dimensions, color }) => ({ name, dimensions, color })),
    authoredBefore.map(({ name, dimensions, color }) => ({ name, dimensions, color })));
  await shot('checklist-pptx-51-attachment-saved-reopened');
  await hit('start the authored slide in the real audience view',
    '.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const shown = '.office-slideshow[open] [data-presentation-shape="' + item.id + '"] .office-slide-object-preview img';
  await until(() => evaluate(`${ui(shown)}?.naturalWidth === 420`), 'read the saved icon pixels in actual playback');
  assert.equal(await evaluate(`Boolean(${ui('.office-slideshow[open] .office-slide-embedded-panel')})`), false);
  await shot('pptx-096-reopened-icon-in-audience');
  await hit('close the audience view', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-51-attachment-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-096-embedded-object-proof.json'), JSON.stringify({
      downloaded, expectedAddress, coordinates, selectedIcon: item.id, layout: originalPage.layout.partPath,
      unchangedActionRevision: untouched.revision,
    }, null, 2) + '\n');
  }
  passed('PPTX-096 compatibility object focus, source alternatives, native icon history and reopened playback', 'PPTX-E212','PPTX-E356');
  await toggleMax(false);
}
