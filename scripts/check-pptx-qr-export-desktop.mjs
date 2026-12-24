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
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const name = 'pptx-25-picture-sources-and-vector-graphics.pptx';
const canvas = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const qrText = 'Harbor 42 · 东码头 https://example.com/harbor?slot=42';
export const pptxQrExportFixtures = [name];

export async function checkPptxQrExportDesktop(context) {
  const { openOffice, reopenSavedOffice, resize, hit, until, evaluate, ui, saveDocument, passed,
    call, project, savedChecklistSamples, host, activeDocument, shot, toggleMax } = context;
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const tab = label => hit(label, ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']');
  const tool = label => hit(label, ribbon + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const file = join(project, name);
  const original = unzipSync(readFileSync(file));
  const edit = () => hit('edit the picture and shape sample', '.document-mode[aria-label="编辑"]');
  const output = savedChecklistSamples ?? join(project, 'pptx-proof');
  mkdirSync(output, { recursive: true });
  await resize(1536, 965);
  await openOffice(name, canvas);
  await edit();
  await tab('插入');
  await tool('插入二维码');
  const field = '.form-popover textarea[aria-label="二维码内容"]';
  await until(() => evaluate('Boolean(' + ui(field) + ')'), 'enter text into the QR code dialog');
  await evaluate(`(() => {const field = ${ui(field)};field.value=${JSON.stringify(qrText)};field.form.requestSubmit()})()`);
  const qr = await until(async () => (await deck()).slides[0].elements.find(shape => shape.name === 'QR code.png'),
    'insert a QR symbol as a native PPTX picture');
  assert.equal(qr.type, 'image');
  assert.equal(qr.bounds.width, qr.bounds.height);
  const qrImage = canvas + ' [data-slide-shape=' + JSON.stringify(qr.id) + '] img';
  await until(() => evaluate(ui(qrImage) + '?.complete && ' + ui(qrImage) + '?.naturalWidth > 190'), 'paint the real embedded symbol');
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(saved['ppt/slides/slide2.xml'], original['ppt/slides/slide2.xml']);
  assert.deepEqual((await deck()).slides[0].elements.find(shape => shape.id === qr.id).bounds, qr.bounds);
  const qrFile = join(output, 'pptx-25-inserted-qr.png');
  writeFileSync(qrFile, saved[qr.resourceId]);
  const decoded = execFileSync('swift', ['-e', `
import Foundation
import Vision
let detector = VNDetectBarcodesRequest()
detector.symbologies = [.qr]
try VNImageRequestHandler(url: URL(fileURLWithPath: CommandLine.arguments[1])).perform([detector])
for barcode in detector.results ?? [] { if let text = barcode.payloadStringValue { print(text) } }
`, qrFile], { encoding: 'utf8' }).trim();
  assert.equal(decoded, qrText, 'an independent Vision QR decoder reads the exported native image');
  const reopenedImage = canvas + ' [data-slide-text-object=' + JSON.stringify('slide:' + qr.id) + '] img';
  await until(() => evaluate(ui(reopenedImage) + '?.naturalWidth > 190'), 'paint the reopened QR picture in the reader');
  await shot('checklist-pptx-25-native-qr-reopened');
  passed('PPTX-E208');

  await edit();
  const seal = (await deck()).slides[0].elements.find(shape => shape.name === 'Status seal');
  await hit('select only the existing native ellipse', canvas + ' [data-slide-shape=' + JSON.stringify(seal.id) + ']');
  await tab('绘图工具');
  const asset = join(output, 'Status seal.png');
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: output });
  try {
    await tool('导出选中对象图片');
    await until(() => existsSync(asset), 'download the selected shape’s transparent PNG');
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const image = await loadImage(readFileSync(asset));
  const imageContext = createCanvas(image.width, image.height).getContext('2d');
  imageContext.drawImage(image, 0, 0);
  const pixel = (x, y) => [...imageContext.getImageData(x, y, 1, 1).data];
  assert.ok(Math.abs(image.width / image.height - 1) < 0.04);
  assert.deepEqual(pixel(Math.floor(image.width / 2), Math.floor(image.height / 2)), [223,171,80,255]);
  assert.equal(pixel(0,0)[3], 0);
  copyFileSync(file, join(output, 'pptx-25-native-qr-saved-reopened.pptx'));
  passed('PPTX-E269');
  await toggleMax(false);
}
