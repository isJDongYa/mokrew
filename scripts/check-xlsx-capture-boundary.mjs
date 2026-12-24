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
// X02–04 and X23. Check the shipped XLSX controls and Electron bridge.
// Local OCR takes an already supplied PNG, and camera links target a worksheet.
import assert from 'node:assert/strict';
import {existsSync,readFileSync,readdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
const root=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const web=join(root,'growth.web/dist/ui'),desktop=join(root,'growth.desktop');
const ui=join(root,'growth.document.xlsx/dist/ui');
const worksheetFile=name=>join(ui,name);
test('worksheet controls are private to their format and cannot shadow the installed editor',()=>{
  const controls=readdirSync(ui).filter(name=>/^(?:office-sheet|sheet-.+)\.js$/u.test(name));
  assert.ok(controls.length>10);
  for(const name of controls)assert.ok(!existsSync(join(web,name)),name);
});
const source=file=>readFileSync(file,'utf8');

test('no desktop screenshot action in worksheet commands, menus or shortcuts',()=>{
  const files=readdirSync(ui).filter(file=>/^(?:office-sheet|sheet-.+)\.js$/u.test(file));
  for(const file of ['office-sheet.js','sheet-desktop.js','sheet-local-ocr.js','sheet-picture-ocr.js'])assert.ok(files.includes(file),file);
  assert.ok(!existsSync(worksheetFile('sheet-capture-tools.js')));
  for(const file of files)assert.doesNotMatch(source(worksheetFile(file)),
    /sheetCapture|mokrew:sheet:capture-hide|getDisplayMedia|desktopCapturer|截图与取字|截屏工具窗口|区域截图|屏幕截图|截图取字|Hide window during capture/iu,file);
  assert.match(source(join(ui,'sheet-local-ocr.js')),/recognizeSheetImage[\s\S]*pngBase64/u);
  console.log('Checked worksheet modules',files.length);
});

test('the XLSX desktop bridge exposes neither screen capture nor recording settings',()=>{
  const preload=source(join(desktop,'assets/desktop-preload.cjs'));
  const windows=source(join(desktop,'dist/office-windows.js'));
  assert.match(preload,/sheetWindow/);
  assert.match(windows,/mokrew\/sheet-window/);
  assert.doesNotMatch(preload,/sheetCapture|mokrew\/sheet-capture/iu);
  assert.doesNotMatch(windows,/sheetCapture|mokrew\/sheet-capture|desktopCapturer|Privacy_ScreenCapture|getMediaAccessStatus/iu);
});
