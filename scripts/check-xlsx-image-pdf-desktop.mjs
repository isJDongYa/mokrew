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
// The worksheet renderer owns printing. No standalone image converter or cross-format writer should ship in this menu.
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {existsSync,readFileSync,readdirSync} from 'node:fs';
import {join,resolve} from 'node:path';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const ui=join(tree,'growth.document.xlsx/dist/ui');
const worksheetFile=name=>join(ui,name);
const read=path=>readFileSync(path,'utf8');
const shipped=readdirSync(ui).filter(file=>/^(office-sheet|sheet-.+)\.js$/u.test(file));
const sheet=read(worksheetFile('office-sheet.js'));
const print=read(worksheetFile('sheet-print-output.js'));
const ocr=read(join(ui,'sheet-picture-ocr.js'));
test('X05 X09 X10 X11 X12 only page-layout modes can output a worksheet PDF',()=>{
  assert.ok(shipped.length>10);
  assert.ok(!existsSync(worksheetFile('sheet-image-pdf.js')));
  for(const file of shipped)assert.doesNotMatch(read(worksheetFile(file)),
    /picturePages|picturePdf|sheet-image-pdf|Pictures to PDF|图片转\s*PDF/iu,file);
  assert.match(print,/扫描型 PDF/);
  assert.match(print,/输出品质/);
  assert.match(print,/自定义水印/);
  assert.match(print,/输出范围/);
  assert.match(print,/\bpdf\b/);
  console.log('Sheet modules',shipped.length);
});
test('X06 X07 X08 only reviewed text and table cells can be inserted via local recognition',()=>{
  for(const file of shipped)assert.doesNotMatch(read(worksheetFile(file)),
    /图片转为文档|图片转为\s*PPT|提取卡证|Convert images to (?:a document|slides)|Extract card fields|cardFields/u,file);
  assert.match(sheet,/sheetPictureOcr/);
  assert.match(ocr,/图片提取文字/);
  assert.match(ocr,/图片转为表格/);
  assert.match(ocr,/sheet\.setRange/);
  assert.match(ocr,/workbook\.addSheet/);
  assert.doesNotMatch(ocr,/document_create|presentation\.|word\.|docx|pptx|openPathPicker|savePages|遮蔽字段值|Mask field values/i);
  const packageDir=join(tree,'growth.document.xlsx/dist');
  const modules=readdirSync(packageDir,{recursive:true}).filter(name=>name.endsWith('.js'));
  assert.ok(modules.length>10);
  for(const file of modules)assert.doesNotMatch(read(join(packageDir,file)),
    /sheet\.picturePdf|sheet\.photoToWord|sheet\.pictureToSlides|sheet\.extractCard|sheet\.imageToPdf/u,file);
  console.log('Workbook modules',modules.length);
});
test('X13–22 keep worksheet adjustments separate from bitmap retouching',()=>{
  assert.ok(!existsSync(worksheetFile('sheet-picture-mask.js')));
  const retired=/批量矫正|批量抠图|批量加文字|批量加水印|一键清晰|文本修复 ·|人像 ·|放大 [24] 倍|单图抠图|局部消除|Straighten pictures|Mask pictures|Document contrast|Cut out picture|Remove a region|applyPictureMask|maskBrush/u;
  for(const file of shipped)assert.doesNotMatch(read(worksheetFile(file)),retired,file);
  const controls=read(join(ui,'sheet-picture-tools.js'));
  for(const name of ['批量裁剪','批量旋转','批量修改尺寸','高质量压缩','批量压缩体积'])assert.ok(controls.includes(name));
  const processing=read(join(ui,'sheet-picture-processing.js'));
  for(const name of ['sheet.setDrawingCrop','sheet.setDrawingRotation','sheet.replaceDrawingImage'])assert.ok(processing.includes(name));
  const retained=read(join(ui,'sheet-picture-effects.js'));
  for(const name of ['灰度','暖色调','提升亮度'])assert.ok(retained.includes(name));
});
test('X28 the picture export bridge cannot save retired formats or PDF pages',()=>{
  const code=read(worksheetFile('sheet-picture-export.js'));
  const bridge=read(join(tree,'growth.desktop/dist/sheet-picture-export.js'));
  const removed=/\b(?:ico|xbm|xpm|pdf|textBitmap)\b/iu;
  assert.doesNotMatch(code,removed);assert.doesNotMatch(bridge,removed);
  for(const ext of ['png','jpg','bmp']){
    assert.match(bridge,new RegExp(ext+':','iu'));
    assert.match(code,new RegExp(ext,'iu'));
  }
});
