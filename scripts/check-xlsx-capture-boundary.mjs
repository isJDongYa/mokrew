// X02–04 and X23. Check the shipped XLSX controls and Electron bridge.
// Local OCR takes an already supplied PNG, and camera links target a worksheet.
import assert from 'node:assert/strict';
import {existsSync,readFileSync,readdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
const root=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const web=join(root,'growth.web/dist/ui'),desktop=join(root,'growth.desktop');
const source=file=>readFileSync(file,'utf8');

test('no desktop screenshot action in worksheet commands, menus or shortcuts',()=>{
  const files=readdirSync(web).filter(file=>/^(?:office-sheet|sheet-.+)\.js$/u.test(file));
  for(const file of ['office-sheet.js','sheet-desktop.js','sheet-local-ocr.js','sheet-picture-ocr.js'])assert.ok(files.includes(file),file);
  assert.ok(!existsSync(join(web,'sheet-capture-tools.js')));
  for(const file of files)assert.doesNotMatch(source(join(web,file)),
    /sheetCapture|mokrew:sheet:capture-hide|getDisplayMedia|desktopCapturer|截图与取字|截屏工具窗口|区域截图|屏幕截图|截图取字|Hide window during capture/iu,file);
  assert.match(source(join(web,'sheet-local-ocr.js')),/recognizeSheetImage[\s\S]*pngBase64/u);
  console.log('Checked worksheet modules',files.length);
});

test('the XLSX desktop bridge exposes neither screen capture nor recording settings',()=>{
  const preload=source(join(desktop,'assets/desktop-preload.cjs'));
  const windows=source(join(desktop,'dist/sheet-windows.js'));
  assert.match(preload,/sheetWindow/);
  assert.match(windows,/mokrew\/sheet-window/);
  assert.doesNotMatch(preload,/sheetCapture|mokrew\/sheet-capture/iu);
  assert.doesNotMatch(windows,/sheetCapture|mokrew\/sheet-capture|desktopCapturer|Privacy_ScreenCapture|getMediaAccessStatus/iu);
});
