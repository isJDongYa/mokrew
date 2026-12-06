import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { shapeAlt, shapeName, siblingName, targetAlt, targetName, verifyWorksheetImagePackage,
  worksheetDrawing, worksheetImageFiles, worksheetImageFixture } from './check-xlsx-worksheet-images.mjs';

export const worksheetImageFixtures = [worksheetImageFixture,...worksheetImageFiles];

export async function checkXlsxWorksheetImages({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,evaluate,until,
  shot,passed,hit,pressEnter,toggleMax,resize,project,savedChecklistSamples,ui,valueOf,waitForForm,call,mouseClick}) {
  const grid = '.worksheet-grid:not([hidden])';
  const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
  const cellPicture = ref => cell(ref) + ' img.worksheet-cell-image';
  const object = name => '.worksheet-drawing[data-drawing-name=' + JSON.stringify(name) + ']';
  const picture = name => object(name) + ' img';
  const ribbon = '.document-ribbon:not([hidden])';
  const button = name => ribbon + ' button[aria-label=' + JSON.stringify(name) + ']:not(:disabled)';
  const tab = name => ribbon + ' [role=tab][aria-label=' + JSON.stringify(name) + ']';
  const submit = '.form-popover button[type=submit]';
  const file = join(project,worksheetImageFixture);
  const assets = worksheetImageFiles.map(name => readFileSync(join(project,name)));
  const original = readFileSync(file);
  const rgb = { local:[[218,62,173],[35,109,163]], original:[[235,60,52],[94,25,48]],
    cell:[[45,164,85],[148,207,79]], floating:[[26,101,138],[54,193,224]], replacement:[[239,163,52],[227,92,145]] };
  const ready = (selector, detail) => until(()=>evaluate('Boolean('+ui(selector)+')'),detail);

  async function bitmap(selector, palette, alt) {
    const node = ui(selector);
    await until(()=>evaluate(node+'?.naturalWidth === 120 && '+node+'?.naturalHeight === 64 && '+node+'?.getBoundingClientRect().width > 60'),
      'paint the native picture '+selector);
    const pixels = await evaluate(`(() => {
      const image = ${node}, canvas = document.createElement('canvas');
      canvas.width = 120;
      canvas.height = 64;
      const paint = canvas.getContext('2d');
      paint.drawImage(image,0,0,120,64);
      return {colors:[20,100].map(x=>Array.from(paint.getImageData(x,32,1,1).data).slice(0,3)),alt:image.alt};
    })()`);
    assert.deepEqual(pixels.colors,palette,selector);
    if (alt !== undefined) assert.equal(pixels.alt,alt);
  }
  async function atCell(ref, selector, dx, dy) {
    await until(()=>evaluate(`(() => {
      const image = ${ui(selector)}?.getBoundingClientRect(), anchor = ${ui(cell(ref))}?.getBoundingClientRect();
      if (!image || !anchor) return false;
      const x = image.left-anchor.left, y = image.top-anchor.top;
      return ${dx === undefined ? 'x>=0 && y>=0 && image.right<=anchor.right && image.bottom<=anchor.bottom'
        : 'Math.abs(x - '+dx+')<2 && Math.abs(y - '+dy+')<2'};
    })()`),'the rendered picture is anchored to '+ref);
  }
  async function selectFile(name) {
    const picker = '.path-picker[open]';
    const address = picker + ' .path-picker-toolbar input';
    const idle = picker + ' .path-picker-list[aria-busy="false"]';
    await ready(address,'open the real image file picker');
    await ready(idle,'the file picker directory loads');
    if (await evaluate(ui(address)+'.value') !== project) {
      await evaluate('(() => { const input = '+ui(address)+'; input.value = '+JSON.stringify(project)+'; input.form.requestSubmit(); })()');
    }
    const row = idle+' .path-picker-row[data-path='+JSON.stringify(join(project,name))+']';
    await hit('select the workbook image '+name,row);
    await ready(row+'[aria-selected=true]','the intended image is selected');
    await hit('confirm the selected image',picker+' .path-picker-accept:not(:disabled)');
    await until(()=>evaluate('!'+ui(picker)),'the image is accepted and the picker closes');
  }
  async function selectCell(ref) {
    await pressEnter('.worksheet-formula-editing input:first-child',ref);
    await ready(cell(ref)+'.worksheet-active-cell','select worksheet position '+ref);
  }
  async function selectObject(name, format) {
    await hit('select '+name,object(name));
    await hit('open the contextual ribbon for '+name,tab(format));
  }
  async function form(caption, fields) {
    await hit('open '+caption,button(caption));
    await ready(submit,'show the native drawing form');
    for (const [field,value] of Object.entries(fields)) {
      await valueOf('.form-popover input[aria-label='+JSON.stringify(field)+']',value);
    }
    await hit('apply '+caption,submit);
    await waitForForm();
  }
  async function projection() {
    const id = await activeDocument();
    const {workbook} = (await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content;
    const [sheet] = workbook.sheets;
    const {rows} = (await host.runtime.dispatch('document.preview',{id,view:'grid',sheet:sheet.id,rowStart:2,rowCount:2,
      columnStart:2,columnCount:1})).content;
    return {sheet,cells:Object.fromEntries(rows.flatMap(item=>item.cells.map(cell=>[cell.ref,cell])))};
  }
  async function painted() {
    await bitmap(cellPicture('B2'),rgb.local);
    await atCell('B2',cellPicture('B2'));
    await bitmap(cellPicture('B3'),rgb.cell,'xlsx-97-new-cell');
    await atCell('B3',cellPicture('B3'));
    await bitmap(picture(siblingName),rgb.original,'The reference photo must stay red');
    await bitmap(picture(targetName),rgb.replacement,targetAlt);
    await bitmap(picture(worksheetImageFiles[1]),rgb.floating);
    await atCell('D9',picture(targetName),3,4);
    await atCell('E11',picture(worksheetImageFiles[1]),0,0);
    await ready(object(shapeName)+' .sheet-drawing-shape[role=img][aria-label='+JSON.stringify(shapeAlt)+']',
      'paint the updated accessible shape');
  }

  await resize(1700,1060);
  await openOffice(worksheetImageFixture,grid);
  await bitmap(cellPicture('B2'),rgb.local);
  await atCell('B2',cellPicture('B2'));
  await bitmap(picture(targetName),rgb.original,'A red marker before survey');
  await bitmap(picture(siblingName),rgb.original,'The reference photo must stay red');
  await atCell('D5',picture(targetName),3,4);
  const before = await projection();
  assert.equal(before.cells.B3.formula,'1+2');
  await shot('xlsx-97-native-source-images');
  await hit('open the native image workbook for editing','button.document-mode[aria-label="编辑"]');
  await ready('.worksheet-formula-editing','mount edit-mode spreadsheet');
  await selectCell('B3');
  await hit('open the Insert ribbon',tab('插入'));
  await hit('insert a picture into the selected cell',button('单元格图片'));
  await selectFile(worksheetImageFiles[0]);
  await bitmap(cellPicture('B3'),rgb.cell,'xlsx-97-new-cell');
  await atCell('B3',cellPicture('B3'));
  await selectCell('E11');
  await hit('open the Insert ribbon again',tab('插入'));
  await hit('insert a floating picture over the grid',button('浮动图片'));
  await selectFile(worksheetImageFiles[1]);
  await bitmap(picture(worksheetImageFiles[1]),rgb.floating);
  await atCell('E11',picture(worksheetImageFiles[1]),0,0);

  await selectObject(targetName,'图片格式');
  await hit('replace only the selected photo resource',button('替换图片'));
  await selectFile(worksheetImageFiles[2]);
  await bitmap(picture(targetName),rgb.replacement,'A red marker before survey');
  await bitmap(picture(siblingName),rgb.original,'The reference photo must stay red');
  await selectObject(targetName,'图片格式');
  await form('位置与尺寸',{'起始行':'9','起始列':'4'});
  await atCell('D9',picture(targetName),3,4);
  await selectObject(targetName,'图片格式');
  await form('替代文字',{'描述':targetAlt});
  await bitmap(picture(targetName),rgb.replacement,targetAlt);
  await selectObject(shapeName,'绘图格式');
  await form('替代文字',{'描述':shapeAlt});
  await painted();
  await shot('xlsx-97-native-image-editing');
  await saveDocument();
  verifyWorksheetImagePackage(original,readFileSync(file),assets);
  await reopenSavedOffice(worksheetImageFixture,grid);
  await painted();
  const after = await projection();
  assert.deepEqual(after.cells.B2.cellImage,before.cells.B2.cellImage);
  assert.equal(after.cells.B3.formula,undefined);
  assert.equal(after.cells.B3.cellImage.partPath,'xl/media/image1.png');
  const selected = worksheetDrawing(after,targetName);
  assert.notEqual(selected.resourceId,worksheetDrawing(before,targetName).resourceId);
  assert.deepEqual(worksheetDrawing(after,siblingName),worksheetDrawing(before,siblingName));
  assert.equal(selected.alt,targetAlt);
  assert.equal(selected.title,'Original survey title');
  assert.equal(selected.anchorSource.from.rowOffsetEmu,38100);
  assert.equal(selected.anchorSource.printsWithSheet,false);
  assert.equal(worksheetDrawing(after,shapeName).alt,shapeAlt);
  await shot('xlsx-97-native-images-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,worksheetImageFixture));
  }
  await hit('return to edit mode for direct picture editing','button.document-mode[aria-label="编辑"]');
  await ready('.worksheet-formula-editing','the new worksheet is editable');
  await bitmap(picture(targetName),rgb.replacement,targetAlt);
  async function dragPicturePart(selector,dx,dy) {
    await ready(selector,'the picture drag handle is available');
    const from = await evaluate('(() => {const target='+ui(selector)+'; const box=target.getBoundingClientRect();'
      +'const x=box.left+box.width/2,y=box.top+box.height/2;'
      +'if(!target.contains(document.elementFromPoint(x,y))) throw Error("Picture pointer is obscured"); return {x,y};})()');
    const to = {x:from.x+dx,y:from.y+dy};
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
  }
  const selectedModel = async () => worksheetDrawing(await projection(),targetName);
  const currentGrid = () => until(async () => {
    const state = await host.runtime.dispatch('document.status',{ id:await activeDocument() });
    return await evaluate(ui(grid)+'?.dataset.documentRevision') === String(state.revision);
  },'pointer input targets the committed revision');
  await dragPicturePart(object(targetName),32,14);
  await until(async()=> (await selectedModel()).anchorSource.from.columnOffsetEmu > selected.anchorSource.from.columnOffsetEmu,
    'dragging the picture rewrites its anchor');
  const moved = await selectedModel();
  await currentGrid();
  await until(()=>evaluate(ui(object(targetName)+'.office-active-object')+'?.querySelectorAll(".worksheet-drawing-handle").length === 8'),
    'the selected object exposes all resize handles');
  await dragPicturePart(object(targetName)+' .worksheet-drawing-handle[data-x="right"][data-y="bottom"]',34,18);
  await until(async()=> (await selectedModel()).anchor.width > moved.anchor.width+10,'corner dragging resizes the picture');
  await currentGrid();
  await mouseClick(button('裁剪图片'));
  await dragPicturePart(object(targetName)+' .worksheet-crop-frame [data-x="left"][data-y="center"]',18,0);
  await hit('apply crop from the shared floating controls','.worksheet-crop-actions button[aria-label="应用裁剪"]');
  await until(async()=> (await selectedModel()).crop?.left > 0,'authored crop enters the native drawing model');
  const cropped = await selectedModel();
  assert.ok(cropped.anchor.width < moved.anchor.width+34);
  assert.equal(cropped.anchorSource.printsWithSheet,false);
  await saveDocument();
  await reopenSavedOffice(worksheetImageFixture,grid);
  await ready(object(targetName)+' .sheet-drawing-crop','saved picture renders through its native crop viewport');
  assert.deepEqual((await selectedModel()).crop,cropped.crop);
  assert.deepEqual((await selectedModel()).anchor,cropped.anchor);
  assert.deepEqual(worksheetDrawing(await projection(),siblingName),worksheetDrawing(after,siblingName));
  await shot('xlsx-direct-picture-crop-reopened');
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E233','XLSX-E234','XLSX-E235','XLSX-E236','XLSX-E237','XLSX-R062');
}
