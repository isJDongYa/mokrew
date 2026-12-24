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
import { shapeAlt, shapeName, siblingName, targetAlt, targetName, verifyWorksheetImagePackage,
  worksheetDrawing, worksheetImageFiles, worksheetImageFixture } from './check-xlsx-worksheet-images.mjs';

export const worksheetImageFixtures = [worksheetImageFixture,...worksheetImageFiles];
const transparentFixture = 'xlsx-visual-094-alpha-hit-routing-20261211.xlsx';
export const worksheetImageHitFixtures = [transparentFixture];

export async function checkXlsxWorksheetImageHit({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const grid = '.worksheet-grid:not([hidden])';
  const image = grid+' .worksheet-drawing[data-drawing-name="Transparent survey marker"][data-picture-hit]';
  const cell = ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const state = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const snapshot = async()=>{
    const {content} = await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:'workbook:sheet:1',
      rowStart:4,rowCount:1,columnStart:2,columnCount:4});
    return Object.fromEntries(content.rows[0].cells.map(({ref,value,rawValue,formulaBarValue,styleId,textKind,formula})=>
      [ref,{value,rawValue:textKind==='text' ? rawValue ?? formulaBarValue : rawValue,styleId,textKind,formula}]));
  };
  const point = async(x,y)=>until(()=>evaluate(`(() => {
    const shape=${ui(image)};
    if (!shape) return;
    const bounds=shape.getBoundingClientRect();
    const x=bounds.left+bounds.width*${x},y=bounds.top+bounds.height*${y};
    const target=document.elementFromPoint(x,y);
    return {x,y,picture:target?.closest('.worksheet-drawing')===shape,cell:target?.closest('td')?.dataset.cell};
  })()`),'the image hit region is on the current worksheet');
  const move = ({x,y})=>call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y});
  const click = async({x,y})=>{
    await call('Input.dispatchMouseEvent',{type:'mousePressed',x,y,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',x,y,button:'left',clickCount:1});
  };
  const key = async(key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const wait = (selector,detail)=>until(()=>evaluate('Boolean('+ui(selector)+')'),detail);
  const filename = join(project,transparentFixture);
  const original = unzipSync(readFileSync(filename));
  await resize(1540,950);
  await openOffice(transparentFixture,grid);
  await hit('enter the native worksheet editing surface','.document-mode[aria-label="编辑"]');
  await wait('.worksheet-formula-editing','the editable worksheet is mounted');
  await wait(image,'decode and route the floating bitmap by its visible area');
  const hole = await point(.43,.13),visible = await point(.10,.13);
  assert.deepEqual([hole.picture,hole.cell,visible.picture,visible.cell],[false,'C4',true,undefined]);
  await move(visible);
  await wait(image+'[data-drawing-hover]','the colored edge receives picture hover');
  await move(hole);
  await until(()=>evaluate('!'+ui(image+'[data-drawing-hover]')),'the transparent center releases object hover');
  const before = await snapshot(),revision = await state();
  await click(hole);
  await wait(cell('C4')+'.worksheet-active-cell','the transparent center selects the underlying typed cell');
  await click(visible);
  await wait(image+'.office-active-object','the visible part selects the floating picture instead');
  await wait(cell('C4')+'.worksheet-active-cell','object selection preserves the original cell');
  await click(hole);
  await until(()=>evaluate('!'+ui(image+'.office-active-object')),'clicking transparent pixels returns to the cell selection');
  await wait(cell('C4')+'.worksheet-active-cell','keep the same cell under the image after deselecting the object');
  assert.equal((await state()).revision,revision.revision);
  await shot('xlsx-visual-094-transparent-picture-selects-grid');
  await call('Input.insertText',{text:'Cell edited through PNG'});
  const draft = grid+' .worksheet-cell-input';
  await until(()=>evaluate(ui(draft)+'?.value === "Cell edited through PNG"'),'trusted typing starts a draft in the underlying cell');
  await key('Enter',13);
  await until(async()=>(await snapshot()).C4.value==='Cell edited through PNG','the edit commits under the transparent picture');
  const edited = await snapshot();
  assert.deepEqual(edited.C4,{...before.C4,value:'Cell edited through PNG',rawValue:'Cell edited through PNG'});
  for (const address of ['B4','D4','E4']) assert.deepEqual(edited[address],before[address]);
  await hit('undo the cell edit only','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async()=>(await snapshot()).C4.value===before.C4.value,'undo restores the underlying cell value');
  await hit('redo the cell edit only','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await until(async()=>(await snapshot()).C4.value===edited.C4.value,'redo restores the change under the picture');
  await saveDocument();
  const persisted = unzipSync(readFileSync(filename));
  for (const name of Object.keys(original).filter(name=>/^xl\/(?:drawings|media)\//u.test(name))) {
    assert.deepEqual(persisted[name],original[name],name);
  }
  await reopenSavedOffice(transparentFixture,grid);
  await wait(image,'the reopened bitmap again routes by opacity');
  assert.deepEqual(await snapshot(),edited);
  const reopened = await point(.43,.13);
  assert.deepEqual([reopened.picture,reopened.cell],[false,'C4']);
  if (savedChecklistSamples) copyFileSync(filename,join(savedChecklistSamples,transparentFixture));
  console.log('XLSX-094: visible PNG pixels select the object; clear pixels select and edit the actual cell. Undo, redo and native reopen preserve both.');
}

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

  await selectObject(targetName,'图片工具');
  await hit('replace only the selected photo resource',button('更改图片'));
  await selectFile(worksheetImageFiles[2]);
  await bitmap(picture(targetName),rgb.replacement,'A red marker before survey');
  await bitmap(picture(siblingName),rgb.original,'The reference photo must stay red');
  await selectObject(targetName,'图片工具');
  await form('位置与尺寸',{'起始行':'9','起始列':'4'});
  await atCell('D9',picture(targetName),3,4);
  await selectObject(targetName,'图片工具');
  await form('替代文字',{'描述':targetAlt});
  await bitmap(picture(targetName),rgb.replacement,targetAlt);
  await selectObject(shapeName,'绘图工具');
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
      +'const obscuring=document.elementFromPoint(x,y); if(!target.contains(obscuring)) throw Error("Picture pointer is obscured: "'
      +'+JSON.stringify({ selector:'+JSON.stringify(selector)+',x,y,target:target.outerHTML,hit:obscuring?.outerHTML.slice(0,300) }));'
      +'return {x,y};})()');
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
  await selectCell('E10');
  await hit('show the native worksheet view controls',tab('视图'));
  await hit('open the freeze controls',button('冻结窗格'));
  await hit('freeze at the boundaries crossing the photo','[role=menuitem][aria-label="冻结至第9行D列"]');
  await until(async()=> (await projection()).sheet.view.pane?.state==='frozen','the rendered sheet has the authored frozen boundaries');
  await currentGrid();
  await valueOf('.sheet-status-tools input[data-zoom]','125%');
  await until(()=>evaluate(`getComputedStyle(${ui(grid)}).zoom === "1.25"`),'objects share the actual 125% frozen grid scale');
  const exposed = await evaluate(`(() => {
    const node = ${ui(object(targetName))},frame=node.getBoundingClientRect();
    for (const [dx,dy] of [[.2,.2],[.2,.53],[.7,.2],[.35,.8]]) {
      const x=frame.left+dx*frame.width,y=frame.top+dy*frame.height;
      if (node.contains(document.elementFromPoint(x,y))) return {x,y};
    }
    throw Error('Photo has no visible hit area at the frozen boundary: '+JSON.stringify(frame));
  })()`);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...exposed,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...exposed,button:'left',clickCount:1});
  await until(()=>evaluate(ui(object(targetName)+'.office-active-object')+'?.querySelectorAll(".worksheet-drawing-handle").length === 8'),
    'the selected object exposes all resize handles');
  const resizeHandle=object(targetName)+' .worksheet-drawing-handle[data-x="right"][data-y="top"]';
  const gripWidth=selector=>evaluate(ui(selector)+'?.getBoundingClientRect().width');
  assert.ok(Math.abs(await gripWidth(resizeHandle)-8)<1);
  await dragPicturePart(resizeHandle,42,-23);
  await until(async()=> (await selectedModel()).anchor.width > moved.anchor.width+10,'corner dragging resizes the picture');
  await currentGrid();
  const resized=await selectedModel();
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const unchanged=await state();
  await mouseClick(button('裁剪图片'));
  const cropFrame=object(targetName)+' .worksheet-crop-frame';
  const cropHandle=cropFrame+' [data-x="left"][data-y="center"]';
  await ready(cropHandle,'the zoomed frozen view shows dedicated crop grips');
  assert.ok(Math.abs(await gripWidth(cropHandle)-8)<1);
  const mask=()=>evaluate(`getComputedStyle(${ui(cropFrame)}).boxShadow`);
  const dark = await evaluate('document.documentElement.dataset.theme');
  const startingMask=await mask(),otherTheme=dark==='dark' ? 'light' : 'dark';
  await host.runtime.dispatch('settings.set',{values:{appearance:{theme:otherTheme}}});
  await until(()=>evaluate('document.documentElement.dataset.theme === '+JSON.stringify(otherTheme)),'the crop opens against the other host theme');
  assert.notEqual(await mask(),startingMask);
  await dragPicturePart(cropHandle,22,0);
  await hit('cancel the crop preview','.worksheet-crop-actions button[aria-label="取消裁剪"]');
  await until(()=>evaluate(`!${ui(cropFrame)} && Boolean(${ui(resizeHandle)})`),'cancelling switches back to the same ordinary object selection');
  assert.equal((await state()).revision,unchanged.revision);
  assert.deepEqual(await selectedModel(),resized);
  await host.runtime.dispatch('settings.set',{values:{appearance:{theme:dark}}});
  await until(()=>evaluate('document.documentElement.dataset.theme === '+JSON.stringify(dark)),'restore the original host theme');
  await mouseClick(button('裁剪图片'));
  await dragPicturePart(cropHandle,22,0);
  await hit('apply crop from the shared floating controls','.worksheet-crop-actions button[aria-label="应用裁剪"]');
  await until(async()=> (await selectedModel()).crop?.left > 0,'authored crop enters the native drawing model');
  const cropped = await selectedModel();
  assert.ok(cropped.anchor.width < resized.anchor.width);
  assert.equal(cropped.anchorSource.printsWithSheet,false);
  assert.equal((await state()).cursor,unchanged.cursor+1);
  await hit('undo the crop only','.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async()=> !(await selectedModel()).crop?.left,'undo restores the uncropped photo');
  assert.deepEqual(await selectedModel(),resized);
  await hit('redo the same crop','.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await until(async()=> (await selectedModel()).crop?.left===cropped.crop.left,'redo restores the crop');
  assert.deepEqual(await selectedModel(),cropped);
  await saveDocument();
  await reopenSavedOffice(worksheetImageFixture,grid);
  await ready(object(targetName)+' .sheet-drawing-crop','saved picture renders through its native crop viewport');
  assert.deepEqual((await selectedModel()).crop,cropped.crop);
  assert.deepEqual((await selectedModel()).anchor,cropped.anchor);
  assert.deepEqual(worksheetDrawing(await projection(),siblingName),worksheetDrawing(after,siblingName));
  await shot('xlsx-direct-picture-crop-reopened');
  if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,'xlsx-visual-096-frozen-crop-reopened.xlsx'));
  console.log('XLSX-096: zoomed frozen image handles, both crop masks, cancellation, one native edit with history and reopening checked.');
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E233','XLSX-E234','XLSX-E235','XLSX-E236','XLSX-E237','XLSX-R062');
}
