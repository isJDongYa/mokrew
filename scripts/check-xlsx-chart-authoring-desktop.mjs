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
import { assertChartAuthoringArchive, categorySource, chartAuthoringFixture, pivotTitle, revisedSeriesName,
  valueSource, xlsxChartCases } from './check-xlsx-chart-authoring.mjs';

export const chartAuthoringFixtures = [chartAuthoringFixture];

export async function checkXlsxChartParts({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,mousePoint,openOffice,pressEnter,
  project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}) {
  const grid='.worksheet-grid:not([hidden])';
  const field='.worksheet-formula-editing > input:first-child';
  const title='Shipment columns';
  const sheet='Column case',sheetId='workbook:sheet:1';
  const node=grid+' .worksheet-drawing[data-drawing-name='+JSON.stringify(title)+']';
  const canvas=node+' canvas.office-chart';
  const command=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const actual=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const handle=actual('B7')+' .worksheet-chart-source[data-chart-source="values"] [data-chart-endpoint="end"]';
  const wait=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const revision=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const series=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
    const shot=content.workbook.sheets.find(item=>item.name===sheet).drawings.find(item=>item.name===title);
    return shot?.chart.plots[0].series[0];
  };
  const records=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'grid',sheet:sheetId,
      rowStart:4,rowCount:5,columnStart:1,columnCount:3});
    return content.rows;
  };
  const key=async(key,number)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:number});
  };
  const mouse=(type,at,buttons)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons,clickCount:1});
  async function clickChart(x,y) {
    const at=await evaluate(`(() => {
      const bounds=${ui(canvas)}.getBoundingClientRect(),zoom=Math.min(bounds.width/640,bounds.height/320);
      return {x:bounds.left+(bounds.width-640*zoom)/2+${x}*zoom,y:bounds.top+(bounds.height-320*zoom)/2+${y}*zoom};
    })()`);
    await mouse('mousePressed',at,1);
    await mouse('mouseReleased',at,0);
  }
  const part=(kind)=>wait(node+'[data-chart-part='+JSON.stringify(kind)+'] .worksheet-chart-part:not([hidden])',
    'the actual canvas hit selects the chart '+kind);
  const frame=()=>until(()=>evaluate('Boolean('+ui(node+'.office-active-object')+') && !'+ui(node+'[data-chart-part]')),
    'the active chart is at the outer selection level');
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await resize(2240,975);
  await openOffice(chartAuthoringFixture,grid);
  await gridValue(sheet,'B4');
  await hit('enable native chart editing','.document-mode[aria-label="编辑"]');
  await wait(field,'editable grid ready');
  await pressEnter(field,'E3');
  await hit('open the Insert ribbon','.document-ribbon [data-office-tab=insert]');
  const insert=command('按公式插入图表');
  await until(()=>evaluate('new Promise(resolve=>{const b='+ui(insert)+';requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(!!b?.isConnected&&b.getClientRects().length>0)))})'),
    'insert chart by formula button ready');
  await evaluate(ui(insert)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
  await mouseClick(insert);
  await wait('.form-popover [aria-label="图表类型"]','chart dialog');
  for (const [label,value] of [['图表类型','bar'],['标题',title],['类别区域',categorySource(sheet,'bar')],['数值区域',valueSource(sheet)],
    ['系列名称','Observed shipments'],['显示图例','yes']]) {
    await valueOf('.form-popover [aria-label='+JSON.stringify(label)+']',value);
  }
  await hit('apply native chart creation','.form-popover button[type=submit]');
  await waitForForm();
  await wait(canvas,'the worksheet displays the actual native chart graph');
  const original=await series(),before=await revision(),cellRecords=await records();
  assert.equal(original.valueFormula,valueSource(sheet));
  await clickChart(320,19);
  await frame();
  await clickChart(320,19);
  await part('title');
  await key('Escape',27);
  await frame();
  await clickChart(21,145);
  await part('axis');
  await key('Escape',27);
  await frame();
  const x=547;
  const y=await evaluate(`(() => {
    const image=${ui(canvas)},ctx=image.getContext('2d'),data=ctx.getImageData(${x},45,1,208).data;
    const blue=[];
    for(let y=0;y<208;y++) if(data[y*4]===21&&data[y*4+1]===96&&data[y*4+2]===130) blue.push(y+45);
    return blue[Math.floor(blue.length/2)];
  })()`);
  assert.ok(y>45);
  await clickChart(x,y);
  await part('plot');
  await clickChart(x,y);
  await part('series');
  await clickChart(x,y);
  await part('point');
  assert.equal(await evaluate(ui(node)+'?.dataset.chartPoint'),'3');
  await key('Escape',27);
  await part('series');
  await key('Escape',27);
  await part('plot');
  await key('Escape',27);
  await frame();
  await clickChart(63,303);
  await part('legend');
  await key('Escape',27);
  await frame();
  assert.equal(await evaluate(ui(grid)+'?.dataset.entryMode'),'ready');
  assert.equal((await revision()).revision,before.revision);
  await wait(handle,'the chart’s native value series has a separate endpoint at B7');
  assert.ok(await evaluate(ui(handle)+'?.getAttribute("aria-label").includes("Observed shipments")'));

  async function drag() {
    const from=await mousePoint(handle),to=await mousePoint(actual('B6'));
    await mouse('mousePressed',from,1);
    await mouse('mouseMoved',to,1);
    await wait(actual('B6')+' [data-chart-source=values][data-adjusting]','the endpoint preview follows the actual B6 cell');
    return ()=>mouse('mouseReleased',to,0);
  }
  let release=await drag();
  await key('Escape',27);
  await release();
  assert.equal((await revision()).revision,before.revision);
  assert.deepEqual(await series(),original);
  release=await drag();
  await release();
  const expected="'Column case'!$B$4:$B$6";
  await until(async()=>(await series()).valueFormula===expected,'releasing changes the native values reference only');
  const adjusted=await series();
  assert.equal(adjusted.categoryFormula,original.categoryFormula);
  assert.deepEqual(adjusted.values,original.values.slice(0,3));
  assert.deepEqual(await records(),cellRecords);
  await history('撤销');
  await until(async()=>(await series()).valueFormula===original.valueFormula,'undo restores the native source endpoint');
  await history('重做');
  await until(async()=>(await series()).valueFormula===expected,'redo restores the shortened range');
  await saveDocument();
  await reopenSavedOffice(chartAuthoringFixture,grid);
  await wait(canvas,'the modified chart reopens');
  assert.deepEqual(await series(),adjusted);
  assert.deepEqual(await records(),cellRecords);
  if (savedChecklistSamples) copyFileSync(join(project,chartAuthoringFixture),join(savedChecklistSamples,'xlsx-visual-098-chart-range-reopened.xlsx'));
  await shot('xlsx-visual-098-chart-with-native-revised-source');
  console.log('XLSX-097 XLSX-098: real chart title, plot, axis, point, series and legend hits; Escape hierarchy and native data-source endpoint history.');
}
const clipboardFixture='xlsx-46-retention-grid-workbench.xlsx';
export const xlsxChartClipboardFixtures=[clipboardFixture];

export async function checkXlsxChartClipboard({activeDocument,call,evaluate,gridValue,hit,host,mouseClick,openOffice,
  pressEnter,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const grid='.worksheet-grid:not([hidden])';
  const name='.worksheet-formula-editing > input:first-child';
  const editor=grid+' .worksheet-cell-input';
  const chart=grid+' .worksheet-drawing:has(canvas)';
  const selectedChart=chart+'.office-active-object';
  const modifier=process.platform==='darwin'?4:2;
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const view=async args=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),...args})).content;
  const sheets=async()=> (await view({view:'workbench'})).workbook.sheets;
  const allCharts=async()=> (await sheets()).map(sheet=>(sheet.drawings ?? []).filter(drawing=>drawing.chart));
  const read=async sheet=>(await view({view:'grid',sheet,rowStart:1,rowCount:20,columnStart:1,columnCount:5})).rows;
  const ref=id=>grid+' td[data-cell='+JSON.stringify(id)+']';
  const history=label=>hit(label,'.office-quick-actions button:not(:disabled)[aria-label='+JSON.stringify(label)+']');
  const key=async(key,code,windowsVirtualKeyCode,modifiers=0)=>{
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code,windowsVirtualKeyCode,modifiers});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code,windowsVirtualKeyCode,modifiers});
  };
  const book=join(project,clipboardFixture);
  const parts=() => unzipSync(readFileSync(book));
  const select=async id=>{
    await pressEnter(name,id);
    await wait(ref(id)+'.worksheet-active-cell',id+' is the active worksheet cell');
  };
  await resize(1670,960);
  await openOffice(clipboardFixture,grid);
  await hit('edit the chart clipboard workbook','.document-mode[aria-label="编辑"]');
  await wait(name,'the editable worksheet is ready');
  const source=await gridValue('Dispatch shifts','A1');
  assert.ok(source);
  await select('B2');
  const tabs=await sheets();
  const initial=await allCharts();
  const cells=await Promise.all(tabs.map(sheet=>read(sheet.id)));
  const initialStatus=await status();
  assert.ok(initial[0].length>0);
  await wait(chart,'the authored chart is visible');
  await mouseClick(chart);
  await wait(selectedChart,'the chart object has focus and keeps B2 selected underneath');
  assert.ok(await evaluate('document.activeElement === '+ui(selectedChart)));
  await key('c','KeyC',67,modifier);
  const type='web application/x-mokrew-sheet-chart';
  await until(()=>evaluate('navigator.clipboard.read().then(items=>items.some(item=>item.types.includes('+JSON.stringify(type)+')))'),
    'the system clipboard contains a chart object');
  assert.equal((await status()).revision,initialStatus.revision);
  assert.equal(await evaluate(ui(name)+'?.value'),'B2');
  await key('Escape','Escape',27);
  await until(()=>evaluate('!'+ui(selectedChart)+' && document.activeElement === '+ui(editor)),'Escape returns chart focus to the grid');

  await gridValue('Audited shifts','A1');
  await select('H12');
  assert.equal(await evaluate('document.activeElement === '+ui(editor)),true);
  await key('v','KeyV',86,modifier);
  const pasted=await until(async()=>{
    const drawings=await allCharts();
    return drawings[1].length===initial[1].length+1 && drawings[1].find(drawing=>!initial[1].some(item=>item.id===drawing.id));
  },'a native editable chart is inserted into the active sheet');
  assert.deepEqual(pasted.chart.series,initial[0][0].chart.series);
  assert.notEqual(pasted.id,initial[0][0].id);
  assert.deepEqual([pasted.anchor.from.row,pasted.anchor.from.column],[12,8]);
  assert.deepEqual(await Promise.all(tabs.map(sheet=>read(sheet.id))),cells);
  assert.equal((await status()).cursor,initialStatus.cursor+1);
  await wait(grid+' .worksheet-drawing[aria-label='+JSON.stringify(pasted.name)+']','the pasted chart is positioned in the native grid');
  await shot('xlsx-visual-ui-027-native-chart-paste');
  await history('撤销');
  await until(async()=>JSON.stringify(await allCharts())===JSON.stringify(initial),'undo removes the new object and preserves its source');
  await history('重做');
  await until(async()=> (await allCharts())[1].some(drawing=>drawing.id===pasted.id),'redo restores the same chart identity');
  const pastedNode=grid+' .worksheet-drawing[aria-label='+JSON.stringify(pasted.name)+']';
  await select('H12');
  await wait(pastedNode,'the redone chart is rendered and can receive keyboard focus');
  await mouseClick(pastedNode);
  await key('Delete','Delete',46);
  await until(async()=>JSON.stringify(await allCharts())===JSON.stringify(initial),'Delete removes only the focused chart');
  assert.deepEqual(await Promise.all(tabs.map(sheet=>read(sheet.id))),cells);
  await history('撤销');
  await until(async()=> (await allCharts())[1].some(drawing=>drawing.id===pasted.id),'undo restores the deleted chart');
  await saveDocument();
  const native=parts();
  const copiedPart=Object.keys(native).find(part=>/\/chart-copy-[^/]+\.xml$/u.test(part));
  assert.ok(copiedPart,'the saved workbook contains a separate native chart part');
  assert.match(Buffer.from(native[copiedPart]).toString(),/chartSpace/u);
  await reopenSavedOffice(clipboardFixture,grid);
  const reopened=await allCharts();
  assert.equal(reopened[0][0].id,initial[0][0].id);
  assert.deepEqual(reopened[1].find(drawing=>drawing.id===pasted.id)?.chart.series,pasted.chart.series);
  assert.deepEqual(await Promise.all(tabs.map(sheet=>read(sheet.id))),cells);
  if (savedChecklistSamples) copyFileSync(book,join(savedChecklistSamples,'xlsx-visual-ui-027-native-chart-clipboard-reopened.xlsx'));
  console.log('XLSX-UI-026 XLSX-UI-027: system clipboard chart type, focus and Escape, native editable chart copied across worksheet tabs, undo/redo and distinct saved chart part verified.');
}

export async function checkXlsxChartAuthoring(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit, click, resize, toggleMax,
    valueOf, waitForForm, gridValue, pressEnter, project, savedChecklistSamples, passed } = context;
  const grid = '.worksheet-grid';
  const cell = ref => grid + ' td[data-cell=' + JSON.stringify(ref) + ']';
  const canvas = title => '.worksheet-drawing canvas[aria-label=' + JSON.stringify(title) + ']';
  const chartNode = title => '.worksheet-drawing[aria-label=' + JSON.stringify(title) + ']';
  const insert = '.document-ribbon [role=tab][aria-label="插入"]';
  const ribbon = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const form = label => '.form-popover [aria-label=' + JSON.stringify(label) + ']';
  const native = join(project, chartAuthoringFixture);

  async function select(ref) {
    await pressEnter('.worksheet-formula > input:first-child', ref);
    await until(() => evaluate('Boolean(' + ui(cell(ref) + '.worksheet-active-cell') + ')'), 'select editable chart anchor ' + ref);
  }
  async function switchTo(name) {
    await gridValue(name, 'A1');
  }
  async function chartPixels(title) {
    const selector = ui(canvas(title));
    await until(() => evaluate(selector + '?.getBoundingClientRect().width >= 285'), 'paint ' + title);
    return evaluate(`(() => {
      const plot = ${selector};
      const width = plot.width, height = plot.height;
      const context = plot.getContext('2d'), data = context.getImageData(0, 0, width, height).data;
      const pixel = (x, y) => [...data.subarray((y*width+x)*4,(y*width+x)*4+3)].join(',');
      // Accent 1–4 in this workbook's xl/theme/theme1.xml. The area fill
      // below uses 35% of accent 1 over the white plot background.
      const palette = ['21,96,130','233,113,50','25,107,36','15,158,213'];
      const colors = [0,0,0,0], horizontal = new Array(width).fill(0), vertical = new Array(height).fill(0);
      let fill = 0;
      for (let y = 40; y < height - 44; y++) for (let x = 40; x < width - 15; x++) {
        const color = pixel(x,y), index = palette.indexOf(color);
        if (index >= 0) colors[index]++;
        if (index === 0) { horizontal[x]++; vertical[y]++; }
        const [r,g,b] = color.split(',').map(Number);
        if (r >= 171 && r <= 175 && g >= 197 && g <= 201 && b >= 209 && b <= 213) fill++;
      }
      const segments = (bins, min) => bins.reduce((count, amount, index) =>
        count + (amount > min && (index === 0 || bins[index - 1] <= min) ? 1 : 0), 0);
      return { colors, fill, columnCount: segments(horizontal,20), barCount: segments(vertical,90),
        heights: [128,268,407,547].map(x => horizontal[x]),
        scatter: [[58,273],[210,121],[261,197],[617,45],[243,161]].map(([x,y]) => pixel(x,y)),
        legend: plot.getAttribute('aria-description'), legendKey: pixel(63,304) };
    })()`);
  }
  function verifyChart(type, pixels, changed = false) {
    const [blue, orange, green, violet] = pixels.colors;
    switch (type) {
      case 'bar':
        assert.equal(pixels.columnCount, 4);
        assert.ok(blue > 9000, JSON.stringify(pixels));
        if (changed) assert.ok(pixels.heights[0] > pixels.heights[2] && pixels.heights[2] > pixels.heights[1]
          && pixels.heights[1] > pixels.heights[3], JSON.stringify(pixels));
        else assert.ok(pixels.heights[3] > pixels.heights[1] && pixels.heights[1] > pixels.heights[2]
          && pixels.heights[2] > pixels.heights[0], JSON.stringify(pixels));
        break;
      case 'horizontalBar':
        assert.equal(pixels.barCount, 4);
        assert.ok(blue > 18000, JSON.stringify(pixels));
        break;
      case 'line':
        assert.ok(blue > 300 && blue < 2500 && pixels.fill < 200, JSON.stringify(pixels));
        break;
      case 'pie':
        assert.ok(blue > 2100 && orange > blue * 2 && green > blue * 1.4 && violet > orange, JSON.stringify(pixels));
        break;
      case 'area':
        assert.ok(blue > 250 && pixels.fill > 20000, JSON.stringify(pixels));
        break;
      case 'scatter':
        assert.deepEqual(pixels.scatter.slice(0, 4), Array(4).fill('21,96,130'));
        assert.notEqual(pixels.scatter[4], '21,96,130');
        break;
      default: assert.fail(type);
    }
  }
  async function chartCommand(name) {
    const command = ribbon(name);
    await until(() => evaluate('Boolean(' + ui(command) + ')'), 'available command ' + name);
    const group = await evaluate('(() => {const slot=' + ui(command) + '.closest(".office-group-slot");' +
      'return {mode:slot.dataset.officeGroup, label:slot.querySelector(".office-group-trigger").ariaLabel}})()');
    const label = '[aria-label=' + JSON.stringify(group.label) + ']';
    if (group.mode === 'compact') await hit('show group ' + name, '.document-ribbon .office-group-trigger' + label);
    if (group.mode === 'hidden') {
      await hit('show more groups', '.document-ribbon .office-group-overflow');
      await hit('show group ' + name, '[role=menuitem]' + label);
    }
    await hit(name, group.mode === 'inline' ? command : '.office-group-popup button[aria-label=' + JSON.stringify(name) + ']:not(:disabled)');
  }
  async function openSeries(title) {
    await hit('select the real chart object ' + title, chartNode(title));
    await hit('open Chart Format', '.document-ribbon [role=tab][data-office-tab="drawing"]');
    await chartCommand('编辑系列');
    await until(() => evaluate('Boolean(' + ui(form('系列名称')) + ')'), 'show current chart series property values');
  }

  await resize(1600, 1000);
  await openOffice(chartAuthoringFixture, grid);
  const original = readFileSync(native);
  await hit('open native worksheet edit mode', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'mount the editable worksheet controls');

  for (const [, sheet, type, title] of xlsxChartCases) {
    await switchTo(sheet);
    await select('E3');
    await hit('open the Insert ribbon for ' + sheet, insert);
    await hit('open Insert Chart', ribbon('按公式插入图表'));
    await until(() => evaluate('Boolean(' + ui(form('标题')) + ')'), 'show the chart type and data form');
    await valueOf(form('图表类型'), type);
    await valueOf(form('标题'), title);
    await valueOf(form('类别区域'), categorySource(sheet, type));
    await valueOf(form('数值区域'), valueSource(sheet));
    await valueOf(form('系列名称'), 'Observed shipments');
    if (type === 'bar') await valueOf(form('显示图例'), 'yes');
    await hit('write the native ' + type + ' chart', '.form-popover button[type=submit]');
    await waitForForm();
    verifyChart(type, await chartPixels(title));
    await shot('xlsx-74-created-' + type);
  }
  await switchTo('Column case');
  await openSeries('Shipment columns');
  assert.equal(await evaluate(ui(form('系列名称')) + '.value'), 'Observed shipments');
  await valueOf(form('系列名称'), revisedSeriesName);
  await valueOf(form('类别区域'), categorySource('Revised data'));
  await valueOf(form('数值区域'), valueSource('Revised data'));
  await hit('save the selected source area and native series name', '.form-popover button[type=submit]');
  await waitForForm();
  const edited = await chartPixels('Shipment columns');
  verifyChart('bar', edited, true);
  assert.equal(edited.legend, revisedSeriesName);
  assert.equal(edited.legendKey, '21,96,130');
  await shot('xlsx-74-revised-series-and-name');

  await switchTo('Pivot case');
  await select('B4');
  await hit('open Insert tools for the active PivotTable', insert);
  // The selected cell paints before the contextual PivotTable commands.
  await until(() => evaluate('Boolean(' + ui(ribbon('透视表详情')) + ')'), 'active cell belongs to the existing report');
  await chartCommand('透视图');
  await until(() => evaluate('Boolean(' + ui(form('标题')) + ')'), 'show PivotChart title control');
  await valueOf(form('标题'), pivotTitle);
  await hit('write the native PivotChart and chart format relationship', '.form-popover button[type=submit]');
  await waitForForm();
  const pivot = await chartPixels(pivotTitle);
  assert.equal(pivot.columnCount, 4);
  assert.ok(pivot.heights.slice(0, 3).every(height => height > pivot.heights[3]), JSON.stringify(pivot));
  await select('B4');
  await hit('open Insert report tools', insert);
  await chartCommand('透视表详情');
  await until(() => evaluate(ui('.sheet-pivot-details .sheet-pivot-charts') + '?.textContent.includes("Pivot case!ShipmentTotals")'), 'paint the new chart-to-report link');
  await shot('xlsx-74-created-pivot-chart');
  await click('.sheet-pivot-details header button');

  await saveDocument();
  assertChartAuthoringArchive(original, readFileSync(native), chartAuthoringFixture);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(native, join(savedChecklistSamples, chartAuthoringFixture));
  }
  await reopenSavedOffice(chartAuthoringFixture, grid);
  for (const [, sheet, type, title] of xlsxChartCases) {
    await switchTo(sheet);
    const pixels = await chartPixels(title);
    verifyChart(type, pixels, type === 'bar');
    if (type === 'bar') assert.equal(pixels.legend, revisedSeriesName);
    await shot('xlsx-74-reopened-' + type);
  }
  await switchTo('Pivot case');
  assert.equal((await chartPixels(pivotTitle)).columnCount, 4);
  await shot('xlsx-74-reopened-pivot-chart');
  await hit('open the reopened native series form in edit mode', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'remount native chart editing');
  await switchTo('Column case');
  await openSeries('Shipment columns');
  assert.deepEqual(await Promise.all(['系列名称','类别区域','数值区域'].map(label => evaluate(ui(form(label)) + '.value'))),
    [revisedSeriesName, categorySource('Revised data'), valueSource('Revised data')]);
  await shot('xlsx-74-reopened-native-series');
  await toggleMax(false);
  await resize(1280, 900);
  passed(...xlsxChartCases.map(([id]) => id), 'XLSX-E217', 'XLSX-E256', 'XLSX-E257');
}
