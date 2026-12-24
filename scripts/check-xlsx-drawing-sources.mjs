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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync, strFromU8, strToU8 } from 'fflate';

export const drawingSourcesFixture = 'xlsx-91-drawing-sources.xlsx';
export const updatedChartTitle = 'Approved regional release';
export const drawingSourceRows = Array.from({length:21},(_,index) => 'XLSX-P' + String(243 + index));
export function verifyDrawingSourceArchive(beforeBytes, afterBytes) {
  const before = unzipSync(beforeBytes), after = unzipSync(afterBytes);
  for (const part of Object.keys(before).filter(name => /^xl\/(?:charts|drawings|media)\//u.test(name) || name === 'xl/worksheets/sheet1.xml')) {
    if (part === 'xl/charts/chart1.xml') {
      const expected=strFromU8(before[part]).replace('<c:v>Cached regional figures</c:v>','<c:v>'+updatedChartTitle+'</c:v>');
      assert.ok(expected.includes('<c:v>'+updatedChartTitle+'</c:v>'));
      assert.deepEqual(after[part],strToU8(expected),'only the linked title cache follows the A2 edit');
    } else assert.deepEqual(after[part], before[part], part);
  }
  assert.notDeepEqual(after['xl/worksheets/sheet2.xml'],before['xl/worksheets/sheet2.xml']);
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-drawing-sources');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const path = join(fixtures, drawingSourcesFixture);
  const original = readFileSync(path);
  const source = open(path,original);
  const info = (book,name) => book.readWorkbookView({view:'workbench'}).workbook.sheets.find(item => item.name === name);
  const raw = (book,name) => book.ast().preview.workbook.sheets.find(item => item.name === name);
  assert.equal(info(source,'Chart records').drawings[0].chart.title,'Regional release figures');
  source.apply({kind:'sheet.setTypedCell',sheetId:info(source,'Chart records').id,cell:'A2',
    content:{kind:'inlineString',value:{kind:'plain',text:updatedChartTitle}}});
  const saved = source.save();
  verifyDrawingSourceArchive(original,saved);
  const reopened = open(path,saved);
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,drawingSourcesFixture),saved);
  const layout = info(reopened,'Drawings');
  const [tile, key, assembly] = layout.drawings;
  const [base, inner] = assembly.tree.children;
  const chart = raw(reopened,'Chart records').drawings[0].chart;
  const [column, line] = chart.plots;
  const left = column.series[0], right = line.series[0];
  const date = raw(reopened,'Calendar source').drawings[0].chart;

  test('XLSX-P243 reads a native absolute anchor and its fixed footprint', () => {
    assert.deepEqual(key.anchor,{kind:'absolute',x:285,y:70,width:174,height:68});
    assert.equal(key.anchorSource.editAs,'absolute');
  });
  test('XLSX-P244 reads an explicitly moved one-cell anchor with its associated native extent', () => {
    assert.deepEqual(tile.anchor,{kind:'oneCell',from:{row:4,column:2,rowOffset:5,columnOffset:7},width:158,height:68});
    assert.equal(tile.anchorSource.editAs,'oneCell');
  });
  test('XLSX-P245 reads both endpoints of a standard two-cell anchor', () => {
    assert.deepEqual(assembly.anchor,{kind:'twoCell',from:{row:4,column:6,rowOffset:13,columnOffset:9},
      to:{row:11,column:10,rowOffset:4,columnOffset:18}});
  });
  test('XLSX-P246 keeps native movement-only mode independent of two-cell rectangle storage', () => {
    assert.deepEqual([assembly.anchorSource.editAs,assembly.anchorSource.moveWithCells,assembly.anchorSource.resizeWithCells],
      ['oneCell',true,false]);
    assert.deepEqual([key.anchorSource.locksWithSheet,assembly.anchorSource.printsWithSheet],[false,false]);
  });
  test('XLSX-P247 preserves exact EMU offsets and scaled drawing geometry', () => {
    assert.equal(key.anchorSource.xEmu,285*9525);
    assert.equal(tile.anchorSource.from.columnOffsetEmu,7*9525);
    assert.equal(assembly.anchorSource.to.columnOffsetEmu,18*9525);
    assert.equal(assembly.tree.transform.emu.rotation,900000);
    assert.equal(assembly.tree.transform.rotation,15);
  });
  test('XLSX-P248 reads independent nested group origins, widths and horizontal flipping', () => {
    assert.deepEqual([assembly.tree.transform.childX,assembly.tree.transform.childY,assembly.tree.transform.childWidth],[40,10,200]);
    assert.deepEqual([inner.transform.x,inner.transform.y,inner.transform.childX,inner.transform.childWidth,inner.transform.flipX],[88,38,10,100,true]);
  });
  test('XLSX-P249 reads all four picture crop margins from the native source rectangle', () => {
    assert.deepEqual(tile.crop,{left:.25,right:.25,top:0,bottom:0});
  });
  test('XLSX-P250 tracks native stacking order independently of geometry', () => {
    assert.deepEqual(layout.drawings.map(item=>item.name),['Four-band tile','Calibration key','Assembly group']);
    assert.deepEqual([base.name,inner.name],['Foundation panel','Offset subgroup']);
    assert.deepEqual(inner.children.map(item=>item.name),['Overlay panel','Inspection patch']);
    assert.deepEqual(inner.children.map(item=>item.shape),['ellipse','roundRect']);
  });
  test('XLSX-P251 reads distinct DrawingML alternative text and title instead of substituting file names', () => {
    assert.equal(tile.alt,'Green and blue bands in the image crop');
    assert.equal(tile.title,'Calibrated strip');
    assert.equal(key.alt,'Calibration baseline key');
  });
  test('XLSX-P252 binds each native sparkline input formula to its precise destination cell', () => {
    assert.deepEqual(layout.sparklines.map(item=>[item.targetCell,item.dataFormula,item.values]),[
      ['H15',"'Chart records'!B12:E12",[-1,2,1,5]], ['H16',"'Chart records'!B13:E13",[2,4,3,5]],
    ]);
  });
  test('XLSX-P253 reads shared sparkline dates, scaled axes, markers and style', () => {
    const [first,second] = layout.sparklines;
    assert.deepEqual(first.group,second.group);
    assert.deepEqual(first.dates,[46023,46028,46048,46055]);
    assert.deepEqual([first.group.minAxisType,first.group.maxAxisType,first.group.lineWeight,first.group.displayEmptyCellsAs],['group','group',1.5,'gap']);
    assert.equal(first.group.markers,true);
    assert.equal(first.group.colors.series.rgb,'FF297E8D');
    assert.deepEqual([first.groupMinimum,first.groupMaximum],[-1,5]);
  });
  test('XLSX-R061 retains the populated sparklines on the current worksheet grid after saving', () => {
    for (const [index,item] of layout.sparklines.entries()) assert.deepEqual(item.target,{row:15+index,column:8});
  });
  test('XLSX-P254 reads a classic line plot and mixed native column/line plot in order', () => {
    assert.equal(chart.format,'classic');
    assert.deepEqual(chart.plots.map(item=>[item.type,item.direction]),[['bar','column'],['line',undefined]]);
    assert.deepEqual(date.plots.map(item=>item.type),['line']);
  });
  test('XLSX-P255 reads independent series-name, category, and numeric-range references', () => {
    assert.equal(left.nameFormula,"'Chart records'!$B$3");
    assert.equal(left.categoryFormula,"'Chart records'!$A$4:$A$7");
    assert.equal(left.valueFormula,"'Chart records'!$B$4:$B$7");
    assert.equal(right.valueFormula,"'Chart records'!$C$4:$C$7");
  });
  test('XLSX-P256 reads cached chart values and category labels from raw chart XML', () => {
    assert.deepEqual(left.categories,['Q1','Q2','Q3','Q4']);
    assert.deepEqual(left.values,[4,8,6,10]);
    assert.deepEqual(right.values,[7,11,9,16]);
  });
  test('XLSX-P257 reads independent title and point-label text source references', () => {
    assert.deepEqual(chart.titleSource,{type:'reference',formula:"'Chart records'!$A$2",value:updatedChartTitle});
    assert.equal(info(reopened,'Chart records').drawings[0].chart.title,updatedChartTitle);
    assert.deepEqual(left.dataLabels.points[0].textSource,{type:'reference',formula:"'Chart records'!$D$4",value:'Verified sample'});
  });
  test('XLSX-P258 reads native category, value and calendar axes', () => {
    assert.deepEqual(chart.axes.map(item=>item.type),['category','value','category','value']);
    assert.deepEqual(date.axes.map(item=>item.type),['date','value']);
  });
  test('XLSX-P259 binds a secondary plot to its right native value axis and paired category axis', () => {
    const value = chart.axes.find(item=>item.position==='right');
    assert.equal(line.axisIds[1],value.id);
    assert.ok(!column.axisIds.includes(value.id));
    assert.equal(line.axisIds[0],value.crossesAxisId);
  });
  test('XLSX-P260 reads mode, amount, direction and cap configuration of persisted error bars', () => {
    assert.deepEqual(left.errorBars,[{direction:'y',sign:'both',type:'fixedVal',amount:2,endCaps:false}]);
  });
  test('XLSX-P261 preserves trendline model parameters and display flags', () => {
    const [line] = right.trendlines;
    assert.deepEqual([line.name,line.type,line.forward,line.backward,line.intercept,line.displayEquation,line.displayRSquared],
      ['Signal fit','linear',2,1,0,true,true]);
  });
  test('XLSX-P262 resolves both related chart style and color style parts with exact identity', () => {
    assert.equal(chart.builtInStyle,12);
    assert.equal(chart.chartStyle.id,371);
    assert.equal(chart.chartStyle.components.find(item=>item.name==='dataPoint').fillIndex,2);
    assert.deepEqual([chart.colorStyle.id,chart.colorStyle.method],[72,'cycle']);
    assert.deepEqual(chart.colorStyle.colors.map(item=>item.value),['8A61AD','3F9577']);
    assert.deepEqual(chart.colorStyle.variations,[[{kind:'lumMod',value:'95000'}]]);
  });
  test('XLSX-P263 reads the authored legend location from native records', () => {
    assert.equal(chart.legend.position,'right');
  });
}
