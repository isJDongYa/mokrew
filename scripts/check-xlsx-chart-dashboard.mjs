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
import { strFromU8, unzipSync } from 'fflate';

export const dashboardFixture = 'xlsx-122-refreshable-chart-dashboard.xlsx';
export const dashboardTitle = 'Pier flow dashboard';
export const dashboardRange = 'C4:F8';
export const dashboardSource = "Pier's data";
const sourceReference = "'Pier''s data'!";
const chartPart = index => `xl/charts/chart${index}.xml`;

export function assertDashboardPackage(original, saved) {
  const before = unzipSync(original), after = unzipSync(saved);
  const part = name => strFromU8(after[name]);
  assert.deepEqual(after['xl/worksheets/sheet2.xml'], before['xl/worksheets/sheet2.xml'], 'archive worksheet data survives byte-for-byte');
  assert.match(part('xl/workbook.xml'), /<(?:\w+:)?sheet\b[^>]*name="Pier flow dashboard"/u);
  assert.match(part('xl/_rels/workbook.xml.rels'), /Target="worksheets\/mokrew-sheet-3\.xml"/u);
  const worksheet = part('xl/worksheets/mokrew-sheet-3.xml');
  assert.match(worksheet, /<sheetView\b[^>]*showGridLines="0"/u);
  assert.match(worksheet, /<mergeCell\b[^>]*ref="B1:M2"/u);
  assert.match(worksheet, /<hyperlink\b[^>]*location="'Pier''s data'!\$C\$4"/u);
  const drawing = part('xl/drawings/drawing1.xml');
  assert.equal([...drawing.matchAll(/<xdr:twoCellAnchor>/gu)].length, 2);
  const relationships = part('xl/drawings/_rels/drawing1.xml.rels');
  for (const [index, column, label, values] of [[1,'D','Verified flow',[20,12,9,15]], [2,'E','Reserve',[40,24,undefined,30]]]) {
    const xml = part(chartPart(index));
    assert.ok(relationships.includes(`Target="../charts/chart${index}.xml"`));
    assert.ok(xml.includes(`<c:f>${sourceReference}$${column}$4</c:f>`), xml);
    assert.ok(xml.includes(`<c:f>${sourceReference}$C$5:$C$8</c:f>`), xml);
    assert.ok(xml.includes(`<c:f>${sourceReference}$${column}$5:$${column}$8</c:f>`), xml);
    assert.ok(xml.includes(`<c:v>${label}</c:v>`), xml);
    const cache = xml.match(/<c:numCache>[\s\S]*?<\/c:numCache>/u)?.[0];
    assert.ok(cache && cache.includes('<c:ptCount val="4"/>'));
    assert.deepEqual([...cache.matchAll(/<c:pt idx="(\d+)"><c:v>(\d+)<\/c:v><\/c:pt>/gu)].map(x => [Number(x[1]),Number(x[2])]),
      values.flatMap((value,row) => value === undefined ? [] : [[row,value]]));
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const file = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx', dashboardFixture);
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-chart-dashboard');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createXlsxDocumentSession:open } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const original = readFileSync(file), doc = open(file,original);
  const book = session => session.readWorkbookView({view:'workbench'}).workbook.sheets;
  const [source] = book(doc);
  const options = {kind:'workbook.createChartDashboard',sheetId:source.id,range:dashboardRange,name:dashboardTitle};
  const newestSheet = session => book(session).at(-1);
  const charts = session => newestSheet(session).drawings.map(drawing => drawing.chart);

  test('XLSX-E274 creates, refreshes and reopens a native worksheet dashboard with charts connected to the selected cells',()=>{
    assert.throws(()=>doc.apply({...options,range:'C4:C8'}),/category column/u);
    assert.throws(()=>doc.apply({...options,range:'E4:F8'}),/no numeric values/u);
    assert.equal(book(doc).length,2);
    const edit = doc.apply(options);
    assert.equal(edit.structuralChanges[0].property,'worksheets');
    assert.equal(newestSheet(doc).name,dashboardTitle);
    assert.deepEqual(charts(doc).map(chart=>chart.title),['Flow rate','Reserve']);
    assert.deepEqual(charts(doc)[0].plots[0].series[0].values,[6,12,9,15]);
    assert.equal(doc.undo(),true);
    assert.equal(book(doc).length,2);
    assert.equal(doc.redo(),true);
    const dashboard = newestSheet(doc);
    const [left,right] = dashboard.drawings;
    assert.equal(left.anchor.from.column,2);
    assert.equal(right.anchor.from.column,8);
    assert.equal(right.anchor.from.row,left.anchor.from.row);
    assert.throws(()=>doc.apply(options),/duplicate XLSX sheet name/iu);

    const title=doc.apply({kind:'sheet.setCell',sheet:source.id,cell:'D4',value:'Verified flow'});
    assert.deepEqual(title.changedParts.filter(part=>part.startsWith('xl/charts/')),[chartPart(1)]);
    const changed=doc.apply({kind:'sheet.setTypedCell',sheetId:source.id,cell:'D5',content:{kind:'number',value:20}});
    assert.deepEqual(changed.changedParts.filter(part=>part.startsWith('xl/charts/')),[chartPart(1),chartPart(2)]);
    assert.ok(changed.structuralChanges.some(change=>change.property==='chartCaches'));
    assert.deepEqual(charts(doc).map(chart=>[chart.title, chart.plots[0].series[0].values[0]]),[['Verified flow',20],['Reserve',40]]);
    const cache = doc.apply({kind:'sheet.refreshWorksheetCharts',sheetId:dashboard.id});
    assert.equal(cache.changed,false,'both charts were synchronized by the precedent edit');
    const saved = doc.save();
    assertDashboardPackage(original,saved);
    const reopened = open(file,saved);
    assert.deepEqual(charts(reopened),charts(doc));
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,dashboardFixture),saved);
  });
}
