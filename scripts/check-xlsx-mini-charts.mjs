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
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const miniChartFixture = 'xlsx-102-sparklines-and-native-chart-caches.xlsx';
export const vendorSparklineFixture = 'xlsx-131-excel-authored-sparklines.xlsx';
export const xlsxChartPart = 'xl/charts/chart1.xml';
const worksheet = 'xl/worksheets/sheet1.xml';
const changedParts = (before, after) => [...new Set([...Object.keys(before),...Object.keys(after)])]
  .filter(part=>!Buffer.from(before[part] ?? []).equals(Buffer.from(after[part] ?? []))).sort();

export function assertMiniChartPackage(source, reopened) {
  const original = unzipSync(source), after = unzipSync(reopened);
  assert.deepEqual(changedParts(original,after),[xlsxChartPart,worksheet]);
  const xml = strFromU8(after[worksheet]);
  assert.match(xml,/<x14:sparklineGroup\b(?=[^>]*\btype="column")(?=[^>]*\bxr2:uid="\{[^"]+\}")[^>]*>/u);
  for (const [row, address] of [[11,'H11'],[12,'H12']]) {
    assert.match(xml,new RegExp('<xm:f>\'Route data\'!B'+row+':E'+row+'</xm:f><xm:sqref>'+address+'</xm:sqref>','u'));
  }
  const refreshed = strFromU8(after[xlsxChartPart]);
  const prior = strFromU8(original[xlsxChartPart]);
  assert.match(prior,/<c:pt idx="2"><c:v>103<\/c:v>/u);
  assert.match(prior,/<c:v>Obsolete projected title<\/c:v>/u);
  const stable = /<c:f>([^<]+)<\/c:f>/gu;
  assert.deepEqual(Array.from(refreshed.matchAll(stable),item=>item[1]),Array.from(prior.matchAll(stable),item=>item[1]));
  const unpack = (tag, xml) => {
    const pattern = new RegExp('<c:'+tag+'>([\\s\\S]*?)</c:'+tag+'>','gu');
    return Array.from(xml.matchAll(pattern), ([, text])=>({
      count:Number(text.match(/<c:ptCount val="(\d+)"\s*\/>/u)?.[1]),
      points:Array.from(text.matchAll(/<c:pt idx="(\d+)"><c:v>([^<]*)<\/c:v><\/c:pt>/gu),([,i,value])=>[Number(i),value]),
    }));
  };
  assert.deepEqual(unpack('strCache',refreshed),[
    {count:1,points:[[0,'Actual survey totals']]},
    {count:1,points:[[0,'Measured load']]},
    {count:4,points:[[0,'Before'],[1,'Transfer'],[3,'Final']]},
  ]);
  assert.match(refreshed,/<c:formatCode>0\.00<\/c:formatCode>/u);
  assert.deepEqual(unpack('numCache',refreshed),[{count:4,points:[[0,'3'],[1,'-1'],[3,'7']]}]);
}

export function assertVendorSparklinePackage(source, saved) {
  const before = unzipSync(source), after = unzipSync(saved);
  const bookPart = 'xl/workbook.xml';
  assert.deepEqual(changedParts(before, after), [bookPart,worksheet]);
  const withoutCalculation = bytes => strFromU8(bytes).replace(/\r\n/gu,'\n').replace(/<calcPr\b[^>]*\/>/u,'').replace(/\s+\/>/gu,'/>');
  const pointer=/<xr:revisionPtr\b[^>]*\/>/u;
  assert.match(strFromU8(before[bookPart]),pointer);
  assert.doesNotMatch(strFromU8(after[bookPart]),pointer);
  assert.equal(withoutCalculation(after[bookPart]),withoutCalculation(before[bookPart]).replace(pointer,''),
    'only the calculation properties and removal of the Excel runtime pointer may change in the workbook XML');
  assert.match(strFromU8(after[bookPart]),/<calcPr\b[^>]*\bfullCalcOnLoad="1"/u);
  const dimension = bytes => /<dimension\b[^>]*\bref="([^"]+)"/u.exec(strFromU8(bytes))?.[1];
  assert.equal(dimension(before[worksheet]), 'B1:M3');
  assert.equal(dimension(after[worksheet]), dimension(before[worksheet]));
  function authoredGroups(bytes) {
    const extension = /<x14:sparklineGroups\b[^>]*>[\s\S]*?<\/x14:sparklineGroups>/u.exec(strFromU8(bytes))?.[0];
    assert.ok(extension, 'the authored worksheet has native Excel sparkline groups');
    assert.equal([...extension.matchAll(/<x14:sparklineGroup\b/gu)].length, 2);
    return extension.replace(/\s+\/>/gu, '/>');
  }
  assert.equal(authoredGroups(after[worksheet]), authoredGroups(before[worksheet]));
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const dir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const out = resolve(process.argv[3] ?? 'dist/test-results/xlsx-mini-charts');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const path = join(dir,miniChartFixture);
  const original = readFileSync(path);
  const book = open(path,original);
  const current = active => active.readWorkbookView({view:'workbench'}).workbook.sheets[0];
  const source = current(book);
  const {id:sheetId} = source;
  const save = () => book.save();
  const edit = command => book.apply({sheetId,...command});
  const spark = {kind:'sheet.insertSparkline',source:"'Route data'!B11:E12",destination:'H11:H12',type:'line'};
  assert.throws(()=>edit({...spark,destination:'H11'}),/must align/u);
  assert.deepEqual(save(),original);
  const insert = edit(spark);
  assert.equal(insert.structuralChanges[0].property,'sparklines');
  assert.deepEqual(insert.changedParts,[worksheet]);
  const first = current(book).sparklines;
  assert.throws(()=>edit(spark),/already used/u);
  for (const type of ['column','stacked','line','column']) {
    const changed = edit({kind:'sheet.setSparklineType',groupId:first[0].group.id,type});
    assert.equal(changed.structuralChanges[0].property,'sparklineType');
    assert.deepEqual(changed.changedParts,[worksheet]);
    assert.ok(current(book).sparklines.every(item=>item.group.type===type && item.group.uid===first[0].group.uid));
  }
  const cached = edit({kind:'sheet.refreshChartCaches',drawingId:source.drawings[0].id});
  assert.equal(cached.structuralChanges[0].property,'chartCaches');
  assert.deepEqual(cached.changedParts,[xlsxChartPart]);
  assert.equal(edit({kind:'sheet.refreshChartCaches',drawingId:source.drawings[0].id}).changed,false);
  const saved = save();
  assertMiniChartPackage(original,saved);
  const reopened = open(path,saved);
  const result = current(reopened);

  test('XLSX-E266 writes every local source row into its corresponding native sparkline destination', ()=>{
    assert.deepEqual(result.sparklines.map(item=>[item.targetCell,item.dataFormula,item.values]),[
      ['H11',"'Route data'!B11:E11",[4,-3,2,9]],['H12',"'Route data'!B12:E12",[2,6,-3,5]],
    ]);
  });
  test('XLSX-E267 changes the native group type while preserving its identity, positions and bound source values', ()=>{
    assert.deepEqual(result.sparklines.map(item=>item.group),first.map(item=>({...item.group,type:'column'})));
    assert.deepEqual(result.sparklines.map(item=>item.id),first.map(item=>item.id));
  });
  test('XLSX-E268 refreshes native title, series, category and numeric caches from local inputs and preserves sparse positions', ()=>{
    const oldChart = source.drawings[0].chart, chart = reopened.ast().preview.workbook.sheets[0].drawings[0].chart;
    assert.equal(oldChart.plots[0].series[0].name,'Obsolete series name');
    assert.equal(chart.title,'Actual survey totals');
    const series = chart.plots[0].series[0];
    assert.equal(series.name,'Measured load');
    assert.deepEqual(series.categories,['Before','Transfer','','Final']);
    assert.deepEqual(series.values,[3,-1,undefined,7]);
    assert.equal(series.numberFormat,'0.00');
  });
  test('XLSX sparklines invalidate scalar caches for changed dates, formulas and cross-sheet sources only', () => {
    const file = join(dir,vendorSparklineFixture);
    const clean = readFileSync(file);
    const second = 'xl/worksheets/sheet2.xml';
    function check(expected,sheetIndex,cell,...changes) {
      const parts = unzipSync(clean);
      for (const [part,pattern,replacement] of changes) {
        const before = strFromU8(parts[part]);
        const updated = before.replace(pattern,replacement);
        assert.notEqual(updated,before,part);
        parts[part] = strToU8(updated);
      }
      const session = open(file,Buffer.from(zipSync(parts,{level:0})));
      try {
        const sheets = session.readWorkbookView({view:'workbench'}).workbook.sheets;
        const sheet = sheets[sheetIndex].id;
        assert.equal(session.apply({kind:'sheet.setCell',sheet,cell,value:44}).changed,true);
        const xml = strFromU8(unzipSync(session.save())['xl/workbook.xml']);
        assert.equal(/<calcPr\b[^>]*\bfullCalcOnLoad="1"/u.test(xml),expected,cell);
      } finally { session.close() }
    }
    const range = [worksheet,/Sheet1!B1:M1/gu,'Sheet1!C1:M1'];
    const vertical = [second,/Sheet2!A3:A30/gu,'Sheet2!A4:A30'];
    check(false,0,'B1',range);
    check(false,1,'A3',vertical);
    check(true,1,'A3',vertical,[worksheet,/Sheet1!B1:M1/gu,"'Sheet2'!$A$3:$A$14"]);
    check(true,0,'B1',range,[worksheet,'<c r="C1"><v>2</v>','<c r="C1"><f>B1/2</f><v>2</v>']);
    check(true,0,'B1',range,[worksheet,/<x14:sparklineGroup /gu,'<x14:sparklineGroup dateAxis="1" '],
      [worksheet,/<x14:sparklines>/gu,'<xm:f>Sheet1!B1:L1</xm:f><x14:sparklines>']);
  });
  test('XLSX-P252/P253/V516 reads authentic Excel sparkline groups and preserves them while their live data changes', () => {
    const excelPath = join(dir,vendorSparklineFixture);
    const authored = readFileSync(excelPath);
    const excel = open(excelPath,authored);
    const first = current(excel);
    const values = [4,2,7,-2,-5,4,3,6,-2,0,-3,1];
    assert.deepEqual(first.sparklines.map(item => [item.targetCell, item.dataFormula, item.group.type, item.values]), [
      ['A2','Sheet1!B1:M1','line',values], ['A3','Sheet1!B1:M1','column',values],
    ]);
    assert.equal(first.sparklines[0].group.uid, '{1C5C5DE0-3C09-4CB3-A3EC-9E763301EC82}');
    assert.equal(first.sparklines[1].group.uid, '{08587BFA-7A8C-43D9-9030-520BAE0834C0}');
    assert.equal(excel.apply({kind:'sheet.setCell',sheet:first.id,cell:'B1',value:20}).changed,true);
    const expected = [20,...values.slice(1)];
    assert.deepEqual(current(excel).sparklines.map(item=>item.values), [expected,expected]);
    const compiled = excel.save();
    assertVendorSparklinePackage(authored,compiled);
    const reopened = open(excelPath,compiled);
    assert.deepEqual(current(reopened).sparklines.map(item => item.values), [expected,expected]);
    assert.deepEqual(current(reopened).sparklines.map(item => item.group), first.sparklines.map(item=>item.group));
    mkdirSync(out,{recursive:true});
    writeFileSync(join(out,vendorSparklineFixture),compiled);
  });
  mkdirSync(out,{recursive:true});
  writeFileSync(join(out,miniChartFixture),saved);
}
