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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'range-rules');

const fixture=resolve(checkFiles.fixtures,'xlsx-93-native-range-rules.xlsx');
const output=checkFiles.output;
const entries=readFileSync(fixture);
const open=(buffer=entries)=>createXlsxDocumentSession(fixture,buffer);
const input='workbook:sheet:1';
const reserve='workbook:sheet:2';
const report='workbook:sheet:3';
const move=(destinationSheetId,destinationCell,range)=>({kind:'sheet.moveRange',sourceSheetId:input,destinationSheetId,destinationCell,range});
const info=(session,id)=>session.readWorkbookView({view:'workbench'}).workbook.sheets.find(sheet=>sheet.id===id);
const cells=(session,sheet)=>Object.fromEntries(session.readWorkbookView({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:13,columnCount:8})
  .rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
const percentage=cell=>cell.conditionalFormatting.visuals.find(visual=>visual.kind==='dataBar').percentage;
const xml=(bytes,name)=>Buffer.from(unzipSync(bytes)[`xl/worksheets/${name}.xml`]).toString();
const save=(session,name)=>{
  const bytes=session.save();

  writeFileSync(join(output,name),bytes);
  return bytes;
};

test('native range cut preserves grouped conditional coverage and validation after a partial move',()=>{
  const session=open();
  session.apply(move(input,'G4','A3:C4'));
  let sheet=info(session,input);
  assert.deepEqual(sheet.conditionalFormattingRules.find(rule=>rule.type==='dataBar').ranges,['A2','A5','G4:G5']);
  assert.deepEqual(sheet.dataValidations.filter(item=>item.source==='base').map(item=>item.ranges),[['B2','B5'],['H4:H5']]);
  assert.deepEqual(sheet.dataValidations.filter(item=>item.source==='x14').map(item=>item.ranges),[['C2','C5'],['I4:I5']]);
  assert.equal(new Set(sheet.dataValidations.filter(item=>item.source==='x14').map(item=>item.uid)).size,2);
  const direct=cells(session,input);
  assert.equal(percentage(direct.A2),10);
  assert.equal(percentage(direct.A5),100);
  assert.ok(percentage(direct.G4)<percentage(direct.G5));
  assert.equal(cells(session,report).A2.formula,"'Intake line'!$G$4");
  session.undo();
  assert.deepEqual(session.serialize(),entries);
  session.redo();
  const saved=save(session,'xlsx93-native-partial-rule-move-reopened.xlsx');
  assert.match(xml(saved,'sheet1'),/<xm:sqref>A2 A5 G4:G5<\/xm:sqref>/);
  sheet=info(open(saved),input);
  assert.deepEqual(sheet.conditionalFormattingRules.find(rule=>rule.type==='dataBar').ranges,['A2','A5','G4:G5']);
  assert.equal(sheet.dataValidations.filter(item=>item.source==='x14').length,2);
});

test('native cross-sheet cut preserves fallback/extension association and replaces validation only inside the destination',()=>{
  const session=open();
  session.apply(move(reserve,'D8','A2:C5'));
  assert.equal(session.state().revision,1);
  const saved=save(session,'xlsx93-native-cross-sheet-rules-reopened.xlsx');
  const reopened=open(saved);
  const source=info(reopened,input);
  const destination=info(reopened,reserve);
  assert.equal(source.conditionalFormattingRules.length,0);
  assert.equal(source.dataValidations.length,0);
  assert.deepEqual(destination.conditionalFormattingRules.map(rule=>rule.ranges),[['D8:D11']]);
  assert.deepEqual(destination.dataValidations.map(rule=>[rule.source,rule.ranges,rule.formula1]),[
    ['base',['E12'],'"Before,After"'],['base',['E8:E11'],'"Ready,Hold"'],['x14',['F8:F11'],'0'],
  ]);
  assert.match(xml(saved,'sheet2'),/<xm:sqref>D8:D11<\/xm:sqref>/);
  assert.match(xml(saved,'sheet2'),/<xm:sqref>F8:F11<\/xm:sqref>/);
  assert.equal(xml(saved,'sheet2').match(/05636653-05A3-482F-AB48-8E17A680ADDB/g)?.length,2);
  assert.doesNotMatch(xml(saved,'sheet1'),/05636653-05A3-482F-AB48-8E17A680ADDB/);
  const moved=cells(reopened,reserve);
  assert.equal(moved.F8.formula,'D8*2');
  assert.equal(moved.F11.formula,'D11*2');
  assert.ok(percentage(moved.D8)<percentage(moved.D10));
  assert.ok(percentage(moved.D10)<percentage(moved.D11));
  assert.equal(cells(reopened,report).A2.formula,"'Reserve line'!$D$9");
  assert.equal(cells(reopened,report).B2.formula,"SUM('Reserve line'!D8:D11)");
});
