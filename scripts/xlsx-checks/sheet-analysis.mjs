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
import { join } from 'node:path';
import {test} from 'node:test';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'sheet-analysis');

const fixtures=checkFiles.fixtures;
const output=checkFiles.output;
const file=join(fixtures,'xlsx-92-sheet-background-and-split.xlsx');
const original=readFileSync(file);
const png=readFileSync(join(fixtures,'xlsx-92-sheet-background-tile.png'));
const source='workbook:sheet:1', totals='workbook:sheet:2';
const open=(bytes=original)=>createXlsxDocumentSession(file,bytes);
const wb=session=>session.readWorkbookView({view:'workbench'}).workbook;
const cell=(session,sheet,ref)=>session.readWorkbookView({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:8,columnCount:8})
  .rows.flatMap(row=>row.cells).find(cell=>cell.ref===ref);

test('XLSX-E145 native worksheet background embeds local image, reopens, and removes the lone image relationship',()=>{
  const session=open();
  session.apply({kind:'sheet.setBackgroundImage',sheetId:source,image:{mimeType:'image/png',dataBase64:png.toString('base64')}});
  const resource=wb(session).sheets[0].backgroundResourceId;
  assert.match(resource,/xl\/media\/worksheet-background-1\.png/u);
  assert.deepEqual(session.readPreviewResource(resource).bytes,png);
  const saved=session.save();
  const reopened=open(saved);
  assert.equal(wb(reopened).sheets[0].backgroundResourceId,resource);
  assert.match(reopened.readPart('xl/worksheets/sheet1.xml').toString(),/<(?:\w+:)?picture[^>]*r:id="rIdSheetBackground1"/u);
  reopened.apply({kind:'sheet.setBackgroundImage',sheetId:source,image:null});
  const removed=reopened.save();
  const final=open(removed);
  assert.equal(wb(final).sheets[0].backgroundResourceId,undefined);
  assert.ok(!final.entries().has(resource));

  writeFileSync(join(output,'xlsx-92-native-background-reopened.xlsx'),saved);
  writeFileSync(join(output,'xlsx-92-native-background-removed-reopened.xlsx'),removed);
});

test('XLSX-E146 E147 grouped source rows split to newly named worksheets and can then be consolidated from selected sources',()=>{
  const session=open();
  const plan=session.readWorkbookView({view:'selection-split',sheet:source,range:'A1:C5',keyColumn:1,prefix:'Run'});
  assert.deepEqual(plan.groups,[{name:'Run North',rows:2},{name:'Run East (2)',rows:2}]);
  assert.deepEqual(session.serialize(),original);
  session.apply({kind:'document.batch',commands:plan.commands});
  const north=wb(session).sheets.find(sheet=>sheet.name==='Run North').id;
  const east=wb(session).sheets.find(sheet=>sheet.name==='Run East (2)').id;
  assert.equal(cell(session,north,'B1').value,'Valve');
  assert.deepEqual([cell(session,north,'B2').value,cell(session,north,'B3').value],['Cedar','Pine']);
  assert.deepEqual([cell(session,east,'B2').value,cell(session,east,'B3').value],['Oak','Elm']);
  assert.equal(cell(session,north,'C3').value,'8.0 L');
  assert.equal(cell(session,north,'A2').style.backgroundColor.toLowerCase(),'#eaf3e3');
  assert.equal(cell(session,source,'B5').value,'Elm');
  const compound={sheetId:totals,sheet:totals,operation:'SUM',destination:'B3',sources:[{sheetId:north,range:'C2:C3'},{sheetId:east,range:'C2:C3'}]};
  const preview=session.readWorkbookView({view:'consolidateRanges',...compound});
  assert.deepEqual(preview.rows.flatMap(row=>row.fields.map(field=>field.value)),[10,13]);
  session.apply({kind:'sheet.consolidateRanges',...compound});
  const final=session.save();
  const reopened=open(final);
  assert.equal(cell(reopened,totals,'B3').value,'10');
  assert.equal(cell(reopened,totals,'B4').value,'13');
  assert.equal(cell(reopened,totals,'B3').formula,"SUM('Run North'!C2,'Run East (2)'!C2)");
  assert.equal(cell(reopened,north,'C3').value,'8.0 L');
  assert.equal(cell(reopened,source,'B5').value,'Elm');

  writeFileSync(join(output,'xlsx-92-native-split-consolidation-reopened.xlsx'),final);
});
