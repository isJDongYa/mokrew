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
const checkFiles = documentCheck('xlsx', 'standard-parts');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const filename = 'xlsx-62-soundings-standard-parts.xlsx';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const spreadsheet = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const source = 'xl/workbook.xml';
const worksheet = 'xl/worksheets/sheet1.xml';
const specimens = [
  ['rCalculationOrder','calcChain','xl/inspection-order.xml',spreadsheet+'calcChain+xml',source],
  ['rMapDefinitions','xmlMaps','xl/sounding-maps.xml','application/xml',source],
  ['rHarborConnection','connections','xl/station-connections.xml',spreadsheet+'connections+xml',source],
  ['rVolatileReadings','volatileDependencies','xl/volatile-readings.xml',spreadsheet+'volatileDependencies+xml',source],
  ['rIndividualCells','tableSingleCells','xl/worksheet-soundings.xml',spreadsheet+'tableSingleCells+xml',worksheet],
  ['rSavedQuery','queryTable','xl/cached-query.xml',spreadsheet+'queryTable+xml','xl/tables/soundings.xml'],
  ['rSurveyProperties','customXmlProps','customXml/survey-properties.xml','application/vnd.openxmlformats-officedocument.customXmlProperties+xml','customXml/survey-notes.xml'],
  ['rEmbeddedLedger','package','xl/embeddings/calibration-notes.xlsx',spreadsheet+'sheet',worksheet],
  ['rChartCallouts','chartUserShapes','xl/drawings/charts/chart-callouts.xml','application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml','xl/drawings/charts/chart1.xml'],
  ['rAudibleConfirmation','audio','xl/media/first-sounding-confirmation.wav','audio/wav','xl/drawings/drawing1.xml'],
];

test('XLSX-V001 real part catalog and worksheet values through native AST save and reopen',async () => {
  await withDocumentWorkspace(checkFiles.output, 'Sounding archive test', async (root, call) => {
    const path = join(root,filename);
    copyFileSync(join(fixtures,filename),path);
    const open = async () => (await call('document.open',{ path })).id;
    const preview = async (id,view,options={}) => (await call('document.preview',{ id,view,...options })).content;
    const section = (id,name,query) => preview(id,'workbook-package',{ section:name,query });
    const first = unzipSync(readFileSync(path));
    async function verifyPackage(id) {
      for(const [idKey,role,part,mime,owner] of specimens) {
        const links = (await section(id,'relationships',idKey)).rows;
        assert.equal(links.length,1,idKey);
        const [row] = links;
        assert.deepEqual([row.id,row.type,row.resolved,row.mode,row.source,row.issue],[idKey,office+role,part,'Internal',owner,undefined]);
        const exact = (await section(id,'parts',part)).rows.find(item=>item.path===part);
        assert.deepEqual([exact.contentType,exact.declaration,exact.incoming,exact.bytes],[mime,'Override',1,first[part].length]);
      }
    }
    const id = await open();
    const workbench = (await preview(id,'workbench')).workbook;
    const sheet = workbench.sheets[0].id;
    const cells = async id => new Map((await preview(id,'grid',{ sheet,rowStart:1,rowCount:11,columnStart:1,columnCount:4 })).rows
      .flatMap(item=>item.cells).map(cell=>[cell.ref,cell.value]));
    let grid = await cells(id);
    assert.deepEqual([grid.get('A1'),grid.get('B5'),grid.get('D9')],['SOUNDINGS STANDARD PARTS','14','94']);
    await verifyPackage(id);

    await call('document.mode',{ id,edit:true });
    await call('document.command',{ id,command:{ kind:'sheet.setViewState',sheetId:sheet,workbookViewId:0,showGridLines:false } });
    await call('document.save',{ id });
    const saved = unzipSync(readFileSync(path));
    for (const [, ,part] of specimens) assert.deepEqual(saved[part],first[part],part);
    await call('document.discard',{ id });
    const after = await open();
    await verifyPackage(after);
    grid = await cells(after);
    assert.deepEqual([grid.get('A1'),grid.get('B5'),grid.get('D9')],['SOUNDINGS STANDARD PARTS','14','94']);
    assert.equal((await preview(after,'workbench')).workbook.sheets[0].view.showGridLines,false);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-62-native-standard-parts-reopened.xlsx'));
  });
});
