import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-standard-parts');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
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
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx62-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const runtime = new RunningTree(join(root,'state'));
  const path = join(root,filename);
  copyFileSync(join(fixtures,filename),path);
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path:root,name:'Sounding archive test' });
    const call = (action,args) => runtime.dispatch(action,{ workspace:workspace.id,homeWorkspace:workspace.id,...args });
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
  } finally {
    await runtime.close();
    if (previous===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(root,{recursive:true,force:true});
  }
});
