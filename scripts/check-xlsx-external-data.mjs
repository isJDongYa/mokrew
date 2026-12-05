import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-external-data');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const filename = 'xlsx-70-harbor-external-data-cache.xlsx';
const workbookReference = 'file:///fixture/absent/North%20Station%20Readings.xlsx';
const oleReference = 'file:///fixture/absent/Calibration%20Gate.ole';

test('XLSX-P224–P233 native connection, query and cached external data, edits and disk reopen',async () => {
  assert.equal(existsSync(fileURLToPath(workbookReference)),false);
  assert.equal(existsSync(fileURLToPath(oleReference)),false);
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx70-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const runtime = new RunningTree(join(root,'state'));
  const path = join(root,filename);
  copyFileSync(join(fixtures,filename),path);
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path:root,name:'Offline harbor records' });
    const call = (action,args) => runtime.dispatch(action,{ workspace:workspace.id,homeWorkspace:workspace.id,...args });
    const open = async () => (await call('document.open',{ path })).id;
    const preview = async (id,view,options={}) => (await call('document.preview',{ id,view,...options })).content;
    const sources = (id,query) => preview(id,'workbook-package',{ section:'data-sources',query });
    const original = unzipSync(readFileSync(path));

    async function verifyDataSources(id) {
      const dataKinds = new Set(['query','connection','external-book','external-cell','dde','dde-value','ole-link','volatile']);
      const { rows } = await sources(id);
      const selected = rows.filter(row=>dataKinds.has(row.kind));
      assert.equal(selected.length,16);
      const groups = kind => selected.filter(row=>row.kind===kind);
      const [query] = groups('query');
      assert.deepEqual([query.part,query.title,query.sheet,query.reference,query.connection,query.detail],
        ['xl/cached-query.xml','SurveyImport','Intake Ledger','A4:B8','19',['Station · 1','North gate · 2']]);
      assert.deepEqual(query.refresh,{ onLoad:true,background:false,disabled:true });
      const [connection] = groups('connection');
      assert.deepEqual([connection.part,connection.connection,connection.title,connection.dataType,connection.credentials,connection.signOn],
        ['xl/station-connections.xml','19','Archived tide survey','5','stored','registry:ssoref:harbor-19']);
      assert.deepEqual(connection.refresh,{ onLoad:true,background:true,disabled:false });
      const [book] = groups('external-book');
      assert.deepEqual([book.title,book.target,book.detail],['North Station Readings.xlsx',workbookReference,
        ['North Station','Harbor History',"ObservedDepth · 'North Station'!$A$5 · North Station"]]);
      assert.deepEqual(groups('external-cell').map(row=>[row.sheet,row.reference,row.dataType,row.value]),[
        ['North Station','A5','n','27.625'],['North Station','B5','str','Galvanic gate'],
        ['North Station','C5','b','1'],['North Station','D5','e','#N/A'],['Harbor History','A2','str','2026 Historical archive'],
      ]);
      const [dde] = groups('dde');
      assert.deepEqual([dde.title,dde.rows,dde.columns,dde.detail],['ArchivedRange',2,2,['ArchivedSurveyProvider','NorthGauge']]);
      assert.deepEqual(groups('dde-value').map(row=>[row.reference,row.dataType,row.value]),
        [['1,1','n','21.25'],['1,2','b','1'],['2,1','str','Signed at north gate'],['2,2','nil','']]);
      const [ole] = groups('ole-link');
      assert.deepEqual([ole.title,ole.target,ole.detail],['ArchiveLedger.Preview',oleReference,['Calibration gate preview']]);
      assert.deepEqual(groups('volatile').map(row=>[row.title,row.dataType,row.reference,row.value,row.detail]),[
        ['EchoInk.SampleSoundings','realTimeData','1:B5','14',['North gate']],
        ['EchoInk.SampleSoundings','realTimeData','1:A11','North gauge checked at 06:20',['Witness date and time']],
      ]);
      assert.equal((await sources(id,'North gauge checked at 06:20')).total,1);
      return selected;
    }
    const id = await open();
    const sheet = (await preview(id,'workbench')).workbook.sheets[0].id;
    const grid = async id => new Map((await preview(id,'grid',{ sheet,rowStart:1,rowCount:10,columnStart:1,columnCount:4 })).rows
      .flatMap(row=>row.cells).map(cell=>[cell.ref,cell.value]));
    const report = await verifyDataSources(id);
    let values = await grid(id);
    assert.deepEqual([values.get('A1'),Number(values.get('B5')),Number(values.get('D9'))],
      ['HARBOR EXTERNAL DATA CACHE',14,94]);

    await call('document.mode',{ id,edit:true });
    await call('document.command',{ id,command:{ kind:'sheet.setCell',sheet,cell:'B5',value:24 } });
    await call('document.save',{ id });
    const saved = unzipSync(readFileSync(path));
    const kept = Object.keys(original).filter(part=>part.includes('/externalLinks/') ||
      ['xl/station-connections.xml','xl/cached-query.xml','xl/volatile-readings.xml','xl/tables/soundings.xml'].includes(part));
    for (const part of kept) assert.deepEqual(saved[part],original[part],part);
    await call('document.discard',{ id });
    const after = await open();
    values = await grid(after);
    assert.deepEqual([Number(values.get('B5')),Number(values.get('D9'))],[24,104]);
    assert.deepEqual(await verifyDataSources(after),report);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-70-native-external-data-reopened.xlsx'));
  } finally {
    await runtime.close();
    if (previous===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(root,{recursive:true,force:true});
  }
});
