import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-analysis-source');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const filename = 'xlsx-73-harbor-analysis-and-model.xlsx';
const mashup = 'customXml/harbor-mashup.xml';
const model = 'xl/model/field-student-model.data';
const mapPart = 'xl/sounding-maps.xml';

test('XLSX-P234–P242 native subtotal, consolidation, scenario, query/model cache and XML bindings through disk reopen',async () => {
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx73-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const runtime = new RunningTree(join(root,'state'));
  const path = join(root,filename);
  copyFileSync(join(fixtures,filename),path);
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path:root,name:'Harbor analysis workbook' });
    const call = (action,args) => runtime.dispatch(action,{ workspace:workspace.id,homeWorkspace:workspace.id,...args });
    const open = async () => (await call('document.open',{ path })).id;
    const preview = async (id,view,options={}) => (await call('document.preview',{ id,view,...options })).content;
    const sources = (id,query) => preview(id,'workbook-package',{ section:'data-sources',query });
    const source = unzipSync(readFileSync(path));

    async function verifyAnalysis(id) {
      const report = await sources(id);
      const select = kind => report.rows.filter(row=>row.kind===kind);
      const [subtotal] = select('subtotal');
      assert.deepEqual([subtotal.title,subtotal.sheet,subtotal.reference,subtotal.dataType,subtotal.detail],
        ['SUBTOTAL','Intake Ledger','E9','9',['B5:B7']]);
      const [consolidation] = select('consolidation');
      assert.deepEqual([consolidation.title,consolidation.sheet,consolidation.detail],
        ['sum','Intake Ledger',['North measurements · Intake Ledger · B5:B7','Witness coverage · Field Notes · A4:A5']]);
      const [scenario] = select('scenario');
      assert.deepEqual([scenario.title,scenario.reference,scenario.detail],['High water','B5 B6 D9',['B5 · 21','B6 · 13']]);
      const [query] = select('query');
      assert.deepEqual([query.title,query.dataType,query.sheet,query.reference],
        ['SoundingStations','Power Query','Intake Ledger','A4:B8']);
      const [definition] = select('power-query');
      assert.deepEqual([definition.part,definition.reference,definition.bytes],[mashup,'0a65d780-d75a-4b80-8520-39de79e67df6',source[mashup].length]);
      const [opaque] = select('data-model');
      assert.deepEqual([opaque.part,opaque.dataType,opaque.bytes],[model,'application/vnd.openxmlformats-officedocument.model+data',source[model].length]);
      const [mapping] = select('xml-map');
      assert.deepEqual([mapping.part,mapping.title,mapping.connection,mapping.reference,mapping.detail],
        [mapPart,'Sounding map','1','station',['schemaSounding',"xmlns:h='urn:harbor:sounding'"]]);
      const [schema] = select('xml-schema');
      assert.deepEqual([schema.title,schema.value],['schemaSounding','urn:harbor:sounding']);
      assert.equal(schema.xml,Buffer.from(source[mapPart]).toString().match(/<xs:schema\b[\s\S]+?<\/xs:schema>/u)[0]);
      assert.deepEqual(select('xml-binding').map(row=>[row.part,row.title,row.sheet,row.reference,row.value,row.connection,row.dataType]),
        [['xl/worksheet-soundings.xml','calibratedDepth','Intake Ledger','B5','/h:station/h:depth','1','decimal'],
          ['xl/tables/mapped-notes.xml','ID','Field Notes','A3:C5','/h:station/h:code','1','string']]);
      assert.equal((await sources(id,'/h:station/h:code')).total,1);
      return report.rows;
    }

    const id = await open();
    const sheet = (await preview(id,'workbench')).workbook.sheets[0].id;
    const grid = async id => new Map((await preview(id,'grid',{ sheet,rowStart:1,rowCount:10,columnStart:1,columnCount:5 })).rows
      .flatMap(row=>row.cells).map(cell=>[cell.ref,cell.value]));
    const original = await verifyAnalysis(id);
    let cells = await grid(id);
    assert.deepEqual([cells.get('A1'),Number(cells.get('B5')),Number(cells.get('E9'))],['HARBOR ANALYSIS AND MODEL',14,34]);

    await call('document.mode',{ id,edit:true });
    await call('document.command',{ id,command:{ kind:'sheet.setCell',sheet,cell:'B5',value:24 } });
    await call('document.save',{ id });
    const saved = unzipSync(readFileSync(path));
    for (const part of [mashup,model,mapPart,'xl/cached-query.xml','xl/station-connections.xml','xl/worksheet-soundings.xml','xl/tables/mapped-notes.xml'])
      assert.deepEqual(saved[part],source[part],part);
    await call('document.discard',{ id });
    const after = await open();
    assert.deepEqual(await verifyAnalysis(after),original);
    cells = await grid(after);
    assert.deepEqual([Number(cells.get('B5')),Number(cells.get('E9'))],[24,44]);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-73-native-analysis-source-reopened.xlsx'));
  } finally {
    await runtime.close();
    if (previous===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(root,{recursive:true,force:true});
  }
});
