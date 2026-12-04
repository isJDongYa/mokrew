import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixturePath = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-compatibility');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const { readOoxmlArchive } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/opc/opc/package.js')).href);
const name = 'xlsx-38-intake-compatibility.xlsx';
const negative = 'xlsx-38-negative-compatibility.zip';
const part = 'xl/worksheets/sheet1.xml';
const data = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const extension = 'urn:echoink:watershed:inspection-extension';
const unsupported = 'urn:echoink:watershed:unrecognized';
const section = 'workbook-compatibility';
const cellSource = bytes => Buffer.from(readOoxmlArchive(bytes).get(part)).toString('utf8');
const blocks = text => [...text.matchAll(/<mc:AlternateContent>.*?<\/mc:AlternateContent>/gsu)].map(match=>match[0]);
const dormant = text => [...text.matchAll(/<mc:(Choice|Fallback)\b[^>]*>[\s\S]+?<\/mc:\1>/gu)]
  .map(match=>match[0]).filter(value=>/CHOICE REQUIRING SURVEY|LATE SUPPORTED CHOICE|FALLBACK INACTIVE|UNSUPPORTED FIELD NOTES/u.test(value));
const preserved = text => text.match(/<survey:hold[\s\S]+?<\/survey:hold>/u)?.[0];

function verifyPosition(row, lexicalSource) {
  const { id,start,end,line,column } = row.source;
  assert.equal(id,'xlsx:xml:'+part+'#'+start+'-'+end);
  const lines = lexicalSource.slice(0,start).split(/\r\n|\r|\n/u);
  assert.equal(line,lines.length);
  assert.equal(column,lines.at(-1).length+1);
  assert.equal(row.value,lexicalSource.slice(start,Math.min(start+640,end)));
}

test('XLSX-P015–P025/P052/P053/P059–P063 parses authored choices and scopes, and keeps exact passive XML through native save',async()=>{
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx38-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const runtime = new RunningTree(join(root,'state'));
  const path = join(root,name);
  copyFileSync(join(fixturePath,name),path);
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path:root,name:'Survey compatibility evidence' });
    const call = (action,args) => runtime.dispatch(action,{ workspace:workspace.id,homeWorkspace:workspace.id,...args });
    const open = file => call('document.open',{ path:join(root,file) });
    const report = async (id, request) => (await call('document.preview',{ id,view:section,part,...request })).content;
    const opened = (await open(name)).id;
    const gridView = (await call('document.preview',{ id:opened,view:'workbench' })).content.workbook;
    const sheet = gridView.sheets[0].id;
    const cells = async id => (await call('document.preview',{ id,view:'grid',sheet,rowStart:1,rowCount:10,columnStart:1,columnCount:4 })).content.rows.flatMap(row=>row.cells);
    let grid = await cells(opened);
    const get = ref => grid.find(item=>item.ref===ref).value;
    assert.deepEqual([get('A1'),get('A2'),get('A3')],['CANAL CHOICE ACTIVE','FIELD NOTES FALLBACK','UNWRAPPED SURVEY RECORD']);
    const original = cellSource(readFileSync(path));
    const trace = await report(opened);
    assert.equal(trace.partLength,original.length);
    assert.equal(trace.diagnostic,undefined);
    const alternatives = trace.rows.filter(row=>row.category==='alternate');
    assert.deepEqual(alternatives.map(row=>row.selected),[1,'fallback']);
    assert.deepEqual(alternatives[0].choices.map(row=>row.supported),[false,true,true]);
    assert.deepEqual(alternatives[0].choices.map(row=>row.requires[0]),[{ prefix:'survey',namespace:extension },{ prefix:'x',namespace:data },{ prefix:'x',namespace:data }]);
    assert.deepEqual(trace.rows.filter(row=>row.category==='scope').map(row=>row.name),['mc:Ignorable','mc:ProcessContent','mc:PreserveElements','mc:PreserveAttributes']);
    assert.deepEqual(trace.rows.find(row=>row.name==='mc:ProcessContent').bindings,[{ prefix:'survey',namespace:extension }]);
    const ignored = trace.rows.find(row=>row.category==='removed');
    assert.deepEqual([ignored.name,ignored.value],['survey:discard','survey:discard="Visible only in source"']);
    const unknown = trace.rows.find(row=>row.category==='unknown');
    assert.equal(unknown.qualifiedName,'{'+unsupported+'}unlisted');
    for (const row of trace.rows) verifyPosition(row,original);
    const nodes = await report(opened,{ mode:'nodes',query:'A1' });
    assert.equal(nodes.total,4);
    assert.equal(new Set(nodes.rows.map(row=>row.source.id)).size,4);
    assert.ok(nodes.rows.every(row=>row.cell==='A1'));
    for (const row of nodes.rows) verifyPosition(row,original);
    assert.ok(nodes.rows[1].value.includes('CANAL CHOICE ACTIVE'));
    const opaque = (await report(opened,{ mode:'nodes',query:'survey:hold' })).rows[0];
    assert.ok(opaque.value.includes('Reserved source note &amp; values'));
    verifyPosition(opaque,original);

    await call('document.mode',{ id:opened,edit:true });
    await call('document.command',{ id:opened,command:{ kind:'sheet.setCell',sheet,cell:'B5',value:24 } });
    await call('document.save',{ id:opened });
    const next = cellSource(readFileSync(path));
    assert.notEqual(next,original);
    assert.deepEqual(blocks(next),blocks(original));
    assert.equal(preserved(next),preserved(original));
    assert.match(next,/survey:station='North bank &amp; tide gauge'/u);
    await call('document.discard',{id:opened});
    const after = (await open(name)).id;
    grid = await cells(after);
    assert.deepEqual([get('A1'),get('A2'),get('A3'),get('B5')],['CANAL CHOICE ACTIVE','FIELD NOTES FALLBACK','UNWRAPPED SURVEY RECORD','24']);
    assert.deepEqual((await report(after,{mode:'nodes',query:'A1'})).rows.map(row=>row.value),nodes.rows.map(row=>row.value));
    await call('document.mode', { id: after, edit: true });
    await call('document.command', { id: after, command: { kind: 'document.batch', commands: [
      { kind:'sheet.setCell',sheet,cell:'A1',value:'Active choice updated' },
      { kind:'sheet.setCell',sheet,cell:'A2',value:'Selected fallback updated' },
    ] } });
    grid = await cells(after);
    assert.deepEqual([get('A1'),get('A2')],['Active choice updated','Selected fallback updated']);
    await call('document.save', { id: after });
    const editedActiveSource = cellSource(readFileSync(path));
    assert.equal(dormant(original).length,4);
    assert.deepEqual(dormant(editedActiveSource),dormant(original));
    assert.equal((editedActiveSource.match(/r="A1"/gu) ?? []).length,4);
    assert.equal((editedActiveSource.match(/r="A2"/gu) ?? []).length,2);
    await call('document.discard', { id: after });
    const reopened = (await open(name)).id;
    grid = await cells(reopened);
    assert.deepEqual([get('A1'),get('A2'),get('A3'),get('B5')],['Active choice updated','Selected fallback updated','UNWRAPPED SURVEY RECORD','24']);
    const bundle = unzipSync(readFileSync(join(fixturePath,negative)));
    for (const [filename,value] of Object.entries(bundle)) writeFileSync(join(root,filename),value);
    await assert.rejects(()=>open('must-understand.xlsx'),/MCE MustUnderstand namespace is unavailable/u);
    const bad = (await open('invalid-alternate-order.xlsx')).id;
    assert.match((await report(bad)).diagnostic,/Choice elements followed by at most one Fallback/u);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-38-compatibility-native-reopened.xlsx'));
  } finally {
    await runtime.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    rmSync(root,{recursive:true,force:true});
  }
});
