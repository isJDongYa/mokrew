import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-xml-maps');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const { createXlsxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const { parseOoxmlXml,findOoxmlElements,getOoxmlAttribute } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/document/dist/opc/ooxml/xmlAst.js')).href);
const filename = 'xlsx-81-harbor-xml-maps.xlsx';
const payload = 'xlsx-81-harbor-xml-import.xml';
const authoredParts = ['xl/sounding-maps.xml','xl/worksheet-soundings.xml','xl/tables/mapped-notes.xml'];
const initialXml = readFileSync(join(fixtures,payload),'utf8');
const encode = text => Buffer.from(text,'utf8').toString('base64');
const nativeInput = (xml=initialXml,mapId='1') => ({view:'xmlMap',action:'import',mapId,base64:encode(xml)});
const nativeOutput = {view:'xmlMap',action:'export',mapId:'1'};
const updates = [['B5',27.625],['A4','0007'],['A5','0012'],['B4','North & East Gates'],['B5','南堤 <待复核>'],['C4',true],['C5',false]];
const getRecords = xml => findOoxmlElements(parseOoxmlXml(xml),'urn:harbor:sounding','observation');

test('XLSX E223–E225 source selection, schema-checked mapped input, native grid save/reopen, and output XML',async () => {
  const input = readFileSync(join(fixtures,filename));
  const original = unzipSync(input);
  const native = createXlsxDocumentSession(filename,input);
  try {
    const source = await native.readWorkbookView({view:'xmlMap'});
    const fields = map => map.bindings.map(binding=>[binding.name,binding.sheet,binding.first,binding.last,binding.type,binding.part]);
    assert.deepEqual(source.maps.map(map=>[map.id,map.name,map.schemaId,map.available]),[
      ['1','Harbor soundings','HarborSoundingSchema',true],['2','Archived register','ArchiveRecordSchema',true],
    ]);
    assert.deepEqual(fields(source.maps[0]),[
      ['Calibrated depth','Intake Ledger','B5','B5','decimal',authoredParts[1]],
      ['ID','Field Notes','A4','A5','string',authoredParts[2]],
      ['Observation','Field Notes','B4','B5','string',authoredParts[2]],
      ['Status','Field Notes','C4','C5','boolean',authoredParts[2]],
    ]);
    assert.deepEqual(fields(source.maps[1]),[['Archive label','Intake Ledger','A11','A11','string',authoredParts[1]]]);
    await assert.rejects(()=>native.readWorkbookView(nativeInput(initialXml,'2')),/root/u);
    await assert.rejects(()=>native.readWorkbookView(nativeInput(initialXml.replace('<b:soundings','<!DOCTYPE unsafe SYSTEM "file:///fixture/absent/sample-definition.dtd"><b:soundings'))),/document type/u);
    await assert.rejects(()=>native.readWorkbookView(nativeInput(initialXml.replace('id="0007"',''))),/attribute|schema/ui);
    await assert.rejects(()=>native.readWorkbookView(nativeInput(initialXml.replace('</b:soundings>','<b:observation id="0122"><b:message form="field">Tidal archive</b:message><b:verified>true</b:verified></b:observation></b:soundings>'))),/fit the authored table range/u);
    const planned = await native.readWorkbookView(nativeInput());
    assert.equal(planned.matched,7);
    assert.deepEqual(planned.commands.map(item=>[item.cell,item.value]),updates);
    assert.ok(native.apply({kind:'document.batch',commands:planned.commands}).changed);
    const repaint = await native.readWorkbookView({view:'grid',sheet:'workbook:sheet:2',rowStart:4,rowCount:2,columnStart:3,columnCount:1});
    assert.deepEqual(repaint.rows.map(row=>row.cells[0].value),['TRUE','FALSE']);
    assert.equal(native.state().legacyFallbackCount,0);
    assert.ok(native.undo());
    assert.ok(native.redo());
  } finally { native.close() }

  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx81-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const runtime = new RunningTree(join(root,'state'));
  const path = join(root,filename);
  copyFileSync(join(fixtures,filename),path);
  try {
    const workspace = await runtime.dispatch('workspace.add',{path:root,name:'Harbor XML mappings'});
    const dispatch = (action,args) => runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open = async () => (await dispatch('document.open',{path})).id;
    const preview = async (id,request) => (await dispatch('document.preview',{id,...request})).content;
    const id = await open();
    const {commands} = await preview(id,nativeInput());
    await dispatch('document.mode',{id,edit:true});
    await dispatch('document.command',{id,command:{kind:'document.batch',commands}});
    await dispatch('document.save',{id});
    const after = unzipSync(readFileSync(path));
    for (const part of authoredParts) assert.deepEqual(after[part],original[part],part);
    await dispatch('document.discard',{id});
    const reopened = await open();
    const table = await preview(reopened,{view:'grid',sheet:'workbook:sheet:2',rowStart:4,rowCount:2,columnStart:1,columnCount:3});
    assert.deepEqual(table.rows.map(row=>row.cells.map(cell=>cell.value)),[['0007','North & East Gates','TRUE'],['0012','南堤 <待复核>','FALSE']]);
    const outputXml = await preview(reopened,nativeOutput);
    assert.equal(outputXml.name,'Harbor soundings.xml');
    assert.match(outputXml.xml,/<h:depth>27\.625<\/h:depth>/u);
    assert.match(outputXml.xml,/<h:message form="field">North &amp; East Gates<\/h:message>/u);
    const exported = getRecords(outputXml.xml);
    assert.deepEqual(exported.map(node=>getOoxmlAttribute(node,'','id')),['0007','0012']);
    assert.deepEqual((await preview(reopened,nativeInput(outputXml.xml))).commands.map(item=>[item.cell,item.value]),updates);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-81-native-xml-maps-reopened.xlsx'));
    writeFileSync(join(output,'xlsx-81-native-exported.xml'),outputXml.xml);
  } finally {
    await runtime.close();
    if (previous===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(root,{recursive:true,force:true});
  }
});
