import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixturePath = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-source-attributes');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const filename = 'xlsx-54-estuary-calibration-register.xlsx';
const workbook = 'xl/workbook.xml';
const ledger = 'xl/worksheets/sheet1.xml';
const notes = 'customXml/estuary-notes.data';
const relationshipPart = 'xl/worksheets/_rels/sheet1.xml.rels';
const relationshipBase = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const namespace = 'urn:echoink:estuary:calibration-record';
const externalLink = 'https://notebook.example/estuary%20calibration';
const decode = (archive,part) => new TextDecoder(part===notes?'utf-16le':'utf-8',{fatal:true}).decode(archive[part]);
const decodeExpectedValue = archive => decode(archive,notes).match(/survey:note='([^']+)'/u)[1];

function verifyPosition(row, source) {
  const before = source.slice(0,row.source.start).split(/\r\n|\n|\r/u);
  assert.equal(row.source.line,before.length);
  assert.equal(row.source.column,before.at(-1).length+1);
  const authored = source.slice(row.source.start,row.source.end);
  assert.ok(authored.startsWith(row.name+'='));
  const firstQuote = authored.indexOf(row.attribute.quote);
  assert.equal(authored.at(-1),row.attribute.quote);
  assert.equal(authored.length-firstQuote-2,row.attribute.length);
  assert.ok(authored.slice(firstQuote+1).startsWith(row.value));
}

test('XLSX-V002/V004 authentic relationship and authored XML attributes before and after native AST save and reopen',async () => {
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx54-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const runtime = new RunningTree(join(root,'state'));
  const path = join(root,filename);
  copyFileSync(join(fixturePath,filename),path);
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path: root,name: 'Estuary Calibration' });
    const call = (action,args) => runtime.dispatch(action,{ workspace: workspace.id,homeWorkspace: workspace.id,...args });
    const open = async () => (await call('document.open',{ path })).id;
    const preview = async (id,view,options) => (await call('document.preview',{ id,view,...options })).content;
    const attributes = (id,part,request={}) => preview(id,'workbook-compatibility',{ part,mode:'attributes',...request });
    const original = unzipSync(readFileSync(path));

    async function verifyNote(id,archive) {
      const result = await attributes(id,notes,{ query:'@survey:note /survey:audit[2] &amp;' });
      assert.equal(result.total,1);
      assert.equal(result.part,notes);
      const [row] = result.rows;
      assert.deepEqual(row.attribute,{ owner:'{'+namespace+'}audit',path:'/x:worksheet[1]/x:extLst[1]/x:ext[1]/survey:audit[2]',
        occurrence:2,quote:"'",length:decodeExpectedValue(archive).length });
      assert.equal(row.qualifiedName,'{'+namespace+'}note');
      assert.equal(row.category,'attribute');
      assert.equal(row.value,'f'.repeat(640));
      const source = decode(archive,notes);
      verifyPosition(row,source);
      let value = '';
      for (let position = 0; position < row.attribute.length;) {
        const { valueChunk } = await attributes(id,notes,{ revision:result.revision,attributePosition:row.source.start,offset:position });
        assert.equal(valueChunk.offset,position);
        assert.equal(valueChunk.length,row.attribute.length);
        assert.ok(valueChunk.value.length>0);
        assert.ok(!/[\uD800-\uDBFF]$/u.test(valueChunk.value));
        value += valueChunk.value;
        position += valueChunk.value.length;
      }
      assert.equal(value,decodeExpectedValue(archive));
      return { row, revision:result.revision };
    }

    async function verifyRelationship(id,archive) {
      const { rows } = await preview(id,'workbook-package',{ section:'relationships',query:'rSurveyNotebook' });
      assert.equal(rows.length,1);
      assert.deepEqual(rows[0],{ source:ledger,part:relationshipPart,id:'rSurveyNotebook',
        type:relationshipBase+'hyperlink',mode:'External',target:externalLink,resolved:externalLink });
      const relationship = (await attributes(id,relationshipPart,{ query:'@Type hyperlink' })).rows[0];
      assert.equal(relationship.attribute.owner,'{http://schemas.openxmlformats.org/package/2006/relationships}Relationship');
      assert.equal(relationship.value,relationshipBase+'hyperlink');
      verifyPosition(relationship,decode(archive,relationshipPart));
    }

    const id = await open();
    const workbookView = (await preview(id,'workbench',{})).workbook;
    const sheet = workbookView.sheets[0].id;
    const grid = async viewId => (await preview(viewId,'grid',{ sheet,rowStart:1,rowCount:10,columnStart:1,columnCount:4 })).rows
      .flatMap(row=>row.cells).reduce((items,cell)=>items.set(cell.ref,cell.value),new Map());
    let projected = await grid(id);
    assert.deepEqual([projected.get('A1'),projected.get('B5')],['ESTUARY CALIBRATION','14']);
    const declarations = await attributes(id,ledger);
    const page = await attributes(id,ledger,{ offset:32 });
    assert.equal(declarations.pageSize,32);
    assert.ok(declarations.total>32);
    assert.equal(page.total,declarations.total);
    assert.ok(!page.rows.some(row=>declarations.rows.some(previous=>previous.source.id===row.source.id)));
    const rowHeight = await attributes(id,ledger,{ query:'@defaultRowHeight' });
    assert.equal(rowHeight.rows[0].attribute.quote,"'");
    assert.equal(rowHeight.rows[0].value,'15');
    verifyPosition(rowHeight.rows[0],decode(original,ledger));
    const [sheetId] = (await attributes(id,workbook,{ query:'@r:id /x:sheet[2]' })).rows;
    assert.equal(sheetId.qualifiedName,'{'+relationshipBase.replace(/\/$/u,'')+'}id');
    assert.equal(sheetId.attribute.occurrence,2);
    verifyPosition(sheetId,decode(original,workbook));
    const originalNote = await verifyNote(id,original);
    await verifyRelationship(id,original);

    await call('document.mode',{ id,edit:true });
    await call('document.command',{ id,command:{ kind:'sheet.setCell',sheet,cell:'B5',value:24 } });
    await call('document.save',{ id });
    await call('document.discard',{ id });
    const after = await open();
    const saved = unzipSync(readFileSync(path));
    assert.deepEqual(saved[notes],original[notes]);
    assert.deepEqual(saved[relationshipPart],original[relationshipPart]);
    projected = await grid(after);
    assert.deepEqual([projected.get('A1'),projected.get('B5')],['ESTUARY CALIBRATION','24']);
    const updatedHeight = await attributes(after,ledger,{ query:'@defaultRowHeight' });
    assert.equal(updatedHeight.rows[0].value,'15');
    assert.notEqual(rowHeight.revision,updatedHeight.revision);
    verifyPosition(updatedHeight.rows[0],decode(saved,ledger));
    await assert.rejects(()=>attributes(after,ledger,{ revision:rowHeight.revision,attributePosition:rowHeight.rows[0].source.start }),/source part changed/u);
    await verifyRelationship(after,saved);
    assert.deepEqual(await verifyNote(after,saved),originalNote);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-54-native-source-attributes-reopened.xlsx'));
  } finally {
    await runtime.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    rmSync(root,{recursive:true,force:true});
  }
});
