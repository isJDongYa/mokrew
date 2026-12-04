import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-schema');
const load = async (pkg,subpath) => import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',subpath)).href);
const { RunningTree } = await load('tree','startup.js');
const { readOoxmlArchive } = await load('document','opc/opc/package.js');
const { ooxmlSchemaProfile,readOoxmlSchemaDefinition } = await load('document','opc/ooxml/schemaValidation.js');
const fromTree = createRequire(join(tree,'package.json'));
const { XmlDocument, XsdValidator, ParseOption } = await import(pathToFileURL(fromTree.resolve('libxml2-wasm')).href);
const locked = 'xl/worksheets/locked.xml';
const ledger = 'xl/worksheets/ledger.xml';
const main = 'xl/workbook.xml';
const strictNs = 'http://purl.oclc.org/ooxml/spreadsheetml/main';
const transitionalNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const name = family => 'xlsx-39-' + family + '-calibration-schema.xlsx';

function assertUnpreparedFails(entries,family) {
  const target = ooxmlSchemaProfile(family).paths.get(family === 'strict' ? strictNs : transitionalNs);
  const option = ParseOption.XML_PARSE_NONET | ParseOption.XML_PARSE_NO_XXE;
  const schema = XmlDocument.fromString(readOoxmlSchemaDefinition(target),{url:target,option});
  const instance = XmlDocument.fromBuffer(entries.get(locked),{url:locked,option});
  try {
    const validator = XsdValidator.fromDoc(schema);
    try { assert.throws(()=>validator.validate(instance),/AlternateContent.*not expected/u) }
    finally { validator.dispose() }
  } finally { schema.dispose(); instance.dispose() }
}

test('XLSX-P028 P064 V006 V007 reads all three protection scopes and validates Strict / Transitional prepared XML before and after native save',async()=>{
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx39-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const runtime = new RunningTree(join(root,'state'));
  try {
    for (const family of ['strict','transitional','invalid']) copyFileSync(join(fixtures,name(family)),join(root,name(family)));
    const workspace = await runtime.dispatch('workspace.add',{path:root,name:'Workbook schema specimens'});
    const call = (action,args) => runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open = async family => (await call('document.open',{path:join(root,name(family))})).id;
    const inspect = async id => (await call('document.preview',{id,view:'workbook-package'})).content;
    const schema = async (id,part) => (await call('document.preview',{id,view:'workbook-schema-validation',part})).content;
    const workbook = async id => (await call('document.preview',{id,view:'workbench'})).content.workbook;
    const grid = async (id,sheet) => (await call('document.preview',{id,view:'grid',sheet,rowStart:1,rowCount:6,columnStart:1,columnCount:2})).content.rows.flatMap(row=>row.cells);
    mkdirSync(output,{recursive:true});
    for (const family of ['strict','transitional']) {
      const path=join(root,name(family));
      const original=readOoxmlArchive(readFileSync(path));
      assertUnpreparedFails(original,family);
      const id=await open(family);
      const parts=await schema(id);
      assert.deepEqual([parts.family,parts.checkedParts,parts.invalidParts,parts.issues],[family,3,0,[]]);
      const inspected=await inspect(id);
      const method=family==='strict'?'modern':'legacy';
      assert.deepEqual(inspected.protection,{structure:true,windows:true,revisions:false,
        workbookPassword:family==='transitional'?'legacy':undefined,
        sheets:[{name:'Calibration',sheet:true,objects:true,scenarios:false,password:method,
          ranges:[{name:'Calibration entries',ranges:['B4:C4','E6'],password:method,descriptors:family==='strict'?1:2}]}]});
      const book=await workbook(id);
      assert.equal((await grid(id,book.sheets[0].id)).find(cell=>cell.ref==='A1').value,family.toUpperCase()+' CALIBRATION');
      const form=book.sheets.find(row=>row.name==='Survey Ledger');
      assert.equal((await grid(id,form.id)).find(cell=>cell.ref==='B6').rawValue,'23');
      await call('document.mode',{id,edit:true});
      await call('document.command',{id,command:{kind:'sheet.setCell',sheet:form.id,cell:'B5',value:27}});
      await call('document.save',{id});
      const bytes=readOoxmlArchive(readFileSync(path));
      assert.deepEqual(bytes.get(locked),original.get(locked));
      assert.ok(Buffer.from(bytes.get(main)).toString().includes('lockStructure="1"'));
      await call('document.discard',{id});
      const reopened=await open(family);
      assert.equal((await grid(reopened,form.id)).find(cell=>cell.ref==='B6').rawValue,'32');
      const next=await schema(reopened);
      assert.deepEqual([next.family,next.checkedParts,next.invalidParts,next.issues],[family,3,0,[]]);
      assert.deepEqual((await inspect(reopened)).protection,inspected.protection);
      copyFileSync(path,join(output,name(family).replace('39-','39-native-reopened-')));
    }
    const invalid=await open('invalid');
    const whole=await schema(invalid);
    assert.deepEqual([whole.family,whole.checkedParts,whole.invalidParts],['strict',3,1]);
    assert.ok(whole.issues.every(item=>item.part===ledger));
    assert.ok(whole.issues[0].detail.includes("unlistedFormat"));
    const single=await schema(invalid,locked);
    assert.deepEqual([single.checkedParts,single.invalidParts],[1,0]);
    const ledgerFailure=await schema(invalid,ledger);
    assert.deepEqual([ledgerFailure.checkedParts,ledgerFailure.invalidParts],[1,1]);
    assert.ok(ledgerFailure.issues[0].xpath.endsWith('/x:sheetPr'));
  } finally {
    await runtime.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(root,{recursive:true,force:true});
  }
});
