import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/xlsx-package-security');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const { readOoxmlArchive, writeOoxmlArchive } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/opc/opc/package.js')).href);
const { inspectOfficeCompoundContainer } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/opc/ooxml/encryption.js')).href);
const signed = 'xlsx-37-signed-intake-custody.xlsx';
const standard = 'xlsx-37-standard-intake-vault.xlsx';
const agile = 'xlsx-37-agile-intake-vault.xlsx';
const plain = 'xlsx-36-canal-intake-ledger.xlsx';
const password = 'Canal-Intake-37-Only';
const signaturePart = '_xmlsignatures/sig1.xml';
const certificatePart = '_xmlsignatures/survey-key.cer';
const origin = '_xmlsignatures/origin.sigs';
const mainRelationships = 'xl/_rels/workbook.xml.rels';
const sheetPart = 'xl/worksheets/sheet1.xml';

async function fixtureSession(run) {
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx37-')));
  const prior = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const runtime = new RunningTree(join(root,'state'));
  try {
    for (const file of [signed,standard,agile,plain]) copyFileSync(join(fixtures,file),join(root,file));
    const workspace = await runtime.dispatch('workspace.add',{ path:root,name:'Survey package security acceptance' });
    const call = (action,args) => runtime.dispatch(action,{ workspace:workspace.id,homeWorkspace:workspace.id,...args });
    const open = (name,secret) => call('document.open',{ path:join(root,name),...(secret ? { password:secret } : {}) });
    const model = async id => (await call('document.preview',{ id,view:'workbench' })).content.workbook;
    const inspect = async (id,section) => (await call('document.preview',{ id,view:'workbook-package',section })).content;
    const cell = async (id,ref) => {
      const sheet = (await model(id)).sheets[0].id;
      const result = (await call('document.preview',{ id,view:'grid',sheet,rowStart:1,rowCount:11,columnStart:1,columnCount:4 })).content;
      return result.rows.flatMap(row => row.cells).find(value => value.ref === ref);
    };
    const setCell = async (id,ref,value) => call('document.command',{ id,command:{ kind:'sheet.setCell',sheet:(await model(id)).sheets[0].id,cell:ref,value } });
    mkdirSync(artifacts,{ recursive:true });
    await run({ root,call,open,inspect,cell,setCell });
  } finally {
    await runtime.close();
    if (prior === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = prior;
    rmSync(root,{ recursive:true,force:true });
  }
}

test('XLSX-P027 XLSX-E293 XLSX-V023 unlocks Standard and Agile, retries passwords, and reopens encrypted native edits', async()=>fixtureSession(async ctx=>{
  const { root,call,open,cell,setCell } = ctx;
  for (const [file, type] of [[standard,'standard'],[agile,'agile']]) {
    const path = join(root,file);
    assert.equal(inspectOfficeCompoundContainer(readFileSync(path)).method,type);
    await assert.rejects(()=>open(file),{ code:'office-password-required' });
    await assert.rejects(()=>open(file,'incorrect-survey-password'),{ code:'office-password-required' });
    const { id } = await open(file,password);
    assert.equal((await cell(id,'A1')).value,'CANAL INTAKE INSPECTION');
    assert.equal((await cell(id,'B5')).rawValue,'14');
    await call('document.mode',{ id,edit:true });
    await setCell(id,'B5',39);
    await call('document.save',{ id });
    assert.equal(inspectOfficeCompoundContainer(readFileSync(path)).method,'agile');
    await call('document.discard',{ id });
    await assert.rejects(()=>open(file,'incorrect-survey-password'),{ code:'office-password-required' });
    const reopened = (await open(file,password)).id;
    assert.equal((await cell(reopened,'B5')).rawValue,'39');
    assert.equal((await cell(reopened,'D9')).rawValue,'119');
    copyFileSync(path,join(artifacts,file.replace('37-','37-reopened-')));
    await call('document.discard',{ id:reopened });
  }
  const before = readFileSync(join(root,plain));
  const original = await open(plain);
  const name = 'xlsx-37-copy-protected-by-ui-operation.xlsx';
  const path = join(root,name);
  const copyPassword = 'New-Survey-Archive-37';
  await call('document.mode',{ id:original.id,edit:true });
  await setCell(original.id,'B5',41);
  const current = await call('document.status',{ id:original.id });
  const protectedCopy = await call('document.save',{ id:original.id,path,password:copyPassword,revision:current.revision });
  assert.equal(protectedCopy.path,path);
  assert.deepEqual(readFileSync(join(root,plain)),before);
  assert.equal(inspectOfficeCompoundContainer(readFileSync(path)).method,'agile');
  await assert.rejects(()=>call('document.save',{ id:original.id,path,password:copyPassword,revision:current.revision }),/目标文件已存在/u);
  await assert.rejects(()=>open(name,'incorrect-survey-password'),{ code:'office-password-required' });
  assert.equal((await cell((await open(name,copyPassword)).id,'B5')).rawValue,'41');
  copyFileSync(path,join(artifacts,name));
}));

test('XLSX-P026 XLSX-P045–P051 XLSX-P058 verifies package signatures and preserves the signed revision', async()=>fixtureSession(async ctx=>{
  const { root,call,open,inspect,cell,setCell } = ctx;
  const signedPath = join(root,signed);
  const signedBytes = readFileSync(signedPath);
  const { id } = await open(signed);
  const snapshot = async doc => (await inspect(doc,'signatures')).rows[0];
  const valid = await snapshot(id);
  assert.equal((await inspect(id)).signatures,1);
  assert.deepEqual([valid.origin,valid.part,valid.signingTime,valid.timeFormat,valid.status],
    [origin,signaturePart,'2026-02-03T17:42:19-08:00','YYYY-MM-DDThh:mm:ssTZD','integrity-valid']);
  assert.deepEqual(valid.coverage.map(ref=>[ref.part,ref.status]),[[sheetPart,'match'],[mainRelationships,'match']]);
  assert.deepEqual(valid.coverage[1].selectedIds,['R0030759c45384faa']);
  assert.deepEqual(valid.coverage[1].selectedTypes,['http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles']);
  assert.match(valid.coverage[1].transforms[0],/RelationshipTransform/u);
  assert.deepEqual(valid.certificates.map(cert=>[cert.part,cert.validation]),[[certificatePart,'untrusted'],[signaturePart,'unavailable']]);
  assert.equal(valid.certificates[1].encoded,'bm90LWEtdmFsaWQtY2VydGlmaWNhdGU=');
  assert.match(valid.certificates[0].subject,/Canal Survey Fixture Signing Key/u);
  await call('document.mode',{ id,edit:true });
  await assert.rejects(()=>setCell(id,'B5',19),/digitally signed.*read-only/u);
  const same = join(root,'xlsx-37-signed-untouched-copy.xlsx');
  await call('document.save',{ id,path:same });
  assert.deepEqual(readFileSync(same),signedBytes);
  const { id: copy } = await open('xlsx-37-signed-untouched-copy.xlsx');
  assert.equal((await snapshot(copy)).status,'integrity-valid');
  assert.equal((await cell(copy,'B5')).rawValue,'14');
  const originalParts = readOoxmlArchive(signedBytes);
  for (const [name,part,old,next,index] of [
    ['cell',sheetPart,'Tide gauge','Sensor 41',0],
    ['relationship',mainRelationships,'Target="/xl/styles.xml"','Target="styles.xml"',1],
  ]) {
    const modified = new Map(originalParts);
    const text = Buffer.from(modified.get(part)).toString('utf8');
    assert.ok(text.includes(old));
    modified.set(part,Buffer.from(text.replace(old,next)));
    const sample = 'xlsx-37-tampered-' + name + '.xlsx';
    writeFileSync(join(root,sample),writeOoxmlArchive(modified));
    const altered = await snapshot((await open(sample)).id);
    assert.equal(altered.status,'invalid');
    assert.equal(altered.coverage[index].status,'mismatch');
    assert.equal(altered.coverage[1-index].status,'match');
  }
  // An explicit removal creates an unsigned edit while the independently saved signed revision stays valid.
  await call('document.mode',{ id:copy,edit:true });
  await call('document.command',{ id:copy,command:{ kind:'document.removeDigitalSignatures' } });
  await setCell(copy,'B5',33);
  await call('document.save',{ id:copy });
  const unsigned = readOoxmlArchive(readFileSync(same));
  assert.equal(unsigned.has(signaturePart),false);
  assert.deepEqual(unsigned.get(mainRelationships),originalParts.get(mainRelationships));
  assert.deepEqual(readFileSync(signedPath),signedBytes);
  await call('document.discard',{ id:copy });
  const saved = (await open('xlsx-37-signed-untouched-copy.xlsx')).id;
  assert.equal((await cell(saved,'B5')).rawValue,'33');
  assert.equal((await inspect(saved)).signatures,0);
  copyFileSync(same,join(artifacts,'xlsx-37-native-unsigned-and-reopened.xlsx'));
  copyFileSync(signedPath,join(artifacts,'xlsx-37-native-original-signed-version.xlsx'));
}));
