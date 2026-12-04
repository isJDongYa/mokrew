import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-history-cleanup');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const specimen = 'xlsx-64-harbor-audit-checkpoint.xlsx';
const name = 'xlsx-64-harbor-audit-checkpoint-restored.xlsx';
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const expected = [
  ['customXml/previous-survey.xml','unlinked',0],
  ['customXml/_rels/previous-survey.xml.rels','relationship-part',0],
  ['xl/media/stale-gauge.png','unreachable',1],
].sort(([a],[b])=>a.localeCompare(b));
const reachables = ['customXml/current-survey.xml','customXml/_rels/current-survey.xml.rels'];

test('XLSX-E295/E296 passive package cleanup candidates and native predecessor recovery as a separate workbook',async () => {
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx64-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const state = join(root,'state');
  let runtime = new RunningTree(state);
  const path = join(root,specimen);
  const restored = join(root,name);
  copyFileSync(join(fixtures,specimen),path);
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path:root,name:'Harbor audit checkout' });
    const call = (action,args) => runtime.dispatch(action,{ workspace:workspace.id,homeWorkspace:workspace.id,...args });
    const open = async source => (await call('document.open',{ path:source })).id;
    const preview = async (id,view,options={}) => (await call('document.preview',{ id,view,...options })).content;
    const versions = id => preview(id,'xlsx-source-version');
    const candidates = id => preview(id,'workbook-package',{ section:'unreferenced' });
    const original = readFileSync(path);
    const baseline = unzipSync(original);
    const id = await open(path);
    const { sheets } = (await preview(id,'workbench')).workbook;
    const sheet = sheets[0].id;
    const grid = async id => new Map((await preview(id,'grid',{ sheet,rowStart:1,rowCount:10,columnStart:1,columnCount:4 })).rows
      .flatMap(row=>row.cells).map(cell=>[cell.ref,cell.value]));
    async function verifyCandidates(id) {
      const report = await candidates(id);
      assert.deepEqual(report.rows.map(row=>[row.path,row.reason,row.incoming]).sort(([a],[b])=>a.localeCompare(b)),expected);
      for (const row of report.rows) assert.equal(row.bytes,baseline[row.path].length);
      assert.equal((await preview(id,'workbook-package',{ section:'unreferenced',query:'stale-gauge' })).total,1);
    }
    assert.equal((await versions(id)).backup,undefined);
    await verifyCandidates(id);
    assert.deepEqual(readFileSync(path),original);
    assert.equal((await call('document.status',{id})).dirty,false);
    let cells = await grid(id);
    assert.deepEqual([cells.get('A1'),cells.get('B5'),cells.get('D9')],['HARBOR AUDIT CHECKPOINT','14','94']);

    await call('document.mode',{ id,edit:true });
    await call('document.command',{ id,command:{ kind:'sheet.setCell',sheet,cell:'B5',value:24 } });
    await call('document.save',{ id });
    const current = readFileSync(path);
    assert.notDeepEqual(current,original);
    const entries = unzipSync(current);
    for (const part of [...reachables,...expected.map(([part])=>part)]) assert.deepEqual(entries[part],baseline[part],part);
    await verifyCandidates(id);
    await call('document.save',{ id });
    assert.deepEqual(readFileSync(path),current);

    await runtime.close();
    runtime = new RunningTree(state);
    const reopened = await open(path);
    const report = await versions(reopened);
    assert.equal(report.backup.version,hash(original));
    assert.equal(report.backup.size,original.length);
    assert.equal(report.disk.file.version,hash(current));
    cells = await grid(reopened);
    assert.deepEqual([Number(cells.get('B5')),Number(cells.get('D9'))],[24,104]);

    const request = { id:reopened,copy:'xlsx-backup',path:restored,version:report.backup.version,revision:report.revision };
    await assert.rejects(()=>call('document.save',{ ...request,version:'different' }),/备份已变更/u);
    await assert.rejects(()=>call('document.save',{ ...request,revision:report.revision+1 }),/当前文档已变更/u);
    await assert.rejects(()=>call('document.save',{ ...request,path }),/独立的工作簿副本路径/u);
    assert.equal(existsSync(restored),false);
    await call('document.save',request);
    assert.deepEqual(readFileSync(restored),original);
    await assert.rejects(()=>call('document.save',request),/EEXIST|已存在/u);
    const child = await open(restored);
    cells = await grid(child);
    assert.deepEqual([Number(cells.get('B5')),Number(cells.get('D9'))],[14,94]);
    await verifyCandidates(child);
    assert.deepEqual(readFileSync(path),current);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-64-current-native.xlsx'));
    copyFileSync(restored,join(output,'xlsx-64-restored-native.xlsx'));
  } finally {
    await runtime.close();
    if (previous===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(root,{recursive:true,force:true});
  }
});
