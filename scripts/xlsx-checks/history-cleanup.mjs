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
const checkFiles = documentCheck('xlsx', 'history-cleanup');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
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
  await withDocumentWorkspace(checkFiles.output, 'Harbor audit checkout', async (root, call, restart) => {
    const path = join(root,specimen);
    const restored = join(root,name);
    copyFileSync(join(fixtures,specimen),path);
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

    await restart();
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
  });
});
