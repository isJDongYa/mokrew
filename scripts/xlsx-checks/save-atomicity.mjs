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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('xlsx', 'save-atomicity');
import { xlsxPart } from '../xlsx-session.mjs';
import { fixtureFiles, fixtureTools } from '../document-service-fixture.mjs';
import assert from 'node:assert/strict';
import * as fs from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';

const test1 = checkFiles.root;
const output = checkFiles.output;
const [{ Documents, documentOperations }, { NativeFormat }, { Store, atomicWrite, atomicWriteNew }, { createXlsxDocumentSession }] = await Promise.all([
  installed('growth.documents/dist/documents.js'),
  installed('document/dist/native.js'),
  installed('storage/dist/index.js'),
  xlsxPart('session.js'),
]);
const fixture = join(test1, '__echoink_document_fixtures__/xlsx/xlsx-66-native-ledger-writeback.xlsx');

// A stalled save used to wait forever for an edit queued behind itself.
async function progress(promise, step) {
  let timer;
  try {
    return await Promise.race([promise, new Promise((_, reject) => {
      timer = setTimeout(() => reject(new Error('Workbook operation stalled at ' + step)), 15000);
    })]);
  } finally { clearTimeout(timer) }
}

async function casebook(run) {
  const root = fs.mkdtempSync(join(tmpdir(), 'mokrew-xlsx-save-'));
  const path = join(root, basename(fixture));
  fs.copyFileSync(fixture, path);
  const store = new Store(join(root, 'app'));
  let session;
  const provider = new NativeFormat('xlsx', {
    async open(source) {
      session = createXlsxDocumentSession(source.path ?? source.name, source.bytes);
      return session;
    },
  });
  const files = { ...fs, atomicWrite, atomicWriteNew };
  const context = { session: { id: 'workbench', workspaceId: 'xlsx-save' }, signal: new AbortController().signal };
  const documents = new Documents(store, {}, {
    path: (_context, path) => path,
    plan: (_context, _retry, execute) => ({ execute }),
  }, fixtureFiles(files), {}, () => provider, () => context);
  const tools = fixtureTools(documents, 'xlsx');
  const persisted = (file = path) => {
    const reopened = createXlsxDocumentSession(file, fs.readFileSync(file));
    const model = [...reopened.ast().worksheets.values()][0];
    return Object.fromEntries(model.cells.map(cell => [cell.reference, cell.content?.value]));
  };
  try {
    const { id } = await documents.open({ path }, context);
    await documents.mode(id, true);
    const edit = (cell, value) => documents.command(id, { command: { kind: 'sheet.setCell', sheet: 'workbook:sheet:1', cell, value } });
    const save = target => documents.save(id, target);
    const saveEvidence = name => {
      if (!output) return;
      fs.mkdirSync(output, { recursive: true });
      fs.copyFileSync(path, join(output, name));
    };
    const explicit = revision => documentOperations['document.save'](documents, { id, revision }, context.signal);
    const agent = async revision => {
      const request = await tools.get('document_save').prepare({ id, revision }, context);
      return (await request.execute()).value;
    };
    await run({ root, path, id, edit, save, explicit, agent, persisted, saveEvidence, provider, files, documents, native: () => session });
  } finally {
    await documents.close();
    store.close();
    fs.rmSync(root, { recursive: true, force: true });
  }
}

test('XLSX-C010 stale compilation cannot publish and the next save uses the newer native revision', async () => {
  await casebook(async ({ path, id, edit, save, persisted, saveEvidence, provider, documents, native }) => {
    const original = fs.readFileSync(path);
    const baseline = persisted();
    await edit('C3', 701);
    const serialize = provider.serialize.bind(provider);
    const compiled = Promise.withResolvers();
    const release = Promise.withResolvers();
    provider.serialize = async (...args) => {
      const captured = await serialize(...args);
      compiled.resolve(createXlsxDocumentSession(path, captured));
      await release.promise;
      return captured;
    };
    const saving = save();
    const assertOutdated = assert.rejects(saving, /另一个操作修改|当前文档已变更/u);
    try {
      const capture = await progress(compiled.promise, 'first compilation');
      const staged = capture.ast().worksheets.get('workbook:sheet:1').cells.find(cell => cell.reference === 'C3');
      assert.equal(staged.content.value, 701);
      await progress(edit('C4', 702), 'concurrent edit');
    } finally {
      release.resolve();
      provider.serialize = serialize;
    }
    await assertOutdated;
    assert.deepEqual(fs.readFileSync(path), original);
    assert.deepEqual(persisted(), baseline);
    assert.equal((await documents.status(id)).dirty, true);
    assert.equal(native().state().dirty, true);
    const saved = await save();
    assert.equal(saved.dirty, false);
    assert.equal(native().state().dirty, false);
    assert.deepEqual([persisted().C3, persisted().C4], [701, 702]);
    saveEvidence('xlsx-66-concurrent-save-retry.xlsx');
  });
});

test('XLSX-C010 acknowledges the published AST revision before loading a new location', async () => {
  await casebook(async ({ root, edit, save, persisted, provider }) => {
    await edit('C3', 751);
    const destination = join(root, 'concurrent-native-copy.xlsx');
    const enteredOpen = Promise.withResolvers();
    const releaseOpen = Promise.withResolvers();
    const open = provider.open.bind(provider);
    provider.open = async source => {
      if (source.path === destination) {
        enteredOpen.resolve('reopening');
        await releaseOpen.promise;
      }
      return open(source);
    };
    const saving = save(destination);
    const first = await Promise.race([saving.then(() => 'published'), enteredOpen.promise]);
    releaseOpen.resolve();
    const published = await saving;
    assert.equal(first, 'published');
    assert.equal(published.dirty, false);
    assert.equal(persisted(destination).C3, 751);
    await edit('C3', 752);
    assert.equal(persisted(destination).C3, 751);
  });
});

test('XLSX-C011 serialization and publication failures preserve the last valid package and the active draft', async () => {
  await casebook(async ({ root, path, id, edit, save, persisted, saveEvidence, provider, files, documents, native }) => {
    await edit('C3', 801);
    await save();
    const first = fs.readFileSync(path);
    await edit('C3', 802);
    const serialize = provider.serialize.bind(provider);
    provider.serialize = async () => { throw new Error('injected XLSX serialization failure'); };
    await assert.rejects(save(), /injected XLSX serialization failure/u);
    provider.serialize = serialize;
    assert.deepEqual(fs.readFileSync(path), first);
    assert.equal(persisted().C3, 801);
    assert.equal((await documents.status(id)).dirty, true);

    let attempted = false;
    files.atomicWrite = (destination, bytes, mode) => {
      if (destination !== path) return atomicWrite(destination, bytes, mode);
      attempted = true;
      const staged = createXlsxDocumentSession(path, bytes).ast().worksheets.get('workbook:sheet:1');
      assert.equal(staged.cells.find(cell => cell.reference === 'C3').content.value, 802);
      throw Object.assign(new Error('injected XLSX publication failure'), { code: 'EACCES' });
    };
    await assert.rejects(save(), /injected XLSX publication failure/u);
    files.atomicWrite = atomicWrite;
    assert.equal(attempted, true);
    assert.deepEqual(fs.readFileSync(path), first);
    assert.equal((await documents.status(id)).dirty, true);
    assert.equal(native().state().dirty, true);
    assert.equal(documents.store.read().documents[0].pending, undefined);
    assert.equal(fs.readdirSync(root).some(name => name.endsWith('.tmp')), false);
    await save();
    assert.equal(persisted().C3, 802);
    assert.equal((await documents.status(id)).dirty, false);
    saveEvidence('xlsx-66-publication-recovery.xlsx');

    await edit('C4', 803);
    const copy = join(root, 'native-copy.xlsx');
    await save(copy);
    assert.equal((await documents.status(id)).path, copy);
    assert.equal(persisted(copy).C4, 803);
    assert.notEqual(persisted().C4, 803);
    await edit('C4', 804);
    assert.equal(native().state().dirty, true);
    assert.equal(persisted(copy).C4, 803);
  });
});

test('XLSX saves queue separately from edits and closing the workbook drains the second publication', async () => {
  await casebook(async ({id,path,provider,documents,save,edit,persisted,saveEvidence}) => {
    const original=fs.readFileSync(path);
    await edit('C3',901);
    const captured=[Promise.withResolvers(),Promise.withResolvers()];
    const release=[Promise.withResolvers(),Promise.withResolvers()];
    const serializations=[],receipts=[];
    const compile=provider.serialize.bind(provider),acknowledge=provider.saved.bind(provider);
    provider.serialize=async (...args)=>{
      const index=serializations.length;
      serializations.push(args[2].saveId);
      const bytes=await compile(...args);
      captured[index].resolve();
      await release[index].promise;
      return bytes;
    };
    provider.saved=(...args)=>{
      acknowledge(...args);
      receipts.push(args[2]);
    };
    let closed=false;
    const first=assert.rejects(save(),/当前文档已变更/u);
    try{
      await progress(captured[0].promise, 'queue entry');
      await progress(edit('C4',902), 'next revision');
      const second=save();
      const closing=documents.discard(id).then(result=>{closed=result.closed});
      await new Promise(resolve=>setImmediate(resolve));
      assert.equal(serializations.length,1);
      assert.equal(closed,false);
      release[0].resolve();
      await first;
      await progress(captured[1].promise, 'queued save');
      assert.equal(closed,false);
      assert.notEqual(serializations[0],serializations[1]);
      assert.deepEqual(receipts,[]);
      assert.deepEqual(fs.readFileSync(path),original);
      release[1].resolve();
      assert.equal((await second).dirty,false);
      await closing;
      assert.equal(closed,true);
      assert.deepEqual(receipts,[serializations[1]]);
      assert.deepEqual([persisted().C3,persisted().C4],[901,902]);
      saveEvidence('xlsx-66-last-publication-before-close.xlsx');
    }finally{for(const gate of release)gate.resolve()}
  });
});

test('XLSX refuses a queued Save As when the earlier publication already changed the document identity', async () => {
  await casebook(async ({root,path,provider,save,edit,persisted})=>{
    await edit('C3',903);
    const first=join(root,'first-copy.xlsx'),second=join(root,'wrong-copy.xlsx');
    const entered=Promise.withResolvers(),release=Promise.withResolvers();
    const compile=provider.serialize.bind(provider);
    let calls=0;
    provider.serialize=async (...args)=>{
      calls++;
      const output=await compile(...args);
      entered.resolve();
      await release.promise;
      return output;
    };
    const initial=fs.readFileSync(path);
    const published=save(first);
    await progress(entered.promise, 'Save As');
    const stale=assert.rejects(save(second),/当前文档已变更/u);
    release.resolve();
    const result=await published;
    await stale;
    assert.equal(result.path,first);
    assert.equal(calls,1);
    assert.equal(persisted(first).C3,903);
    assert.equal(fs.existsSync(second),false);
    assert.deepEqual(fs.readFileSync(path),initial);
  });
});

for(const actor of ['explicit','agent'])test('XLSX '+actor+' revision is published before a later edit',async()=>{
  await casebook(async controls=>{
    const {id,path,documents,provider,edit,persisted}=controls;
    await edit('C3',904);
    const prior=await documents.status(id),original=fs.readFileSync(path);
    const compile=provider.serialize.bind(provider);
    const captured=Promise.withResolvers(),resume=Promise.withResolvers();
    let count=0;
    provider.serialize=async (...args)=>{
      count++;
      const output=await compile(...args);
      captured.resolve();
      await resume.promise;
      return output;
    };
    await assert.rejects(controls[actor](prior.revision-1),/重新|更改/u);
    assert.equal(count,0);
    const published=controls[actor](prior.revision);
    await progress(captured.promise,'explicit compilation');
    const queued=edit('C4',905);
    try{
      await new Promise(resolve=>setImmediate(resolve));
      assert.equal((await documents.status(id)).revision,prior.revision);
      assert.deepEqual(fs.readFileSync(path),original);
    }finally{resume.resolve()}
    const saved=await published;
    await queued;
    assert.equal(count,1);
    assert.equal(saved.dirty,false);
    assert.equal(saved.savedNode,prior.historyNode);
    const final=await documents.status(id);
    assert.equal(final.savedNode,saved.savedNode);
    assert.notEqual(final.historyNode,final.savedNode);
    assert.equal(final.dirty,true);
    assert.equal(persisted().C3,904);
    assert.notEqual(persisted().C4,905);
  });
});

for(const order of [['explicit','save'],['save','explicit']])test('XLSX close drains '+order.join(' then ')+' without overlapping receipts',async()=>{
  await casebook(async controls=>{
    const {id,documents,edit,provider,persisted}=controls;
    await edit('C3',906);
    const {revision}=await documents.status(id);
    const start=key=>key==='save'?controls.save():controls.explicit(revision);
    const compile=provider.serialize.bind(provider);
    const captured=[Promise.withResolvers(),Promise.withResolvers()];
    const release=[Promise.withResolvers(),Promise.withResolvers()];
    let count=0,closed=false;
    provider.serialize=async (...args)=>{
      const index=count++;
      const bytes=await compile(...args);
      captured[index].resolve();
      await release[index].promise;
      if(!index)throw new Error('first compilation failed');
      return bytes;
    };
    const first=assert.rejects(start(order[0]),/first compilation failed/u);
    try{
      await progress(captured[0].promise,'first '+order[0]);
      const second=start(order[1]);
      const closing=documents.discard(id).then(r=>{closed=r.closed});
      await new Promise(resolve=>setImmediate(resolve));
      assert.equal(count,1);
      assert.equal(closed,false);
      release[0].resolve();
      await first;
      await progress(captured[1].promise,'next '+order[1]);
      assert.equal(count,2);
      assert.equal(closed,false);
      release[1].resolve();
      assert.equal((await second).dirty,false);
      await closing;
      assert.equal(closed,true);
      assert.equal(persisted().C3,906);
    }finally{for(const gate of release)gate.resolve()}
  });
});
