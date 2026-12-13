import assert from 'node:assert/strict';
import * as fs from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const test1 = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)));
const [{ Documents }, { NativeFormat }, { Store, atomicWrite, atomicWriteNew }, { createXlsxDocumentSession }] = await Promise.all([
  load('growth.documents/dist/documents.js'),
  load('document/dist/native.js'),
  load('storage/dist/index.js'),
  load('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'),
]);
const fixture = join(test1, '__echoink_document_fixtures__/xlsx/xlsx-66-native-ledger-writeback.xlsx');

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
  const documents = new Documents(store, {}, { path: (_context, path) => path, register() {} }, files, {}, () => provider, () => context);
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
    await run({ root, path, id, edit, save, persisted, saveEvidence, provider, files, documents, native: () => session });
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
      const capture = await compiled.promise;
      const staged = capture.ast().worksheets.get('workbook:sheet:1').cells.find(cell => cell.reference === 'C3');
      assert.equal(staged.content.value, 701);
      await edit('C4', 702);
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
