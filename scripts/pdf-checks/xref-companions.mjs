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
import assert from 'node:assert/strict';
import * as processes from 'node:child_process';
import * as files from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { fixtureFiles } from '../document-service-fixture.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas } from './support/raster.mjs';
import { compile, engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import { archive, filename, grant, inspectArchive, inspectSection } from './support/xref-archive.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { Store, atomicWrite, atomicWriteNew } = await installed('storage/dist/index.js');
const { Documents } = await installed('growth.documents/dist/documents.js');
const { PdfExternalXrefRequired } = await engine('document/pdfXref');
const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { planPdfCompilation } = await engine('document/pdfDocumentCompiler');
const directory = 'arlington-v002-external-xref/pdf-';
const driver = () => create({ context: async () => canvas }, files, processes);
const title = Title => ({ operation: 'setMetadata', values: { Title } });
const inputs = version => ({
  source: sample(directory + version + '/reference-external.pdf'),
  side: sample(directory + version + '/' + filename),
});

const companions = {};
test.after(() => {
  if (Object.keys(companions).length) save('companions', companions);
});

for (const version of ['1.5', '1.6', '1.7']) test('PDF ' + version + ' retains the granted external xref section in the previous revision', async t => {
  const { source, side } = inputs(version), fixture = archive(version);
  assert.deepEqual(source, fixture.external);
  assert.deepEqual(side, fixture.side);
  inspectArchive(version, source, side, fixture.offsets);
  const service = driver();
  t.after(() => service.release());
  const load = (id, bytes, options) => service.open({
    id, bytes, name: id + '.pdf', history: [], cursor: 0, cleanCursor: 0, pdfExternalXrefFiles: options.externalXrefFiles,
  });
  const render = async id => Buffer.from((await service.render(id, 1, AbortSignal.timeout(10000))).bytes);
  const folder = join(out, 'pdf-' + version);
  files.mkdirSync(folder, { recursive: true });
  files.writeFileSync(join(folder, filename), fixture.side);
  const Title = 'Historical offset table verified';
  await assert.rejects(load('denied', source, {}), PdfExternalXrefRequired);
  const options = grant(side);
  assert.equal(parse(source, options).model.xref.sections[0].externalFile, filename);
  async function edit(id, bytes, options) {
    const path = join(folder, id + '.pdf'), output = join(folder, id + '-saved.pdf');
    files.writeFileSync(path, bytes);
    await load(id, bytes, options);
    const first = await render(id);
    assert.equal(service.apply(id, title(Title)).changed, true);
    assert.equal(service.undo(id), true);
    assert.equal(service.redo(id), true);
    files.writeFileSync(output, await service.serialize(id, false));
    const saved = files.readFileSync(output);
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    const ast = parse(saved, options);
    assert.deepEqual(compile(ast), saved);
    assert.equal(ast.model.header.version, version);
    assert.equal(ast.model.resolve(ast.model.trailer.entries.Info).entries.Title, Title);
    await load(id + '-saved', saved, options);
    assert.deepEqual(await render(id + '-saved'), first);
    files.writeFileSync(join(folder, id + '-native.png'), first);
    return { path, output, saved, model: ast.model, page: sha(first) };
  }
  const external = await edit('external', source, options);
  assert.throws(() => parse(external.saved), PdfExternalXrefRequired);
  const previous = external.model.xref.sections.find(item => item.externalFile === filename);
  assert.equal(previous.source.kind, 'previous');
  inspectSection(previous.trailer.entries);
  const inline = await edit('inline', fixture.normalized(side), {});
  assert.equal(inline.page, external.page);
  const reference = path => {
    processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });
    return processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
      ['-r', '72', '-singlefile', '-png', path], { timeout: 15000 });
  };
  const pixels = reference(inline.output);
  assert.deepEqual(pixels, reference(inline.path));
  files.writeFileSync(join(folder, 'inline-poppler.png'), pixels);
  companions[sha(source)] = { externalXrefFiles: [{
    name: filename, path: join('pdf-' + version, filename), sha256: sha(side),
  }] };
  save('xref-' + version, { source: sha(source), companion: sha(side), external: sha(external.saved),
    inline: sha(inline.saved), native: inline.page, reference: sha(pixels), offsets: fixture.offsets });
});

test('Changing a source renews companion authorization and a late table replacement blocks publication', async () => {
  const { source, side } = inputs('1.7');
  const root = files.realpathSync(files.mkdtempSync(join(out, 'session-')));
  const path = join(root, 'historical.pdf'), companion = join(root, filename);
  files.writeFileSync(path, source);
  files.writeFileSync(companion, side);
  const reads = [];
  let swap = false;
  const storage = () => fixtureFiles({
    ...files, atomicWriteNew,
    readFileSync(file, ...args) {
      reads.push(file);
      return files.readFileSync(file, ...args);
    },
    atomicWrite(file, bytes, mode, check) {
      if (!swap || file !== path) return atomicWrite(file, bytes, mode, check);
      return atomicWrite(file, bytes, mode, (...args) => {
        swap = false;
        files.writeFileSync(companion, Buffer.alloc(side.length));
        check(...args);
      });
    },
  });
  const context = { session: { id: 'workbench', workspaceId: 'xref' }, signal: new AbortController().signal };
  const tools = { path: (_ctx, value) => value, plan: (_ctx, _retry, execute) => ({ execute }) };
  function start() {
    const store = new Store(join(root, 'state')), provider = driver();
    const docs = new Documents(store, {}, tools, storage(), {}, () => provider, () => context);
    docs.recover();
    return { docs, provider, store, async close() {
      try { await docs.close() }
      finally { await provider.release(); store.close() }
    } };
  }
  let app = start();
  const request = (allow = false) => app.docs.open({ path, ...(allow && { pdfExternalXrefPaths: [companion] }) }, context);
  async function authorize() {
    reads.length = 0;
    await assert.rejects(request(), error => error instanceof PdfExternalXrefRequired && error.fileName === filename);
    assert.equal(reads.includes(companion), false);
    const entry = await request(true);
    assert.equal(reads.includes(companion), true);
    assert.equal('pdfXrefCompanions' in entry, false);
    return entry;
  }
  try {
    const { id } = await authorize();
    const paint = async () => sha((await app.provider.render(id, 1, context.signal)).bytes);
    const initial = await paint();
    const changed = Buffer.concat([source, Buffer.from('\n% replacement source\n')]);
    files.writeFileSync(path, changed);
    assert.equal((await authorize()).id, id);
    assert.equal(await paint(), initial);
    const { revision } = await app.docs.mode(id, true);
    const Title = 'Bound source version';
    await app.docs.editPdf(id, { revision, edit: title(Title) });
    swap = true;
    await assert.rejects(app.docs.save(id), /交叉引用/u);
    assert.equal(swap, false);
    assert.deepEqual(files.readFileSync(path), changed);
    files.writeFileSync(companion, side);
    await app.docs.save(id);
    const stored = files.readFileSync(path);
    assert.deepEqual(stored.subarray(0, changed.length), changed);
    files.mkdirSync(join(root, 'other'));
    await assert.rejects(app.docs.save(id, join(root, 'other', 'outside.pdf')), /交叉引用/u);
    await assert.rejects(app.docs.download(id), /交叉引用/u);
    await app.close();
    app = undefined;
    files.unlinkSync(companion);
    app = start();
    reads.length = 0;
    assert.equal((await request()).id, id);
    assert.equal(await paint(), initial);
    assert.equal(reads.includes(companion), false);
    await assert.rejects(app.docs.save(id), /交叉引用/u);
    files.writeFileSync(companion, Buffer.alloc(side.length));
    await assert.rejects(app.docs.save(id), /交叉引用/u);
    files.writeFileSync(companion, side);
    const adjacent = join(root, 'adjacent.pdf');
    await app.docs.save(id, adjacent);
    const copy = files.readFileSync(adjacent);
    const { model } = parse(copy, grant(side));
    assert.equal(model.resolve(model.trailer.entries.Info).entries.Title, Title);
    files.writeFileSync(join(out, 'pdf-1.7', 'adjacent.pdf'), copy);
    await app.docs.discard(id);
    assert.equal(files.readdirSync(app.store.paths.documents).some(name => name.startsWith('xref-')), false);
    save('bound', { original: sha(source), companion: sha(side), changed: sha(changed), saved: sha(stored),
      copy: sha(copy), page: initial, renewed: true, blockedAtPublication: true, recovered: true, discarded: true });
  } finally {
    await app?.close();
    files.rmSync(root, { recursive: true, force: true });
  }
});

test('Stale linearization length and first-page hints cannot override page order after a move', () => {
  const name = 'pdf-38-linearized-first-window-and-hints.pdf', source = sample(name);
  const titles = ast => ast.pages.map((_, i) => read(ast, { scope: 'text', page: i + 1 }).items[0].text);
  const original = ['FIELD CALIBRATION', 'CONTROL CHECK', 'FINAL HANDOFF'], moved = [...original.slice(1), original[0]];
  const results = [];
  for (const [status, token, replacement] of [
    ['valid', '/L 3127', '/L 3127'], ['stale', '/L 3127', '/L 3126'], ['invalid', '/O 16', '/O 15'],
  ]) {
    const bytes = Buffer.from(source.toString('latin1').replace(token, replacement), 'latin1');
    const doc = open(name, bytes);
    try {
      const before = doc.ast();
      assert.equal(before.source.linearization.status, status);
      assert.deepEqual(titles(before), original);
      const ast = checkedEdit(doc, { operation: 'movePage', pageNumber: 1, position: 3 });
      assert.equal(planPdfCompilation(ast, 'incremental').invalidatesLinearization, true);
      assert.deepEqual(titles(ast), moved);
      const output = join(out, status + '.pdf');
      files.writeFileSync(output, doc.serialize());
      const saved = files.readFileSync(output);
      processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', output], { timeout: 15000 });
      assert.deepEqual(saved, compile(ast));
      const result = parse(saved);
      assert.deepEqual(titles(result), moved);
      assert.notEqual(result.source.linearization?.status, 'valid');
      const verify = 'import pypdf,json,sys\nprint(json.dumps([page.extract_text().splitlines()[0] for page in pypdf.PdfReader(sys.argv[1],strict=True).pages]))';
      const external = JSON.parse(processes.execFileSync(verifier, ['-c', verify, output], { timeout: 15000, encoding: 'utf8' }));
      assert.deepEqual(external, moved);
      results.push({ status, source: sha(bytes), saved: sha(saved), after: result.source.linearization?.status, external });
    } finally { doc.close() }
  }
  save('linearization', results);
});
