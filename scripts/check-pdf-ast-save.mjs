import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import test from 'node:test';
import * as canvas from '@napi-rs/canvas';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = (name, file) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', file)).href);
const { RunningTree } = await load('tree', 'startup.js');
const { documentEngine } = await load('contracts', 'document-engine.js');
const { create: createPdf } = await load('growth.document.pdf', 'format.js');
const { createBlankPdf } = await load('growth.document.pdf', 'blank-pdf.js');
const { readPdfDocumentBuffer } = await load('growth.document.pdf', 'engine/pdfRuntime/pdfEngine.js');

async function openedPdf() {
  const scratch = mkdtempSync(join(tmpdir(), 'mokrew-pdf-save-'));
  const folder = join(scratch, 'workspace');
  mkdirSync(folder);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(scratch, 'default-workspace');
  const runtime = new RunningTree(join(scratch, 'state'));
  const close = async () => {
    try { await runtime.close(); }
    finally { rmSync(scratch, { recursive: true, force: true }); }
  };
  try {
    const workspace = await runtime.dispatch('workspace.add', { path: folder });
    const file = join(folder, 'save-witness.pdf');
    const original = Buffer.from(createBlankPdf());
    writeFileSync(file, original);
    const { id } = await runtime.dispatch('document.open', { workspace: workspace.id, path: file });
    const args = { id, workspace: workspace.id };
    await runtime.dispatch('document.mode', { ...args, edit: true });
    const append = (text, y) => runtime.dispatch('document.command', { ...args,
      command: { kind: 'pdf.appendText', pageNumber: 1, x: 30, y, text } });
    const preview = async () => (await runtime.dispatch('document.preview', { ...args, page: 1 })).content;
    const status = () => runtime.dispatch('document.status', args);
    const save = () => runtime.dispatch('document.save', args);
    return { runtime, file, original, close, append, preview, status, save };
  } catch (error) {
    await close();
    throw error;
  }
}

const textRuns = projection => projection.pages[0].textItems.map(item => item.text);
const reopenedTextRuns = async (file, bytes) => textRuns(await readPdfDocumentBuffer(file, bytes));

test('PDF-C008/C011 keep the current AST dirty and the last valid PDF after a failed atomic publication', async () => {
  const document = await openedPdf();
  let owner;
  let files;
  try {
    await document.append('Pending after publication failure', 100);
    const before = await document.preview();
    assert.equal((await document.status()).dirty, true);
    owner = document.runtime.tree.startById('mokrew.documents');
    files = owner.files;
    let attempted;
    const patchedFiles = Object.create(files, { atomicWrite: { value(target, bytes, mode) {
      if (realpathSync(target) !== realpathSync(document.file)) return files.atomicWrite(target, bytes, mode);
      attempted = Buffer.from(bytes);
      throw new Error('Synthetic PDF publication failure');
    } } });
    owner.files = patchedFiles;
    await assert.rejects(document.save(), /Synthetic PDF publication failure/u);
    owner.files = files;
    assert.ok(attempted, 'the compiler produced bytes and save reached atomic publication');
    assert.deepEqual(await reopenedTextRuns(document.file, attempted), ['Pending after publication failure']);
    assert.deepEqual(readFileSync(document.file), document.original);
    const after = await document.preview();
    assert.deepEqual(after.astRevision, before.astRevision);
    assert.deepEqual(textRuns(after), ['Pending after publication failure']);
    assert.equal((await document.status()).dirty, true);
    await document.save();
    assert.equal((await document.status()).dirty, false);
    assert.deepEqual(await reopenedTextRuns(document.file, readFileSync(document.file)), ['Pending after publication failure']);
  } finally {
    if (owner && files) owner.files = files;
    await document.close();
  }
});

test('PDF-C010 rejects publication when an edit advances the AST after serialization starts', { timeout: 15_000 }, async () => {
  const document = await openedPdf();
  const entered = Promise.withResolvers();
  const release = Promise.withResolvers();
  let pending;
  try {
    const contract = documentEngine('pdf');
    const fixture = 'fixture.pdf-ast.save-race';
    let pause = true;
    document.runtime.tree.register({
      declaration: { id: fixture, version: '1.0.0', entry: './fixture.js',
        provides: [contract], needs: [], environment: [], dependencies: [], optionalDependencies: [] },
      start: () => {
        const pdf = createPdf({ context: async () => canvas }, { existsSync, readFileSync }, { spawn });
        const serialize = pdf.serialize.bind(pdf);
        pdf.serialize = async (...args) => {
          const bytes = await serialize(...args);
          if (pause) {
            pause = false;
            entered.resolve(Buffer.from(bytes));
            await release.promise;
          }
          return bytes;
        };
        return pdf;
      },
      release: pdf => pdf.release(),
    });
    await document.runtime.tree.replace('mokrew.documents', contract, fixture);
    await document.append('First compiled revision', 120);
    const oldView = await document.preview();
    pending = assert.rejects(document.save(), /当前文档已变更，请重新保存/u);
    const bytes = await entered.promise;
    assert.deepEqual(await reopenedTextRuns(document.file, bytes), ['First compiled revision']);
    await document.append('Concurrent later edit', 90);
    const updated = await document.preview();
    assert.ok(updated.astRevision.revision > oldView.astRevision.revision);
    assert.deepEqual(textRuns(updated), ['First compiled revision', 'Concurrent later edit']);
    release.resolve();
    await pending;
    assert.deepEqual(readFileSync(document.file), document.original);
    assert.deepEqual((await document.preview()).astRevision, updated.astRevision);
    assert.equal((await document.status()).dirty, true);
    await document.save();
    assert.equal((await document.status()).dirty, false);
    assert.deepEqual(await reopenedTextRuns(document.file, readFileSync(document.file)), ['First compiled revision', 'Concurrent later edit']);
  } finally {
    release.resolve();
    await pending?.catch(() => {});
    await document.close();
  }
});
