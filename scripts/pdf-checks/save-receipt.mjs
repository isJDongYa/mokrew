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
import { readFileSync, writeFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { join } from 'node:path';
import test from 'node:test';
import { installed } from '../document-check.mjs';
import { invokeInTurn } from '../document-agent-fixture.mjs';
import { engine, out, save, setup } from './support/runtime.mjs';

const { versionOf } = await installed('contracts/dist/file-text.js');
const { readPdfDocumentBuffer } = await engine('pdfEngine');
const textRuns = projection => projection.pages[0].textItems.map(item => item.text);
const openedText = async file => textRuns(await readPdfDocumentBuffer(file, readFileSync(file)));

// Capture the real serialized PDF, before the writer checks the pending history node.
const gate = Symbol.for('mokrew.test.pdf.saveReceipt');
const hooks = registerHooks({ load(url, context, next) {
  const result = next(url, context);
  if (!url.endsWith('/growth.documents/dist/documents.js')) return result;
  const source = Buffer.from(result.source).toString();
  const call = 'const bytes = output && Buffer.from(output);';
  assert.equal(source.split(call).length, 2);
  return { ...result, source: source.replace(call, call +
    'await globalThis[Symbol.for("mokrew.test.pdf.saveReceipt")]?.(id,bytes);') };
} });
test.after(() => hooks.deregister());

for (const race of ['agent', 'editor', 'competing']) test(
  'Snapshot publication after a concurrent edit from ' + race, () => setup(async ctx => {
    const { runtime, open, send, workspace } = ctx;
    const { id, path } = await open('pdf-05-image-only-ocr.pdf');
    const preview = async () => (await send('document.preview', { id, page: 1 })).content;
    const status = () => send('document.status', { id });
    const publish = () => send('document.save', { id });
    const append = async (text, y) => send('document.pdfEdit', { id, revision: (await status()).revision,
      edit: { operation: 'appendText', pageNumber: 1, x: 30, y, text } });
    const entered = Promise.withResolvers(), release = Promise.withResolvers();
    const competing = race === 'competing';
    let pending;
    try {
      await append('First compiled revision', 120);
      const before = await preview(), approved = await status();
      globalThis[gate] = async (target, bytes) => {
        if (target !== id) return;
        delete globalThis[gate];
        entered.resolve(Buffer.from(bytes));
        await release.promise;
      };
      if (race === 'agent') {
        const { id: session } = await send('session.new', { name: 'PDF snapshot receipt' });
        const owner = runtime.tree.startById('mokrew.documents');
        const base = owner.context({ workspace, session }, new AbortController().signal);
        const context = { ...base, callId: 'save-receipt', turnId: 'save', session: { ...base.session,
          permissionMode: 'approval', turns: [{ input: { references: [{ kind: 'document', documentId: id }] }, steps: [] }] } };
        pending = invokeInTurn(runtime, context, 'document_save', { id, revision: approved.revision });
      } else pending = competing ? assert.rejects(publish(), /当前文档已变更，请重新保存/u) : publish();
      const bytes = await Promise.race([entered.promise, pending.then(() => assert.fail('expected pending serialization'))]);
      await append('Concurrent later edit', 90);
      const after = await preview();
      assert.ok(after.astRevision.revision > before.astRevision.revision);
      assert.deepEqual(textRuns(after), ['First compiled revision', 'Concurrent later edit']);
      if (competing) await publish();
      release.resolve();
      const receipt = await pending;
      if (race === 'agent') {
        assert.ok(receipt.ok);
        const response = JSON.parse(receipt.text);
        assert.deepEqual(response.saved, { id, path, revision: approved.revision,
          version: versionOf(readFileSync(path)), historyNode: approved.historyNode });
        assert.ok(response.dirty && response.revision > approved.revision);
        assert.notEqual(response.saved.historyNode, response.historyNode);
        save('published', { approved, receipt: response, astBefore: before.astRevision, astAfter: after.astRevision });
      }
      assert.deepEqual((await preview()).astRevision, after.astRevision);
      assert.equal((await status()).dirty, !competing);
      if (!competing) {
        assert.deepEqual(readFileSync(path), bytes);
        assert.deepEqual(await openedText(path), ['First compiled revision']);
        await send('document.command', { id, direction: 'undo' });
        assert.equal((await status()).dirty, false);
        assert.deepEqual(textRuns(await preview()), ['First compiled revision']);
        await send('document.command', { id, direction: 'redo' });
        assert.equal((await status()).dirty, true);
        await publish();
      }
      assert.equal((await status()).dirty, false);
      assert.deepEqual(await openedText(path), ['First compiled revision', 'Concurrent later edit']);
      writeFileSync(join(out, race + '.pdf'), readFileSync(path));
    } finally {
      delete globalThis[gate];
      release.resolve();
      await pending?.catch(() => {});
    }
  }));
