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
import * as fs from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { tmpdir } from 'node:os';
import { buildId, documentSamples, installed } from './document-check.mjs';
import { fixtureFiles, fixtureTools } from './document-service-fixture.mjs';

const { Documents } = await installed('growth.documents/dist/documents.js');
const { Store, atomicWrite, atomicWriteNew } = await installed('storage/dist/index.js');
const examples = {
  docx: ['docx-24-gantry-clearance-anchors.docx', 'docx-01-operations-handbook.docx'],
  xlsx: ['xlsx-05-formula-references-and-errors.xlsx', 'xlsx-104-worksheet-copy-source.xlsx'],
  pptx: ['pptx-01-operations-briefing.pptx', 'pptx-02-shapes-groups-and-layering.pptx'],
};

for (const [format, [original, replacement]] of Object.entries(examples)) {
  test(format + ' saved reads cannot publish a superseded AST or a revoked selection', async t => {
    const { sample, output } = documentSamples(format, 'read-version');
    const { create } = await installed('growth.document.' + format + '/dist/format.js');
    const engine = create();
    const root = fs.mkdtempSync(join(tmpdir(), 'mokrew-read-version-'));
    const path = join(root, 'current.' + format);
    fs.writeFileSync(path, sample(original));
    const replacementBytes = sample(replacement);
    const context = { callId: 'read', session: { id: 'test', workspaceId: 'local', turns: [] }, signal: new AbortController().signal };
    const store = new Store(join(root, 'store'));
    let authorized = true;
    const owner = new Documents(store, {}, {
      path: (_ctx, file) => {
        if (!authorized || file !== path) throw new Error('Read revoked');
        return file;
      },
      plan: (_ctx, _retry, execute) => ({ execute }),
    }, fixtureFiles({ ...fs, atomicWrite, atomicWriteNew }), {}, () => engine, () => context);
    t.after(async () => {
      await owner.close();
      store.close();
      fs.rmSync(root, { recursive: true, force: true });
    });
    const reader = fixtureTools(owner, format).get('document_read');
    const read = async input => (await (await reader.prepare(input, context)).execute()).value;
    const { id } = await owner.open({ path }, context);
    const before = await read({ path });
    const editing = await owner.mode(id, true);
    const marker = 'draft-only-q91';
    const command = {
      docx: { kind: 'word.insertParagraph', text: marker },
      xlsx: { kind: 'sheet.setCell', sheet: before.content.xlsx?.items[0]?.id, cell: 'A1', value: marker },
      pptx: { kind: 'presentation.addSlide', name: marker },
    }[format];
    await owner.command(id, { revision: editing.revision, command });
    const dirty = await owner.status(id);
    assert.equal(dirty.dirty, true);
    const selector = format === 'xlsx' ? { xlsx: { scope: 'cell', sheetId: command.sheet, cell: 'A1' } } : {};
    const getLive = () => read({ id, ...selector });
    const live = await getLive();
    assert.equal(live.document.revision, dirty.revision);
    assert.match(JSON.stringify(live.content), /draft-only-q91/u);
    assert.doesNotMatch(JSON.stringify((await read({ path, ...selector })).content), /draft-only-q91/u);
    assert.equal(live.document.version, before.document.version);
    // Interleave only after the installed provider computed a real AST result.
    const project = engine.project.bind(engine);
    let intervene, count = 0;
    engine.project = async (...args) => {
      const value = await project(...args);
      if (intervene) {
        const action = intervene;
        intervene = undefined;
        assert.notEqual(args[0], id);
        count++;
        action();
      }
      return value;
    };
    intervene = () => {
      fs.writeFileSync(path + '.next', replacementBytes);
      fs.renameSync(path + '.next', path);
    };
    await assert.rejects(read({ path }), /版本已变化|已更改|已变更/u);
    const after = await read({ path });
    assert.notEqual(after.document.version, before.document.version);
    assert.notDeepEqual(after.content, before.content);
    const stillLive = await getLive();
    assert.equal(stillLive.document.revision, live.document.revision);
    assert.equal(stillLive.document.version, live.document.version);
    assert.deepEqual(stillLive.content, live.content);
    intervene = () => { authorized = false };
    await assert.rejects(read({ path }), /Read revoked/u);
    authorized = true;
    assert.equal(count, 2);
    assert.equal((await read({ path })).document.version, after.document.version);
    assert.equal((await owner.status(id)).revision, dirty.revision);
    const move = async direction => owner.command(id, { revision: (await owner.status(id)).revision, direction });
    await move('undo');
    assert.doesNotMatch(JSON.stringify((await getLive()).content), /draft-only-q91/u);
    await move('redo');
    assert.match(JSON.stringify((await getLive()).content), /draft-only-q91/u);
    assert.equal((await owner.status(id)).dirty, true);
    assert.deepEqual(fs.readFileSync(path), replacementBytes);
    sample(original);
    sample(replacement);
    fs.writeFileSync(join(output, 'observations.json'), JSON.stringify({ build:buildId(), format, original, replacement,
      diskBefore:before.document.version, diskAfter:after.document.version, active:stillLive.document.version,
      revision:stillLive.document.revision, undoRedo:true, rejected:['superseded','revoked'] }, null, 2) + '\n');
  });
}
