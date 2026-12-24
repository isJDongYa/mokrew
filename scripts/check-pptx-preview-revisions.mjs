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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const test1 = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const name = 'pptx-02-shapes-groups-and-layering.pptx';
const original = join(test1, '__echoink_document_fixtures__/pptx', name);
const { RunningTree } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/startup.js')));

test('PPTX A012 A014 workbench, search, timing and Agent coherently project the same current AST', async () => {
  const area = mkdtempSync(join(tmpdir(), 'mokrew-pptx-revisions-'));
  const path = join(area, name);
  copyFileSync(original, path);
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const runtime = new RunningTree(join(area, 'store'));
  try {
    const { id: workspace } = await runtime.dispatch('workspace.add', { path: area });
    const { id } = await runtime.dispatch('document.open', { workspace, path });
    const dispatch = (name, args = {}) => runtime.dispatch(name, { id, ...args });
    const preview = (view, args = {}) => dispatch('document.preview', { view, ...args });
    const shapeTitle = ({ content }) => content.presentation.slides[0].elements.find(shape => shape.id === '2').text;
    const before = await dispatch('document.status');
    assert.equal(before.astRevision, 0);
    await dispatch('document.mode', { edit: true });
    const editing = await dispatch('document.status');
    assert.equal(editing.astRevision, 0);
    assert.ok(editing.revision > before.revision);
    const replacement = 'Visible native text at revision one';
    assert.deepEqual((await preview('search', { query: replacement })).content.matches, []);
    const [edit, canvas, found, timing, agent] = await Promise.all([
      dispatch('document.command', { revision: editing.revision, command: {
        kind: 'presentation.replaceText', slideId: '256', search: 'Native shape order', replacement,
      } }),
      preview('workbench'), preview('search', { query: replacement }), preview('presentation-timing-structure', { slideId: '256' }),
      preview('pptx-agent-ast', { selector: { scope: 'text', slideId: '256', shapeId: '2' } }),
    ]);
    for (const { document, content } of [canvas, found, timing, agent]) {
      assert.ok([editing.revision, edit.revision].includes(document.revision));
      assert.equal(document.astRevision, content.revision);
      assert.equal(content.revision, document.revision === edit.revision ? 1 : 0);
    }
    assert.equal(shapeTitle(canvas), canvas.document.revision === edit.revision ? replacement : 'Native shape order');
    assert.equal(found.content.matches.length, found.document.revision === edit.revision ? 1 : 0);
    assert.deepEqual(readFileSync(path), readFileSync(original), 'reading and editing the draft left the source file intact');
    const search = async () => (await preview('search', { query: replacement })).content;
    assert.equal((await search()).kind, 'pptx.search-projection');
    assert.equal((await search()).matches[0].shape, '2');
    await dispatch('document.command', { revision: (await dispatch('document.status')).revision, direction: 'undo' });
    assert.deepEqual((await search()).matches, []);
    assert.equal((await search()).revision, 2);
    await dispatch('document.command', { revision: (await dispatch('document.status')).revision, direction: 'redo' });
    assert.equal((await search()).matches.length, 1);
    assert.equal((await search()).revision, 3);
    await dispatch('document.save');
    assert.equal((await dispatch('document.status')).astRevision, 3, 'saving is a document-service update only');
    assert.equal(shapeTitle(await preview('workbench')), replacement);
  } finally {
    await runtime.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    rmSync(area, { recursive: true, force: true });
  }
});
