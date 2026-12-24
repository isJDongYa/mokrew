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
import { mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const artifacts = resolve(process.argv[2] ?? 'dist/test-results/pptx-new-and-view');
const load = (name, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', path)));
const { RunningTree } = await load('tree', 'startup.js');
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');

test('PPTX-E030 and E031 create a valid blank deck, write native content and save a separate package', async () => {
  const directory = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-native-pptx-')));
  const workspacePath = join(directory, 'project');
  mkdirSync(workspacePath);
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(directory, 'home');
  const runtime = new RunningTree(join(directory, 'state'));
  try {
    const workspace = await runtime.dispatch('workspace.add', { path: workspacePath, name: 'Native presentation creation' });
    const { id: session } = await runtime.dispatch('session.new', { workspace: workspace.id, name: 'Native creation test' });
    const scope = { workspace: workspace.id, session };
    const call = (action, args) => runtime.dispatch(action, { ...scope, ...args });
    const name = 'New native dispatch.pptx';
    const path = join(workspacePath, name);
    const invoke = () => call('tool.invoke', { name: 'document_create', input: { path } });
    const result = await invoke();
    assert.ok(result.ok, JSON.stringify(result));
    const emptyPath = join(workspacePath, 'Empty native dispatch.pptx');
    const emptyResult = await call('tool.invoke', { name: 'document_create', input: { path: emptyPath, pptxInitialSlides: 0 } });
    assert.ok(emptyResult.ok, JSON.stringify(emptyResult));
    const empty = createPptxDocumentSession(emptyPath, readFileSync(emptyPath));
    assert.equal(empty.ast().presentation.slides.length, 0);
    empty.close();
    const blank = readFileSync(path);
    const original = createPptxDocumentSession(name, blank);
    try {
      assert.equal(original.ast().presentation.slides.length, 1);
      assert.equal(original.ast().presentation.slides[0].elements.length, 0);
      assert.equal(original.ast().presentation.layouts[0].type, 'blank');
      assert.deepEqual(original.ast().presentation.layouts[1].elements.map(shape => shape.placeholder.type), ['title', 'obj']);
      const schema = await original.validateSchema({});
      assert.deepEqual([schema.family, schema.checkedParts, schema.invalidParts], ['transitional', 6, 0]);
      assert.deepEqual(original.save(), blank);
    } finally { original.close(); }
    await assert.rejects(async () => {
      const duplicate = await invoke();
      if (!duplicate.ok) throw new Error(duplicate.text);
    }, /exists|存在|EEXIST/iu);
    assert.deepEqual(readFileSync(path), blank);
    const { id } = await call('document.open', { path });
    await call('document.mode', { id, edit: true });
    const authored = 'Quay inspection completed.';
    await call('document.command', { id, revision: (await call('document.status', { id })).revision, command: { kind: 'presentation.addTextShape', slideId: '256',
      bounds: { x: 1_015_000, y: 932_000, width: 5_800_000, height: 700_000 },
      text: authored } });
    const draft = (await call('document.preview', { id })).content.presentation;
    assert.ok(draft.slides[0].elements.some(item => item.text === authored));
    assert.deepEqual(readFileSync(path), blank);
    const copy = join(workspacePath, 'Verified dispatch.pptx');
    await call('document.save', { id, path: copy });
    assert.deepEqual(readFileSync(path), blank);
    await call('document.discard', { id });
    const reopened = await call('document.open', { path: copy });
    const saved = (await call('document.preview', { id: reopened.id })).content.presentation;
    assert.ok(saved.slides[0].elements.some(item => item.text === authored));
    const edited = readFileSync(copy);
    assert.match(Buffer.from(unzipSync(edited)['ppt/slides/slide1.xml']).toString(), /Quay inspection completed\./u);
    mkdirSync(artifacts, { recursive: true });
    writeFileSync(join(artifacts, 'pptx-61-native-blank-presentation.pptx'), blank);
    writeFileSync(join(artifacts, 'comparison-61-saved-as-native-presentation.pptx'), edited);
  } finally {
    await runtime.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    rmSync(directory, { recursive: true, force: true });
  }
});
