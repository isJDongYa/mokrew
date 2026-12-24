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
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { readActionReply } from '../dist/tree/node_modules/@mokrew/contracts/dist/action-results.js';
import { readChange, readView, readViewPreview } from '../dist/tree/node_modules/@mokrew/document/dist/ui/document-results.js';
import { createBlankDocx } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/blank.js';
import { createBlankPptx } from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/blank.js';
import { createBlankXlsx } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/blank.js';

test('document views, previews and history survive a runtime JSON round trip', async () => {
  const home = mkdtempSync(join(tmpdir(), 'mokrew-document-results-'));
  const runtime = new RunningTree(join(home, 'data'));
  async function request(action, args) {
    const result = await runtime.dispatch(action, args);
    return readActionReply(JSON.parse(JSON.stringify({ result }))).result;
  }
  try {
    const workspace = await runtime.dispatch('workspace.add', { path: home });
    for (const [format, create] of Object.entries({docx: createBlankDocx, pptx: createBlankPptx, xlsx: createBlankXlsx})) {
      const path = join(home, 'sample.' + format);
      writeFileSync(path, create());
      const opened = readView(await request('document.open', { path, workspace: workspace.id }));
      const id = opened.id;
      assert.equal(opened.format, format);
      const state = readView(await request('document.status', { id }));
      assert.equal(state.id, id);
      const preview = readViewPreview(await request('document.preview', { id, view: 'workbench' }));
      assert.equal(preview.document.revision, state.revision);
      assert.throws(() => readView({ ...state, revision: String(state.revision) }));
      assert.throws(() => readViewPreview({ ...preview, content: [] }));
      assert.throws(() => readChange({ ...state, change: { selection: { start: {}, end: {} } } }));
      if (format !== 'docx') continue;
      readView(await request('document.mode', { id, edit: true }));
      const changed = readChange(await request('document.command', { id, command: { kind: 'word.insertParagraph', text: 'A' } }));
      assert.ok(changed.dirty);
      assert.equal(readChange(await request('document.command', { id, direction: 'undo' })).dirty, false);
    }
  } finally {
    try { await runtime.close() } finally { rmSync(home, { recursive: true, force: true }) }
  }
});
