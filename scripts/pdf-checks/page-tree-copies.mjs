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
import { test } from 'node:test';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { compile, engine, fixtures, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const baseline = JSON.parse(readFileSync(new URL('../pdf-core-baseline.json', import.meta.url)));
const modes = {
  incremental: { mode: 'incremental' },
  rewrite: { mode: 'full', preservePageTree: true },
  rebuild: { mode: 'full', preservePageTree: false }
};

test('PDF-K-174/175/176/223 retain ordinary save and compare explicit page tree reconstruction', () => {
  const runs = [];
  for (const { name, fromText, toText, page } of baseline.sampled) {
    const code = name.slice(4, 6);
    const input = sample(name);
    const source = sha(input);
    assert.equal(source, baseline.cases.find(record => record.name === name).sha256);
    const session = open(name, input);
    const items = ast => read(ast, { scope: 'text', page, limit: 100 }).items;
    try {
      const initial = session.ast();
      const found = items(initial).filter(item => item.text === fromText);
      assert.equal(found.length, 1);
      assert.ok(found[0].editTarget);
      session.apply({ operation: 'replaceText', pageNumber: page, target: found[0].editTarget, text: toText });
      const edited = session.ast();
      session.undo();
      assert.equal(session.ast(), initial);
      session.redo();
      assert.equal(session.ast(), edited);
      const expected = items(initial).map(item => item.text === fromText ? toText : item.text);
      const files = {};
      for (const [mode, options] of Object.entries(modes)) {
        const bytes = Buffer.from(compile(edited, options));
        if (mode === 'incremental') assert.deepEqual(bytes.subarray(0, input.length), input);
        const path = join(out, code + '-' + mode + '.pdf');
        writeFileSync(path, bytes);
        const reopened = parse(readFileSync(path));
        assert.deepEqual(items(reopened).map(item => item.text), expected);
        assert.equal(reopened.pages.length, initial.pages.length);
        assert.equal(session.ast(), edited);
        files[mode] = sha(bytes);
      }
      assert.equal(sha(session.save()), files.incremental);
      assert.equal(sha(compile(initial)), source);
      assert.equal(sha(sample(name)), source);
      runs.push({ name, source, code, page, files });
    } finally { session.close(); }
  }
  assert.equal(runs.length, 8);
  save('copies', runs);
  execFileSync(verifier,
    [fileURLToPath(new URL('./support/page-tree-copies.py', import.meta.url)), fixtures, out],
    { stdio: 'inherit', timeout: 90000 });
});
