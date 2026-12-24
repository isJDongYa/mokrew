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
import { assertSlideCompilation } from './deck.mjs';

export const editions = ['ecma-2016', 'iso-2026'];
export const archiveModes = ['full', 'incremental'];

export function applyWithHistory(doc, command) {
  const before = doc.ast();
  assert.ok(doc.preflight(command).changed);
  assert.equal(doc.ast(), before);
  const receipt = doc.apply(command);
  assert.ok(receipt.changed);
  const after = doc.ast();
  assert.notEqual(after, before);
  assert.ok(doc.undo());
  assert.equal(doc.ast(), before);
  assert.ok(doc.redo());
  assert.equal(doc.ast(), after);
  return receipt;
}

export function rejectEdit(doc, command, message) {
  const ast = doc.ast(), state = doc.state();
  for (const method of ['preflight', 'apply']) {
    assert.throws(() => doc[method](command), message);
    assert.equal(doc.ast(), ast);
    assert.deepEqual(doc.state(), state);
  }
}

// Reopen exactly the bytes persisted by the requested compiler. The package
// checks in each suite inspect the ZIP independently of this receipt.
export function writeCopy(doc, path, archiveMode, onlyPart) {
  const bytes = doc.serialize({archiveMode});
  if (onlyPart) assertSlideCompilation(doc, archiveMode, onlyPart);
  else {
    const compiled = doc.lastCompilation();
    assert.equal(compiled.revision, doc.state().revision);
    assert.equal(compiled.archiveMode, archiveMode);
    assert.ok(compiled.changedParts.length);
  }
  writeFileSync(path, bytes);
  const saved = readFileSync(path);
  assert.deepEqual(saved, bytes);
  return saved;
}

export async function validateParts(doc, ...parts) {
  const checks = [];
  for (const edition of editions) for (const part of parts) {
    const result = await doc.validateSchema({part, edition, purpose:'source'});
    assert.equal(result.checkedParts, 1, part);
    assert.equal(result.invalidParts, 0, JSON.stringify(result.issues.slice(0, 2)));
    checks.push({edition, part, schema:result.schemas[part]});
  }
  return checks;
}
