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

export function checkedEdit(doc,edit) {
  const base=doc.ast();
  assert.equal(doc.apply(edit).changed,true);
  const changed=doc.ast();
  doc.undo();
  assert.equal(doc.ast(),base);
  doc.redo();
  assert.equal(doc.ast(),changed);
  return changed;
}
