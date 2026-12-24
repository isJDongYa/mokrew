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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../../document-check.mjs';
import { session } from './deck.mjs';
import { archiveModes, writeCopy } from './native-edits.mjs';
import { sha256 as sha } from '../../pptx-external-agent-roundtrip.mjs';

export const { createPptxDocumentSession: open } = await session();
export const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
export const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

export function donors(plan, out) {
  assert.equal(plan.donors.length, 2);
  return plan.donors.map(({ file, sha256 }) => {
    const data = readFileSync(join(out, file));
    assert.equal(sha(data), sha256);
    return data;
  });
}

export function verifyWrites(out, doc, plan, label, inspect) {
  return archiveModes.map(archiveMode => {
    const file = plan.id + '-' + label + '-' + archiveMode + '.pptx';
    const path = join(out, file);
    const bytes = writeCopy(doc, path, archiveMode);
    const compiled = doc.lastCompilation();
    const cold = open(path, bytes);
    try {
      const slides = cold.ast().presentation.slides;
      const targets = inspect(slides, readOoxmlArchive(bytes));
      assert.equal(new Set(targets.map(item => item.part)).size, targets.length);
      if (label === 'adjacent') assert.equal(slides[0].hidden, doc.ast().presentation.slides[0].hidden);
      return { file, sha256: sha(bytes), targets, compiled };
    } finally {
      cold.close();
    }
  });
}
