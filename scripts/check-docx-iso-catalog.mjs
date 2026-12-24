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
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed, packageFile } from './document-check.mjs';

const validator = 'document/dist/opc/ooxml/schemaValidation.js';
const sha = bytes => createHash('sha256').update(bytes).digest('hex');

// The engine checks the archived schemas against its pinned digests. Keep the
// built-in profiles and the external profiles separate in the same validator.
export async function loadIsoCatalog(archives) {
  const { validateOoxmlSchema, ooxmlSchemaProfile } = await installed(validator);
  const sources = new Map();
  const expected = {};
  for (const [family, label] of [['strict', 'Strict'], ['transitional', 'Transitional']]) {
    const bytes = readFileSync(join(archives, 'OfficeOpenXML-XMLSchema-' + label + '.zip'));
    ooxmlSchemaProfile(family, bytes);
    sources.set(family, bytes);
    expected[label] = sha(bytes);
  }
  return {
    expected, digest:sha(readFileSync(packageFile(validator))),
    schemaPath(family, namespace) {
      const bytes = sources.get(family);
      if (!bytes) throw new Error('Unknown schema family ' + family);
      return ooxmlSchemaProfile(family, bytes).paths.get(namespace);
    },
    validateOoxmlSchema(entries, parts, family, signal, options) {
      const iso2026 = sources.get(family);
      if (!iso2026) throw new Error('Unknown schema family ' + family);
      return validateOoxmlSchema(entries, parts, family, signal, { ...options, iso2026 });
    },
  };
}
