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
// The reference catalogs are read from a caller-supplied directory and stay outside the application.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { documentSamples, buildId } from '../../document-check.mjs';
import { sha256 } from '../../pptx-external-agent-roundtrip.mjs';

export function declarationSamples(name) {
  assert.ok(process.argv[2], 'Pass the directory containing the OOXML reference catalogs');
  const directory = resolve(process.argv[2]);
  const suite = documentSamples('pptx', name);
  const catalogs = {};
  function catalog(file) {
    const data = readFileSync(join(directory, file + '.json'));
    catalogs[file] = sha256(data);
    writeFileSync(join(suite.output, 'catalogs.json'), JSON.stringify({build:buildId(), catalogs}, null, 2));
    return JSON.parse(data);
  }
  return { ...suite, directory, catalog };
}
