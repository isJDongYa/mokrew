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
import { runTrials } from './pdf-checks/support/standard-field-run.mjs';

const [trialPath, ...inputs] = process.argv.slice(2);
assert.ok(trialPath && inputs.length, 'Supply the field target JSON followed by source IDs or explicitly constructed PDF paths');
const read = path => path && JSON.parse(readFileSync(path, 'utf8'));
const priority = process.env.MOKREW_PDF_FIELD_PRIORITY ?? 'P0';
assert.match(priority, /^P[012]$/u);
await runTrials(priority, inputs, {
  priority,
  targets: read(trialPath).filter(row => row.priority === priority),
  containers: read(process.env.MOKREW_PDF_CONTAINERS),
  ancestorMap: read(process.env.MOKREW_PDF_ANCESTORS),
  attributes: process.env.MOKREW_PDF_STRUCTURE_TRIALS === '1',
  signedMode: process.env.MOKREW_PDF_SIGNED_FIELDS === '1',
  collections: process.env.MOKREW_PDF_COLLECTIONS === '1',
  conditions: process.env.MOKREW_PDF_ANNOTATION_RULES === '1',
  dependencies: process.env.MOKREW_PDF_CONDITIONS === '1',
  alternates: process.env.MOKREW_PDF_ALTERNATE_SAMPLE === '1',
});
