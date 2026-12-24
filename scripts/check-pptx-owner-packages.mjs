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
import { execFileSync } from 'node:child_process';
import { mkdtempSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { inputs } from './check-pptx-owner-revisions.mjs';
import { decks } from './pptx-checks/support/deck.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2], 'Pass the ownerRevisions desktop save directory');
const { output, read } = decks('owner-packages');
const run = mkdtempSync(join(output,'run-'));
const script = fileURLToPath(new URL('./check-pptx-owner-revisions.mjs',import.meta.url));

// Only the existing owner suite writes these inputs and their two variants.
for (const name of Object.values(inputs)) read(name);
execFileSync(process.execPath, [script,run], { stdio:'inherit' });
for (const name of Object.values(inputs)) read(name);
verifyParts('owner-packages', [run,resolve(process.argv[2])], { schemas:false });
