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
import { resolve } from 'node:path';
import { packageCheck } from './pptx-checks/support/package-check.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

// Supply current PC-191 and PC-192 history results from the native Agent
// suite. An optional second directory compares archived command/tool runs.
assert.ok(process.argv[2], 'Pass the PPTX Agent history directory');
const histories = process.argv.slice(2).map(path => resolve(path));
assert.ok(histories.length <= 2);
const { fixtures, out, run } = packageCheck('table-track-identity', [
  'pptx-07-tables-and-charts.pptx',
  'pptx-28-native-table-valve-handover.pptx',
  'pptx-29-native-table-selection-and-margins.pptx',
  'pptx-30-native-table-borders-fills-and-style-presets.pptx',
  'pptx-44-native-table-conflicting-borders.pptx',
  'regressions/table-style-audit/table-fill-matrix-and-fonts.pptx',
  'regressions/table-style-audit/table-regions-and-fill-cases.pptx',
  'regressions/table-styles/pptx-76-rtl-table-style-layers.pptx',
  'regressions/table-styles/pptx-87-style-presence-colored-default.pptx',
  'regressions/table-styles/pptx-87-style-presence-empty-default.pptx',
  'regressions/text-layout/p163-table-tab-alignment.pptx',
  'regressions/xsd-declarations/pptx-v004-44-native-table-conflicting-borders.pptx',
]);
run();
verifyParts('table-identity-parts', [fixtures,out,...histories]);
