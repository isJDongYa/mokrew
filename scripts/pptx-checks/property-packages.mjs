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
import { test } from 'node:test';
import { packageCheck } from './support/package-check.mjs';
import { verifyParts } from './support/verify-parts.mjs';

test('table defaults, recent colors, view scale and protected settings', () => {
  const { out, run } = packageCheck('document-defaults', [
    'comparison-32-e240.pptx',
    'pptx-07-tables-and-charts.pptx',
    'pptx-37-strict-channel-survey.pptx',
    'regressions/relationship-witnesses/pptx-relationships-strict-html-compatibility.pptx',
    'regressions/xsd-comment-extensions/pptx-vendor-design-revision-owners.pptx',
    'regressions/xsd-modify-verifier/pptx-strict-portable-modify-verifier.pptx',
    'regressions/xsd-modify-verifier/pptx-transitional-portable-modify-verifier.pptx',
    'regressions/xsd-vendor-transitions/ms-pptx-guide-attributes.pptx',
  ]);
  run();
  verifyParts('document-default-parts', [out]);
});

test('extended property editions, content types and field diagnostics', () => {
  const { out, run } = packageCheck('extended-properties', [
    'regressions/xsd-shared-properties/pptx-strict-schema-language-reference.pptx',
    'regressions/xsd-shared-properties/pptx-transitional-shared-property-owners.pptx',
  ]);
  run();
  verifyParts('extended-property-parts', ['plan', out]);
  run('probes');
  verifyParts('extended-property-parts', ['verify', out]);
});
