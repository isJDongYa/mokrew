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
import { packageCheck } from './support/package-check.mjs';
import { verifyParts } from './support/verify-parts.mjs';

const { out, run } = packageCheck('chart-pivot', ['pptx-07-tables-and-charts.pptx']);
run();
verifyParts('pivot-parts', [out]);
