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
// Set MOKREW_TEST1_DIR and MOKREW_DOCUMENT_TREE. Pass suite names to focus a run.
import { runInstalledSuites } from './document-suites.mjs';

runInstalledSuites('pptx', /(PPTX-[A-Z0-9]+-|P)(\d{3}(?:\/\d{3})*)\b/gu);
