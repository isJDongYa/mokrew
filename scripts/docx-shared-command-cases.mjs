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
export const sharedCommandFixtures = ['docx-83-joint-shift-handover.docx'];
export const selectedText = 'Pilot valve';
export const fullText = 'Pilot valve passed standby check.';
export const wordFormatCommand = (paragraphId, format) => ({
  kind: 'word.setRunFormat', paragraphId, startOffset: 0, endOffset: selectedText.length, format,
});
