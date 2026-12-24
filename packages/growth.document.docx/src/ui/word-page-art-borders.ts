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
import { isWordArtBorder } from '@mokrew/docx-shared/word-art-borders';

const archiveName = new Map([['palmsColor', 'palmsColo'], ['waveline', 'waveLine']]);

export function predefinedWordPageBorder(style: string, position: string): string {
  if (!isWordArtBorder(style)) return '';
  return '/office-art-borders/' + (archiveName.get(style) ?? style) + '_' + position + '.png';
}
