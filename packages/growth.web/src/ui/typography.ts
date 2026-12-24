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
import { tableKeys } from '@mokrew/contracts/field-values';
import type { FontSizeSetting, TypographyPreferences } from '@mokrew/contracts/appearance';

const sizeVariables: Record<FontSizeSetting, string> = {
  uiSize: '--ui-font-size', conversationSize: '--reading-font-size',
  editorSize: '--editor-font-size', terminalSize: '--terminal-font-size',
};

export const readingSizeChanged = 'mokrew-reading-size';

export function installTypography(fonts: TypographyPreferences): void {
  const root = document.documentElement;
  root.dataset.editorFont = fonts.editorFont;
  for (const key of tableKeys(sizeVariables)) {
    root.style.setProperty(sizeVariables[key], fonts[key] + 'px');
  }
}

export function fontFamily(role: 'reading' | 'editor' | 'terminal'): string {
  return getComputedStyle(document.documentElement).getPropertyValue('--' + role + '-font').trim();
}

export async function loadFont(family: string, size: number, weight = 400): Promise<void> {
  await document.fonts.load(`${weight} ${size}px ${family}`, 'A汉').catch(() => {});
}
