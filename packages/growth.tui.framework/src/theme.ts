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
import type { Style } from './style.js';

export interface EchoTuiTheme {
  bgPrimary: string;
  bgElevated: string;
  textPrimary: string;
  textMuted: string;
  accent: string;
  danger: string;
  success: string;
}

export type ThemeToken = keyof EchoTuiTheme;

export interface ThemeCapability {
  colorDepth?: 1 | 4 | 8 | 24 | number;
}

export function createTheme(theme: EchoTuiTheme): EchoTuiTheme {
  return { ...theme };
}

export function resolveThemeStyle(
  theme: EchoTuiTheme,
  token: ThemeToken,
  capability: ThemeCapability = {},
  target: 'fg' | 'bg' = 'fg',
): Style {
  const colorDepth = capability.colorDepth ?? 24;
  const color = colorDepth >= 24 ? theme[token] : fallbackColor(token);
  return target === 'bg' ? { bg: color } : { fg: color };
}

function fallbackColor(token: ThemeToken): string {
  switch (token) {
    case 'danger':
      return 'red';
    case 'success':
      return 'green';
    case 'accent':
      return 'cyan';
    case 'textMuted':
      return 'gray';
    case 'bgPrimary':
    case 'bgElevated':
      return 'black';
    case 'textPrimary':
    default:
      return 'white';
  }
}
