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
// Theme definitions from mokrew Work.
import type { Theme } from './theme.js';
import { isDarkPalette, withCssAlpha } from './color.js';
import { CORE_THEME_PALETTES, TERMINAL_ANSI_PALETTES } from './palettes.js';
export function getTerminalThemePalette(theme: Theme) {
    const palette = CORE_THEME_PALETTES[theme];
    const darkPalette = isDarkPalette(palette);
    return {
        background: palette.background,
        foreground: palette.text,
        cursor: palette.accent,
        selectionBackground: withCssAlpha(palette.accent, darkPalette ? 0.22 : 0.18),
        ...TERMINAL_ANSI_PALETTES[theme],
    };
}
