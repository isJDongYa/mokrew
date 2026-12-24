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
import { deriveAccentVariant, isDarkPalette, mixHexColors, withAlpha } from './color.js';
import { CORE_THEME_PALETTES } from './palettes.js';
export function getMonacoThemeColors(theme: Theme) {
    const palette = CORE_THEME_PALETTES[theme];
    const darkPalette = isDarkPalette(palette);
    const gutter = mixHexColors(palette.background, palette.bar, darkPalette ? 0.45 : 0.18);
    const guide = mixHexColors(palette.text, palette.background, darkPalette ? 0.78 : 0.68);
    const activeGuide = mixHexColors(palette.hover, palette.text, darkPalette ? 0.18 : 0.24);
    const accentHighlight = mixHexColors(palette.accent, palette.text, darkPalette ? 0.1 : 0.06);
    const selectionBackground = withAlpha(palette.accent, darkPalette ? 0.22 : 0.18);
    const findMatchBackground = withAlpha(palette.accent, darkPalette ? 0.4 : 0.2);
    const findMatchHighlightBackground = withAlpha(accentHighlight, darkPalette ? 0.24 : 0.12);
    const suggestWidgetBackground = mixHexColors(palette.background, palette.bar, darkPalette ? 0.64 : 0.48);
    const hoverWidgetBackground = mixHexColors(palette.background, palette.bar, darkPalette ? 0.72 : 0.48);
    const editorWidgetBackground = mixHexColors(palette.background, palette.bar, darkPalette ? 0.68 : 0.5);
    const insertedAccent = deriveAccentVariant(palette, {
        targetHue: 118,
        saturationShift: darkPalette ? 0.02 : -0.04,
        lightnessShift: darkPalette ? -0.04 : -0.12,
        minimumSaturation: 0.34,
        textMix: darkPalette ? 0.14 : 0.1,
        backgroundMix: darkPalette ? 0.18 : 0.24,
    });
    const removedAccent = deriveAccentVariant(palette, {
        targetHue: 6,
        saturationShift: darkPalette ? 0.14 : 0.02,
        lightnessShift: darkPalette ? 0.12 : -0.04,
        minimumSaturation: darkPalette ? 0.44 : 0.38,
        textMix: darkPalette ? 0.02 : 0.06,
        backgroundMix: darkPalette ? 0.02 : 0.16,
    });
    const bracketAlt = deriveAccentVariant(palette, {
        hueShift: 188,
        saturationShift: 0.06,
        lightnessShift: darkPalette ? 0.08 : -0.04,
        textMix: 0.1,
        backgroundMix: darkPalette ? 0.04 : 0.08,
    });
    return {
        'editor.background': palette.background,
        'editor.foreground': palette.text,
        'editorGutter.background': gutter,
        'editor.lineHighlightBackground': withAlpha(mixHexColors(palette.background, palette.hover, 0.85), darkPalette ? 0.55 : 0.3),
        'editor.selectionBackground': selectionBackground,
        'editor.inactiveSelectionBackground': withAlpha(palette.hover, darkPalette ? 0.72 : 0.45),
        'editor.selectionHighlightBackground': withAlpha(mixHexColors(palette.selected, palette.accent, 0.18), darkPalette ? 0.42 : 0.22),
        'editor.wordHighlightBackground': withAlpha(mixHexColors(palette.hover, palette.accent, 0.14), darkPalette ? 0.28 : 0.16),
        'editor.findMatchBackground': findMatchBackground,
        'editor.findMatchHighlightBackground': findMatchHighlightBackground,
        'editorCursor.foreground': accentHighlight,
        'editorLineNumber.foreground': mixHexColors(palette.text, palette.background, darkPalette ? 0.58 : 0.48),
        'editorLineNumber.activeForeground': palette.text,
        'editorWhitespace.foreground': withAlpha(guide, darkPalette ? 0.56 : 0.34),
        'editorIndentGuide.background1': withAlpha(guide, darkPalette ? 0.7 : 0.48),
        'editorIndentGuide.activeBackground1': withAlpha(activeGuide, darkPalette ? 0.9 : 0.64),
        'editorBracketMatch.background': withAlpha(mixHexColors(palette.selected, palette.accent, 0.12), darkPalette ? 0.34 : 0.2),
        'editorBracketMatch.border': guide,
        'editorBracketHighlight.foreground1': accentHighlight,
        'editorBracketHighlight.foreground2': bracketAlt,
        'editorBracketHighlight.foreground3': mixHexColors(palette.text, palette.accent, darkPalette ? 0.16 : 0.1),
        'editorOverviewRuler.border': palette.background,
        'editorOverviewRuler.findMatchForeground': withAlpha(palette.accent, darkPalette ? 0.88 : 0.62),
        'editorSuggestWidget.background': suggestWidgetBackground,
        'editorSuggestWidget.border': guide,
        'editorSuggestWidget.foreground': palette.text,
        'editorSuggestWidget.selectedBackground': mixHexColors(palette.selected, palette.hover, 0.24),
        'editorHoverWidget.background': hoverWidgetBackground,
        'editorHoverWidget.border': guide,
        'editorWidget.background': editorWidgetBackground,
        'editorWidget.border': guide,
        'diffEditor.background': palette.background,
        'diffEditor.border': guide,
        'diffEditor.diagonalFill': mixHexColors(palette.background, palette.bar, darkPalette ? 0.7 : 0.46),
        'diffEditor.insertedTextBackground': withAlpha(insertedAccent, darkPalette ? 0.18 : 0.12),
        'diffEditor.removedTextBackground': withAlpha(removedAccent, darkPalette ? 0.3 : 0.14),
        'diffEditor.insertedLineBackground': withAlpha(insertedAccent, darkPalette ? 0.18 : 0.12),
        'diffEditorGutter.insertedLineBackground': withAlpha(insertedAccent, darkPalette ? 0.18 : 0.12),
        'diffEditor.removedLineBackground': withAlpha(removedAccent, darkPalette ? 0.3 : 0.14),
        'diffEditorGutter.removedLineBackground': withAlpha(removedAccent, darkPalette ? 0.3 : 0.14),
        'diffEditorOverview.insertedForeground': withAlpha(insertedAccent, darkPalette ? 0.72 : 0.56),
        'diffEditorOverview.removedForeground': withAlpha(removedAccent, darkPalette ? 0.72 : 0.56),
        'scrollbarSlider.background': withAlpha(palette.hover, darkPalette ? 0.72 : 0.46),
        'scrollbarSlider.hoverBackground': withAlpha(palette.selected, darkPalette ? 0.86 : 0.6),
        'scrollbarSlider.activeBackground': withAlpha(mixHexColors(palette.selected, palette.accent, 0.16), darkPalette ? 0.92 : 0.68),
        'minimap.selectionHighlight': withAlpha(palette.selected, darkPalette ? 0.68 : 0.44),
        'minimap.findMatchHighlight': withAlpha(palette.accent, darkPalette ? 0.82 : 0.56),
        'editorLink.activeForeground': bracketAlt,
    };
}
