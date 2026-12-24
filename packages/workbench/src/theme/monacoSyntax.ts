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
import type { ThemePalette } from './color.js';
import { deriveAccentVariant, isDarkPalette, mixHexColors, normalizeHex } from './color.js';
function toMonacoTokenColor(hex: string) {
    return normalizeHex(hex);
}
export function buildMonacoSyntaxRules(palette: ThemePalette) {
    const darkPalette = isDarkPalette(palette);
    const comment = deriveAccentVariant(palette, {
        targetHue: 122,
        saturationShift: darkPalette ? -0.28 : -0.24,
        lightnessShift: darkPalette ? -0.18 : -0.1,
        minimumSaturation: 0.22,
        textMix: darkPalette ? 0.14 : 0.1,
        backgroundMix: darkPalette ? 0.22 : 0.32,
    });
    const punctuation = mixHexColors(palette.text, palette.background, darkPalette ? 0.34 : 0.24);
    const keyword = deriveAccentVariant(palette, {
        hueShift: -8,
        saturationShift: 0.14,
        lightnessShift: darkPalette ? 0.04 : -0.02,
        textMix: 0.08,
        backgroundMix: darkPalette ? 0.04 : 0.1,
    });
    const operator = deriveAccentVariant(palette, {
        hueShift: 12,
        saturationShift: 0.06,
        lightnessShift: darkPalette ? 0.02 : 0,
        textMix: 0.16,
        backgroundMix: darkPalette ? 0.04 : 0.08,
    });
    const string = deriveAccentVariant(palette, {
        targetHue: 6,
        saturationShift: darkPalette ? 0.08 : 0.04,
        lightnessShift: darkPalette ? -0.06 : -0.14,
        minimumSaturation: 0.48,
        textMix: darkPalette ? 0.04 : 0.02,
        backgroundMix: darkPalette ? 0.12 : 0.14,
    });
    const regexp = deriveAccentVariant(palette, {
        hueShift: 78,
        saturationShift: 0.1,
        lightnessShift: darkPalette ? 0.08 : -0.05,
        textMix: 0.06,
        backgroundMix: darkPalette ? 0.04 : 0.12,
    });
    const number = deriveAccentVariant(palette, {
        hueShift: 42,
        saturationShift: 0.08,
        lightnessShift: darkPalette ? 0.06 : -0.04,
        textMix: 0.08,
        backgroundMix: darkPalette ? 0.03 : 0.1,
    });
    const type = deriveAccentVariant(palette, {
        hueShift: 188,
        saturationShift: 0.06,
        lightnessShift: darkPalette ? 0.08 : -0.04,
        textMix: 0.12,
        backgroundMix: darkPalette ? 0.04 : 0.1,
    });
    const className = deriveAccentVariant(palette, {
        hueShift: 212,
        saturationShift: 0.1,
        lightnessShift: darkPalette ? 0.12 : -0.06,
        textMix: 0.1,
        backgroundMix: darkPalette ? 0.02 : 0.08,
    });
    const functionColor = deriveAccentVariant(palette, {
        hueShift: 18,
        saturationShift: 0.12,
        lightnessShift: darkPalette ? 0.08 : -0.03,
        textMix: 0.12,
        backgroundMix: darkPalette ? 0.02 : 0.06,
    });
    const variable = mixHexColors(palette.text, palette.accent, darkPalette ? 0.14 : 0.1);
    const parameter = mixHexColors(functionColor, palette.text, darkPalette ? 0.24 : 0.18);
    const constant = deriveAccentVariant(palette, {
        hueShift: 148,
        saturationShift: 0.12,
        lightnessShift: darkPalette ? 0.08 : -0.04,
        textMix: 0.06,
        backgroundMix: darkPalette ? 0.03 : 0.09,
    });
    const tag = deriveAccentVariant(palette, {
        hueShift: -32,
        saturationShift: 0.16,
        lightnessShift: darkPalette ? 0.08 : -0.05,
        textMix: 0.08,
        backgroundMix: darkPalette ? 0.02 : 0.08,
    });
    const attribute = deriveAccentVariant(palette, {
        hueShift: 122,
        saturationShift: 0.08,
        lightnessShift: darkPalette ? 0.06 : -0.05,
        textMix: 0.08,
        backgroundMix: darkPalette ? 0.04 : 0.1,
    });
    const property = mixHexColors(type, palette.text, darkPalette ? 0.18 : 0.12);
    const namespace = deriveAccentVariant(palette, {
        hueShift: 248,
        saturationShift: 0.1,
        lightnessShift: darkPalette ? 0.1 : -0.06,
        textMix: 0.08,
        backgroundMix: darkPalette ? 0.03 : 0.08,
    });
    const decorator = deriveAccentVariant(palette, {
        hueShift: 286,
        saturationShift: 0.14,
        lightnessShift: darkPalette ? 0.1 : -0.05,
        textMix: 0.08,
        backgroundMix: darkPalette ? 0.02 : 0.08,
    });
    const invalid = deriveAccentVariant(palette, {
        hueShift: -118,
        saturationShift: 0.18,
        lightnessShift: darkPalette ? 0.02 : -0.12,
        backgroundMix: darkPalette ? 0.02 : 0.06,
    });
    return [
        { token: 'comment', foreground: toMonacoTokenColor(comment), fontStyle: 'italic' },
        { token: 'comment.line', foreground: toMonacoTokenColor(comment), fontStyle: 'italic' },
        { token: 'comment.block', foreground: toMonacoTokenColor(comment), fontStyle: 'italic' },
        { token: 'comment.doc', foreground: toMonacoTokenColor(comment), fontStyle: 'italic' },
        { token: 'comment.documentation', foreground: toMonacoTokenColor(comment), fontStyle: 'italic' },
        { token: 'comment.doc.tag', foreground: toMonacoTokenColor(comment), fontStyle: 'italic' },
        { token: 'comment.doc.keyword', foreground: toMonacoTokenColor(comment), fontStyle: 'italic' },
        { token: 'comment.doc.type', foreground: toMonacoTokenColor(comment), fontStyle: 'italic' },
        { token: 'keyword', foreground: toMonacoTokenColor(keyword) },
        { token: 'keyword.control', foreground: toMonacoTokenColor(keyword) },
        { token: 'storage', foreground: toMonacoTokenColor(keyword) },
        { token: 'operator', foreground: toMonacoTokenColor(operator) },
        { token: 'keyword.operator', foreground: toMonacoTokenColor(operator) },
        { token: 'string', foreground: toMonacoTokenColor(string) },
        { token: 'string.escape', foreground: toMonacoTokenColor(regexp) },
        { token: 'regexp', foreground: toMonacoTokenColor(regexp) },
        { token: 'number', foreground: toMonacoTokenColor(number) },
        { token: 'constant.numeric', foreground: toMonacoTokenColor(number) },
        { token: 'type', foreground: toMonacoTokenColor(type) },
        { token: 'type.identifier', foreground: toMonacoTokenColor(type) },
        { token: 'typeParameter', foreground: toMonacoTokenColor(type) },
        { token: 'class', foreground: toMonacoTokenColor(className) },
        { token: 'class.name', foreground: toMonacoTokenColor(className) },
        { token: 'interface', foreground: toMonacoTokenColor(className) },
        { token: 'enum', foreground: toMonacoTokenColor(className) },
        { token: 'function', foreground: toMonacoTokenColor(functionColor) },
        { token: 'function.declaration', foreground: toMonacoTokenColor(functionColor) },
        { token: 'function.call', foreground: toMonacoTokenColor(functionColor) },
        { token: 'function.defaultLibrary', foreground: toMonacoTokenColor(functionColor) },
        { token: 'method', foreground: toMonacoTokenColor(functionColor) },
        { token: 'method.call', foreground: toMonacoTokenColor(functionColor) },
        { token: 'method.declaration', foreground: toMonacoTokenColor(functionColor) },
        { token: 'method.defaultLibrary', foreground: toMonacoTokenColor(functionColor) },
        { token: 'constructor', foreground: toMonacoTokenColor(functionColor) },
        { token: 'support.function', foreground: toMonacoTokenColor(functionColor) },
        { token: 'entity.name.function', foreground: toMonacoTokenColor(functionColor) },
        { token: 'entity.name.method', foreground: toMonacoTokenColor(functionColor) },
        { token: 'variable', foreground: toMonacoTokenColor(variable) },
        { token: 'variable.defaultLibrary', foreground: toMonacoTokenColor(constant) },
        { token: 'parameter', foreground: toMonacoTokenColor(parameter) },
        { token: 'variable.parameter', foreground: toMonacoTokenColor(parameter) },
        { token: 'constant', foreground: toMonacoTokenColor(constant) },
        { token: 'constant.language', foreground: toMonacoTokenColor(constant) },
        { token: 'tag', foreground: toMonacoTokenColor(tag) },
        { token: 'attribute.name', foreground: toMonacoTokenColor(attribute) },
        { token: 'property', foreground: toMonacoTokenColor(property) },
        { token: 'namespace', foreground: toMonacoTokenColor(namespace) },
        { token: 'decorator', foreground: toMonacoTokenColor(decorator) },
        { token: 'delimiter', foreground: toMonacoTokenColor(punctuation) },
        { token: 'delimiter.bracket', foreground: toMonacoTokenColor(punctuation) },
        { token: 'punctuation', foreground: toMonacoTokenColor(punctuation) },
        { token: 'invalid', foreground: toMonacoTokenColor(invalid) },
    ];
}
