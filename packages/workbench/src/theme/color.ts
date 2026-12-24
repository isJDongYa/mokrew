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
import { omitUndefined } from '@mokrew/contracts/field-values';
// Theme definitions from mokrew Work.
import type { CORE_THEME_PALETTES } from './palettes.js';

export type ThemePalette = typeof CORE_THEME_PALETTES[keyof typeof CORE_THEME_PALETTES];
type RGB = { red: number; green: number; blue: number };
type HSL = { hue: number; saturation: number; lightness: number };
type HueAdjustment = {
    targetHue?: number;
    hueShift?: number;
    saturationShift?: number;
    lightnessShift?: number;
    minimumSaturation?: number;
};
type AccentOptions = HueAdjustment & {
    textMix?: number;
    hoverMix?: number;
    selectedMix?: number;
    backgroundMix?: number;
};

export function clampUnit(value: number) {
    return Math.min(1, Math.max(0, value));
}
export function normalizeHex(hex: string) {
    const compact = hex.trim().replace('#', '').toLowerCase();
    if (compact.length === 3) {
        return compact.split('').map((segment) => `${segment}${segment}`).join('');
    }
    return compact.slice(0, 6);
}
function hexToRgb(hex: string) {
    const normalized = normalizeHex(hex);
    return {
        red: Number.parseInt(normalized.slice(0, 2), 16),
        green: Number.parseInt(normalized.slice(2, 4), 16),
        blue: Number.parseInt(normalized.slice(4, 6), 16),
    };
}
function toHexChannel(value: number) {
    return Math.round(value).toString(16).padStart(2, '0');
}
function rgbToHex(color: RGB) {
    return `#${toHexChannel(color.red)}${toHexChannel(color.green)}${toHexChannel(color.blue)}`;
}
function rgbToHsl(color: RGB) {
    const red = color.red / 255;
    const green = color.green / 255;
    const blue = color.blue / 255;
    const maxChannel = Math.max(red, green, blue);
    const minChannel = Math.min(red, green, blue);
    const delta = maxChannel - minChannel;
    const lightness = (maxChannel + minChannel) / 2;
    if (delta === 0)
        return { hue: 0, saturation: 0, lightness };
    const saturation = delta / (1 - Math.abs(2 * lightness - 1));
    let hue = 0;
    if (maxChannel === red)
        hue = ((green - blue) / delta) % 6;
    else if (maxChannel === green)
        hue = (blue - red) / delta + 2;
    else
        hue = (red - green) / delta + 4;
    hue *= 60;
    if (hue < 0)
        hue += 360;
    return { hue, saturation, lightness };
}
function hslToRgb(color: HSL) {
    const chroma = (1 - Math.abs(2 * color.lightness - 1)) * color.saturation;
    const hueSection = color.hue / 60;
    const secondary = chroma * (1 - Math.abs((hueSection % 2) - 1));
    let red = 0;
    let green = 0;
    let blue = 0;
    if (hueSection >= 0 && hueSection < 1) {
        red = chroma;
        green = secondary;
    }
    else if (hueSection < 2) {
        red = secondary;
        green = chroma;
    }
    else if (hueSection < 3) {
        green = chroma;
        blue = secondary;
    }
    else if (hueSection < 4) {
        green = secondary;
        blue = chroma;
    }
    else if (hueSection < 5) {
        red = secondary;
        blue = chroma;
    }
    else {
        red = chroma;
        blue = secondary;
    }
    const match = color.lightness - chroma / 2;
    return {
        red: (red + match) * 255,
        green: (green + match) * 255,
        blue: (blue + match) * 255,
    };
}
export function mixHexColors(base: string, overlay: string, overlayWeight: number) {
    const weight = clampUnit(overlayWeight);
    const baseColor = hexToRgb(base);
    const overlayColor = hexToRgb(overlay);
    return rgbToHex({
        red: baseColor.red + (overlayColor.red - baseColor.red) * weight,
        green: baseColor.green + (overlayColor.green - baseColor.green) * weight,
        blue: baseColor.blue + (overlayColor.blue - baseColor.blue) * weight,
    });
}
export function withAlpha(hex: string, alpha: number) {
    return `#${normalizeHex(hex)}${toHexChannel(clampUnit(alpha) * 255)}`;
}
export function withCssAlpha(hex: string, alpha: number) {
    const { red, green, blue } = hexToRgb(hex);
    return `rgba(${red}, ${green}, ${blue}, ${clampUnit(alpha)})`;
}
export function toCssRgbChannels(hex: string) {
    const { red, green, blue } = hexToRgb(hex);
    return `${Math.round(red)} ${Math.round(green)} ${Math.round(blue)}`;
}
function relativeLuminance(hex: string) {
    const { red, green, blue } = hexToRgb(hex);
    const toLinear = (channel: number) => {
        const normalized = channel / 255;
        return normalized <= 0.04045
            ? normalized / 12.92
            : ((normalized + 0.055) / 1.055) ** 2.4;
    };
    return 0.2126 * toLinear(red) + 0.7152 * toLinear(green) + 0.0722 * toLinear(blue);
}
export function isDarkPalette(palette: Pick<ThemePalette, 'background'>) {
    return relativeLuminance(palette.background) < 0.28;
}
function rotateHexHue(hex: string, options: HueAdjustment = {}) {
    const hsl = rgbToHsl(hexToRgb(hex));
    return rgbToHex(hslToRgb({
        hue: options.targetHue ?? (hsl.hue + (options.hueShift ?? 0) + 360) % 360,
        saturation: clampUnit(Math.max(hsl.saturation, options.minimumSaturation ?? 0) +
            (options.saturationShift ?? 0)),
        lightness: clampUnit(hsl.lightness + (options.lightnessShift ?? 0)),
    }));
}
export function deriveAccentVariant(palette: ThemePalette, options: AccentOptions = {}) {
    const darkPalette = isDarkPalette(palette);
    let color = rotateHexHue(palette.accent, omitUndefined({
        targetHue: options.targetHue,
        hueShift: options.hueShift,
        saturationShift: (options.saturationShift ?? 0) + (darkPalette ? 0.02 : -0.02),
        lightnessShift: (options.lightnessShift ?? 0) + (darkPalette ? 0.08 : -0.08),
        minimumSaturation: options.minimumSaturation ?? 0.42,
    }));
    if (options.textMix)
        color = mixHexColors(color, palette.text, options.textMix);
    if (options.hoverMix)
        color = mixHexColors(color, palette.hover, options.hoverMix);
    if (options.selectedMix)
        color = mixHexColors(color, palette.selected, options.selectedMix);
    if (options.backgroundMix) {
        color = mixHexColors(color, palette.background, options.backgroundMix);
    }
    return color;
}
