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
export type ColorName =
  | 'black'
  | 'red'
  | 'green'
  | 'yellow'
  | 'blue'
  | 'magenta'
  | 'cyan'
  | 'white'
  | 'gray'
  | 'default'
  | string;

export interface Style {
  fg?: ColorName;
  bg?: ColorName;
  bold?: boolean;
  dim?: boolean;
  italic?: boolean;
  underline?: boolean;
  inverse?: boolean;
}

export interface StyleRenderOptions {
  colorDepth?: number;
}

export const DEFAULT_STYLE: Readonly<Style> = Object.freeze({});

export function style(value: Style = {}): Style {
  return { ...value };
}

export function mergeStyle(base: Style = DEFAULT_STYLE, override: Style = DEFAULT_STYLE): Style {
  return {
    ...base,
    ...Object.fromEntries(
      Object.entries({ ...override }).filter(([, value]) => value !== undefined),
    ),
  };
}

export function styleEquals(left: Style = DEFAULT_STYLE, right: Style = DEFAULT_STYLE): boolean {
  return left.fg === right.fg
    && left.bg === right.bg
    && Boolean(left.bold) === Boolean(right.bold)
    && Boolean(left.dim) === Boolean(right.dim)
    && Boolean(left.italic) === Boolean(right.italic)
    && Boolean(left.underline) === Boolean(right.underline)
    && Boolean(left.inverse) === Boolean(right.inverse);
}

const foregroundCodes: Record<string, number> = {
  black: 30,
  red: 31,
  green: 32,
  yellow: 33,
  blue: 34,
  magenta: 35,
  cyan: 36,
  white: 37,
  gray: 90,
  default: 39,
};

const backgroundCodes: Record<string, number> = {
  black: 40,
  red: 41,
  green: 42,
  yellow: 43,
  blue: 44,
  magenta: 45,
  cyan: 46,
  white: 47,
  gray: 100,
  default: 49,
};

export function styleToAnsi(value: Style = DEFAULT_STYLE, options: StyleRenderOptions = {}): string {
  const codes: string[] = [];
  const colorDepth = options.colorDepth ?? 24;

  if (value.bold) codes.push('1');
  if (value.dim) codes.push('2');
  if (value.italic) codes.push('3');
  if (value.underline) codes.push('4');
  if (value.inverse) codes.push('7');
  if (value.fg && foregroundCodes[value.fg] !== undefined) {
    codes.push(String(foregroundCodes[value.fg]));
  } else if (value.fg) {
    const color = colorAnsi(value.fg, 38, colorDepth);
    if (color) codes.push(color);
  }
  if (value.bg && backgroundCodes[value.bg] !== undefined) {
    codes.push(String(backgroundCodes[value.bg]));
  } else if (value.bg) {
    const color = colorAnsi(value.bg, 48, colorDepth);
    if (color) codes.push(color);
  }

  return codes.length > 0 ? `\x1b[${codes.join(';')}m` : '';
}

export function hasAnsiStyle(value: Style = DEFAULT_STYLE, options: StyleRenderOptions = {}): boolean {
  return styleToAnsi(value, options).length > 0;
}

function colorAnsi(value: string, code: 38 | 48, colorDepth: number): string | null {
  const color = parseHexColor(value);
  if (!color) {
    return null;
  }
  if (colorDepth >= 24) {
    return `${code};2;${color.red};${color.green};${color.blue}`;
  }
  if (colorDepth >= 8) {
    return `${code};5;${rgbToAnsi256(color)}`;
  }
  if (colorDepth >= 4) {
    return basicColorAnsi(color, code);
  }
  return null;
}

function parseHexColor(value: string): { red: number; green: number; blue: number } | null {
  const compact = value.trim().replace(/^#/, '');
  const normalized = compact.length === 3
    ? compact.split('').map((channel) => `${channel}${channel}`).join('')
    : compact;
  if (!/^[0-9a-fA-F]{6}$/.test(normalized)) {
    return null;
  }
  return {
    red: Number.parseInt(normalized.slice(0, 2), 16),
    green: Number.parseInt(normalized.slice(2, 4), 16),
    blue: Number.parseInt(normalized.slice(4, 6), 16),
  };
}

function rgbToAnsi256(color: { red: number; green: number; blue: number }): number {
  if (Math.abs(color.red - color.green) < 8 && Math.abs(color.green - color.blue) < 8) {
    if (color.red < 8) return 16;
    if (color.red > 248) return 231;
    return Math.round(((color.red - 8) / 247) * 24) + 232;
  }
  const red = rgbChannelToAnsi6(color.red);
  const green = rgbChannelToAnsi6(color.green);
  const blue = rgbChannelToAnsi6(color.blue);
  return 16 + (36 * red) + (6 * green) + blue;
}

function rgbChannelToAnsi6(value: number): number {
  if (value < 48) return 0;
  if (value < 115) return 1;
  return Math.max(0, Math.min(5, Math.round((value - 55) / 40)));
}

function basicColorAnsi(color: { red: number; green: number; blue: number }, code: 38 | 48): string | null {
  const palette = code === 38
    ? [
        { color: { red: 0, green: 0, blue: 0 }, ansi: 30 },
        { color: { red: 128, green: 0, blue: 0 }, ansi: 31 },
        { color: { red: 0, green: 128, blue: 0 }, ansi: 32 },
        { color: { red: 128, green: 128, blue: 0 }, ansi: 33 },
        { color: { red: 0, green: 0, blue: 128 }, ansi: 34 },
        { color: { red: 128, green: 0, blue: 128 }, ansi: 35 },
        { color: { red: 0, green: 128, blue: 128 }, ansi: 36 },
        { color: { red: 192, green: 192, blue: 192 }, ansi: 37 },
        { color: { red: 128, green: 128, blue: 128 }, ansi: 90 },
        { color: { red: 255, green: 0, blue: 0 }, ansi: 91 },
        { color: { red: 0, green: 255, blue: 0 }, ansi: 92 },
        { color: { red: 255, green: 255, blue: 0 }, ansi: 93 },
        { color: { red: 0, green: 0, blue: 255 }, ansi: 94 },
        { color: { red: 255, green: 0, blue: 255 }, ansi: 95 },
        { color: { red: 0, green: 255, blue: 255 }, ansi: 96 },
        { color: { red: 255, green: 255, blue: 255 }, ansi: 97 },
      ]
    : [
        { color: { red: 0, green: 0, blue: 0 }, ansi: 40 },
        { color: { red: 128, green: 0, blue: 0 }, ansi: 41 },
        { color: { red: 0, green: 128, blue: 0 }, ansi: 42 },
        { color: { red: 128, green: 128, blue: 0 }, ansi: 43 },
        { color: { red: 0, green: 0, blue: 128 }, ansi: 44 },
        { color: { red: 128, green: 0, blue: 128 }, ansi: 45 },
        { color: { red: 0, green: 128, blue: 128 }, ansi: 46 },
        { color: { red: 192, green: 192, blue: 192 }, ansi: 47 },
        { color: { red: 128, green: 128, blue: 128 }, ansi: 100 },
        { color: { red: 255, green: 0, blue: 0 }, ansi: 101 },
        { color: { red: 0, green: 255, blue: 0 }, ansi: 102 },
        { color: { red: 255, green: 255, blue: 0 }, ansi: 103 },
        { color: { red: 0, green: 0, blue: 255 }, ansi: 104 },
        { color: { red: 255, green: 0, blue: 255 }, ansi: 105 },
        { color: { red: 0, green: 255, blue: 255 }, ansi: 106 },
        { color: { red: 255, green: 255, blue: 255 }, ansi: 107 },
      ];
  let best = palette[0];
  let bestDistance = Number.POSITIVE_INFINITY;
  for (const entry of palette) {
    const distance = colorDistance(color, entry.color);
    if (distance < bestDistance) {
      best = entry;
      bestDistance = distance;
    }
  }
  return best ? String(best.ansi) : null;
}

function colorDistance(
  left: { red: number; green: number; blue: number },
  right: { red: number; green: number; blue: number },
): number {
  return ((left.red - right.red) ** 2)
    + ((left.green - right.green) ** 2)
    + ((left.blue - right.blue) ** 2);
}
