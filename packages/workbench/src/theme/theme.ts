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
import { CORE_THEME_PALETTES } from './palettes.js';
import { mixHexColors } from './color.js';

export type Theme = keyof typeof CORE_THEME_PALETTES;
export const palettes = {
  dark: {
    ...CORE_THEME_PALETTES.dark, success: '#89b17a', warning: '#d5b06f', danger: '#d27866', info: '#7dcfff',
    focus: CORE_THEME_PALETTES.dark.accent,
    surface: '#333333', subtle: '#252525', muted: mixHexColors(CORE_THEME_PALETTES.dark.background, CORE_THEME_PALETTES.dark.text, 0.58) as string,
    shadow: '0 28px 80px rgb(0 0 0 / 0.36)', overlay: 'rgb(0 0 0 / 0.4)',
  },
  light: {
    ...CORE_THEME_PALETTES.light, success: '#1a7f37', warning: '#8a5a00', danger: '#b42318', info: '#0969da',
    focus: '#a45608',
    surface: '#e2e6eb', subtle: '#f1f3f6', muted: mixHexColors(CORE_THEME_PALETTES.light.background, CORE_THEME_PALETTES.light.text, 0.58) as string,
    shadow: '0 28px 80px rgb(31 41 55 / 0.22)', overlay: 'rgb(0 0 0 / 0.18)',
  },
} as const;

// Mermaid images cannot inherit CSS variables from the Markdown document.
export function markdownPalette(theme: Theme) {
  const { background, bar, text, info, success, danger, accent, focus, surface, subtle } = palettes[theme];
  const light = theme === 'light';
  const code = mixHexColors(background, subtle, .8);
  return {
    heading: mixHexColors(text, light ? '#000000' : '#ffffff', .32),
    secondary: mixHexColors(background, text, .865),
    muted: mixHexColors(background, text, .79),
    rule: mixHexColors(background, text, .115),
    border: mixHexColors(background, text, .158),
    guide: mixHexColors(background, text, .26),
    pin: mixHexColors(focus, accent, .79),
    warm: mixHexColors(text, focus, light ? .53 : .94),
    emphasis: mixHexColors(text, focus, light ? .26 : .84),
    wash: mixHexColors(surface, accent, light ? .094 : .061),
    underline: mixHexColors(background, accent, light ? .34 : .11),
    inline: mixHexColors(text, info, light ? .45 : .62),
    'inline-fill': mixHexColors(surface, info, light ? .044 : .08),
    'table-bg': mixHexColors(background, surface, .6),
    'table-head': mixHexColors(bar, text, light ? .014 : .017),
    'code-bg': code,
    'code-head': mixHexColors(background, code, light ? .5 : .4),
    'syntax-function': mixHexColors(text, info, light ? .74 : .83),
    'syntax-string': mixHexColors(text, success, light ? .65 : .95),
    'syntax-keyword': mixHexColors(text, focus, light ? .62 : .98),
    invalid: mixHexColors(text, danger, .6),
    'diagram-outline': mixHexColors(background, focus, .61),
    'diagram-bg': mixHexColors(surface, accent, light ? .092 : .097),
    selection: mixHexColors(background, accent, light ? .39 : .24),
  };
}

export function themeCss(): string {
  return (['dark', 'light'] as const).map(theme => {
    const selector = theme === 'dark' ? ':root' : ':root[data-theme="light"]';
    const variables = (colors: Record<string, string>, prefix = '') =>
      Object.entries(colors).map(([name, value]) => '--' + prefix + name + ':' + value + ';').join('');
    return selector + '{color-scheme:' + theme + ';' + variables(palettes[theme]) + variables(markdownPalette(theme), 'markdown-')
      + '--line:color-mix(in srgb,var(--text) 16%,transparent);--line-strong:color-mix(in srgb,var(--text) 24%,transparent);'
      + '--muted:color-mix(in srgb,var(--text) 58%,transparent);}';
  }).join('\n');
}
export function editorThemeName(theme: Theme): string { return 'echo-workbench-' + theme }
