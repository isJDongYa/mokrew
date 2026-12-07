import { CORE_THEME_PALETTES } from './palettes.js';
import { mixHexColors } from './color.js';

export type Theme = keyof typeof CORE_THEME_PALETTES;
export const palettes = {
  dark: {
    ...CORE_THEME_PALETTES.dark, success: '#89b17a', warning: '#d5b06f', danger: '#d27866', info: '#7dcfff',
    surface: '#333333', subtle: '#252525', muted: mixHexColors(CORE_THEME_PALETTES.dark.background, CORE_THEME_PALETTES.dark.text, 0.58) as string,
    shadow: '0 28px 80px rgb(0 0 0 / 0.36)', overlay: 'rgb(0 0 0 / 0.4)',
  },
  light: {
    ...CORE_THEME_PALETTES.light, success: '#1a7f37', warning: '#8a5a00', danger: '#b42318', info: '#0969da',
    surface: '#e2e6eb', subtle: '#f1f3f6', muted: mixHexColors(CORE_THEME_PALETTES.light.background, CORE_THEME_PALETTES.light.text, 0.58) as string,
    shadow: '0 28px 80px rgb(31 41 55 / 0.22)', overlay: 'rgb(0 0 0 / 0.18)',
  },
} as const;

export function themeCss(): string {
  return (['dark', 'light'] as const).map(theme => {
    const selector = theme === 'dark' ? ':root' : ':root[data-theme="light"]';
    const variables = Object.entries(palettes[theme]).map(([name, value]) => '--' + name + ':' + value + ';').join('');
    return selector + '{color-scheme:' + theme + ';' + variables
      + '--line:color-mix(in srgb,var(--text) 16%,transparent);--line-strong:color-mix(in srgb,var(--text) 24%,transparent);'
      + '--muted:color-mix(in srgb,var(--text) 58%,transparent);}';
  }).join('\n');
}
export function editorThemeName(theme: Theme): string { return 'echo-workbench-' + theme }
