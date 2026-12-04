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
export function terminalColor(hex: string, depth: number, background = false): string {
  if (depth < 4) return '';
  const channels = hex.match(/[\da-f]{2}/gi);
  if (!channels || channels.length !== 3) return '';
  const components = channels.map(value => Number.parseInt(value, 16));
  const prefix = background ? 48 : 38;
  if (depth >= 24) return '\x1b[' + prefix + ';2;' + components.join(';') + 'm';
  if (depth >= 8) {
    const [red, green, blue] = components.map(value => Math.round(value / 51));
    return '\x1b[' + prefix + ';5;' + (16 + 36 * red! + 6 * green! + blue!) + 'm';
  }
  const [red, green, blue] = components;
  const mean = (red! + green! + blue!) / 3;
  const bright = Math.max(...components) > 180 ? 60 : 0;
  const primary = (red! >= mean ? 1 : 0) + (green! >= mean ? 2 : 0) + (blue! >= mean ? 4 : 0);
  const index = Math.max(...components) - Math.min(...components) < 22 ? (mean < 128 ? 0 : 7) : primary;
  return '\x1b[' + ((background ? 40 : 30) + index + bright) + 'm';
}
export function editorThemeName(theme: Theme): string { return 'echo-workbench-' + theme }
