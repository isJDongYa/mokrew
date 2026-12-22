import type { Appearance } from '@mokrew/contracts/appearance';

export const systemDark = matchMedia('(prefers-color-scheme: dark)');
export function displayTheme(theme: Appearance['theme']): 'light' | 'dark' {
  return theme === 'system' ? (systemDark.matches ? 'dark' : 'light') : theme;
}
