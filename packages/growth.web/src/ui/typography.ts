import type { FontSizeSetting, TypographyPreferences } from '@mokrew/contracts/appearance';

const sizeVariables: Record<FontSizeSetting, string> = {
  uiSize: '--ui-font-size', conversationSize: '--reading-font-size',
  editorSize: '--editor-font-size', terminalSize: '--terminal-font-size',
};

export const readingSizeChanged = 'mokrew-reading-size';

export function installTypography(fonts: TypographyPreferences): void {
  const root = document.documentElement;
  root.dataset.editorFont = fonts.editorFont;
  for (const [key, variable] of Object.entries(sizeVariables)) {
    root.style.setProperty(variable, fonts[key as FontSizeSetting] + 'px');
  }
}

export function fontFamily(role: 'reading' | 'editor' | 'terminal'): string {
  return getComputedStyle(document.documentElement).getPropertyValue('--' + role + '-font').trim();
}

export async function loadFont(family: string, size: number, weight = 400): Promise<void> {
  await document.fonts.load(`${weight} ${size}px ${family}`, 'A汉').catch(() => {});
}
