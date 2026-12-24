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
// Word theme modifiers keep a byte fraction of the original lightness.
// Work in six 255-unit hue sectors. Keeping the integer steps here makes
// palette previews and parsed document colors agree across save and reopen.
const unit = 255;
const scale = 6 * unit;
function byte(value?: string) {
  return value && /^[0-9a-f]{2}$/iu.test(value) ? parseInt(value,16) : undefined;
}

export function wordThemeTone(rgb: string, tint?: string, shade?: string): string {
  const darken = byte(shade);
  const ratio = darken ?? byte(tint);
  if (ratio === undefined || ratio === unit) return rgb;
  const channels = [0,2,4].map(i => parseInt(rgb.slice(i,i+2),16));
  const low = Math.min(...channels), high = Math.max(...channels);
  const span = high - low;
  const light = 3 * (high + low);
  const target = Math.floor((darken !== undefined ? light * ratio : scale * unit - (scale-light) * ratio) / unit);
  const saturation = span ? Math.floor(span * scale / Math.min(low+high, 2*unit-low-high)) : 0;
  const product = Math.floor(target * saturation / scale);
  const top = target + (2*target <= scale ? product : saturation-product);
  const bottom = 2*target - top;
  return channels.map(value => {
    const position = span ? Math.floor((value-low) * unit / span) : 0;
    const adjusted = bottom + Math.floor((top-bottom) * position / unit);
    return Math.floor(adjusted / 6).toString(16).padStart(2,'0');
  }).join('').toUpperCase();
}

const wordSlotNames: Record<string, string> = {
  dark1:'dk1', light1:'lt1', dark2:'dk2', light2:'lt2',
  text1:'dk1', background1:'lt1', text2:'dk2', background2:'lt2',
  hyperlink:'hlink', followedHyperlink:'folHlink',
};

export function wordThemeSlotName(token: string): string {
  return Object.hasOwn(wordSlotNames,token) ? wordSlotNames[token] ?? token : token;
}

export type WordThemeColors = {
  authored: boolean;
  palette: Readonly<Record<string,unknown>>;
  mappings: Readonly<Record<string,unknown>>;
};

// A document without a theme must keep its explicit fallback colors. A
// mapped role is resolved once, before tint or shade changes its lightness.
export function resolveWordThemeColor(theme: WordThemeColors | undefined, token: string | undefined, tint?: string, shade?: string) {
  if (!token || token === 'none' || !theme?.authored) return;
  const mapped = theme.mappings[token];
  const name = wordThemeSlotName(typeof mapped === 'string' ? mapped : token);
  const value = theme.palette[name];
  if (typeof value !== 'string' || !/^[0-9a-f]{6}$/iu.test(value)) return;
  return wordThemeTone(value, tint, shade);
}
