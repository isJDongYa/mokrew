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
import { tableKeys } from './field-values.js';
import { obj } from './json-values.js';

export const fontSizeLimits = {
  uiSize: [11, 20],
  conversationSize: [12, 20],
  editorSize: [10, 28],
  terminalSize: [10, 26],
} as const;
export type FontSizeSetting = keyof typeof fontSizeLimits;
const fontSizes = tableKeys(fontSizeLimits);

export interface TypographyPreferences {
  uiSize: number;
  conversationSize: number;
  editorSize: number;
  terminalSize: number;
  editorFont: 'fira' | 'sarasa';
  editorLigatures: boolean;
}

export interface Appearance extends TypographyPreferences {
  theme: 'dark' | 'light' | 'system';
  language: string;
  editorModes?: EditorModes;
}

const editorFormats = ['markdown', 'svg', 'docx', 'xlsx', 'pptx', 'pdf'] as const;
export type EditorFormat = typeof editorFormats[number];
export type EditorMode = 'read' | 'edit';
type EditorModes = Partial<Record<EditorFormat, EditorMode>>;

export function readEditorModes(value: unknown): EditorModes {
  const values = obj(value);
  const result: EditorModes = {};
  for (const format of editorFormats) {
    const mode = values[format];
    if (mode === 'read' || mode === 'edit') result[format] = mode;
  }
  return result;
}

export const defaultTypography: TypographyPreferences = {
  uiSize: 13, conversationSize: 13, editorSize: 14, terminalSize: 13, editorFont: 'fira', editorLigatures: true,
};
export const defaultAppearance = { theme: 'dark', language: 'zh-CN', ...defaultTypography } satisfies Appearance;

function isTheme(value: unknown): value is Appearance['theme'] {
  return value === 'dark' || value === 'light' || value === 'system';
}

function validSize(key: FontSizeSetting, value: unknown): value is number {
  const [min, max] = fontSizeLimits[key];
  return typeof value === 'number' && Number.isInteger(value) && value >= min && value <= max;
}

export function readTypography(value: unknown, fallback = defaultTypography): TypographyPreferences {
  const values = obj(value);
  const result = { ...fallback };
  for (const key of fontSizes) {
    const size = values[key];
    if (validSize(key, size)) result[key] = size;
  }
  if (values.editorFont === 'fira' || values.editorFont === 'sarasa') result.editorFont = values.editorFont;
  if (typeof values.editorLigatures === 'boolean') result.editorLigatures = values.editorLigatures;
  return result;
}

export function readAppearance(settings: unknown, fallback: Appearance = defaultAppearance): Appearance {
  const values = obj(obj(obj(settings).runtime).appearance);
  return {
    ...readTypography(values, fallback),
    theme: isTheme(values.theme) ? values.theme : fallback.theme,
    language: typeof values.language === 'string' ? values.language : fallback.language,
  };
}

export function appearancePatch(value: unknown): Partial<Appearance> {
  const patch = obj(value);
  if (!value || Array.isArray(value) || typeof value !== 'object') throw new Error('界面设置无效');
  const { theme, language, editorFont, editorLigatures } = patch;
  const result: Partial<Appearance> = {};
  if (theme !== undefined) {
    if (!isTheme(theme)) throw new Error('主题无效');
    result.theme = theme;
  }
  if (language !== undefined) {
    if (typeof language !== 'string' || !/^[a-z]{2,8}(?:-[a-z0-9]{1,8})*$/i.test(language)) throw new Error('语言无效');
    result.language = language;
  }
  for (const key of fontSizes) {
    const size = patch[key];
    if (size === undefined) continue;
    if (!validSize(key, size)) throw new Error('字号无效');
    result[key] = size;
  }
  if (editorFont !== undefined) {
    if (editorFont !== 'fira' && editorFont !== 'sarasa') throw new Error('编辑器字体无效');
    result.editorFont = editorFont;
  }
  if (editorLigatures !== undefined) {
    if (typeof editorLigatures !== 'boolean') throw new Error('编程连字设置无效');
    result.editorLigatures = editorLigatures;
  }
  if (patch.editorModes !== undefined) result.editorModes = readEditorModes(patch.editorModes);
  return result;
}
