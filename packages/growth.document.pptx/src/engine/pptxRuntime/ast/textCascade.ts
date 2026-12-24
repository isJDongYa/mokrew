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
import { PPTX_DESIGN_FONT_TOKENS } from './masterDesign.js';
import type { PresentationCharacterStyle as CharacterStyle } from '../presentationTypes.js';

type StringMap = Readonly<Record<string, string | undefined>>;
type Layer = { style: CharacterStyle; source: string | StringMap };

export const pptxThemeFontKeys: Readonly<Record<string, string>> = PPTX_DESIGN_FONT_TOKENS;

const roleNames = ['latin', 'eastAsian', 'complexScript', 'symbol'] as const;
const runMetadata = new Set(['id', 'text', 'math', 'fieldType', 'fieldId', 'break', 'resolvedFontFamily', 'fontRoles']);

// Only combine projected style values. Native syntax, especially omitted, false
// and empty attributes, stays on its owner and is never written from this view.
export function pptxTextCascade(layers: readonly Layer[], fonts: StringMap = {}) {
  const values: { -readonly [K in keyof CharacterStyle]?: CharacterStyle[K] } = {};
  const sources: Record<string, string> = {};
  const roles: Partial<Record<(typeof roleNames)[number],string>> = {};
  for (const { style, source } of layers) {
    const origin = (key: string) => typeof source === 'string' ? source : String(source[key] ?? 'paragraph');
    if (style.textPaint !== undefined) {
      // noFill and gradients also supersede a solid color inherited from below.
      delete values.color;
      delete values.transparency;
      delete sources.color;
      delete sources.transparency;
    }
    const copy = <K extends keyof CharacterStyle>(key:K) => {
      const value = style[key];
      if (value === undefined || runMetadata.has(key)) return;
      values[key] = value;
      sources[key] = origin(key);
    };
    for (const key in style) if (hasStyleProperty(style, key)) copy(key);
    const explicit = style.fontRoles;
    for (const role of roleNames) {
      const family = explicit?.[role] ?? (!explicit && role === 'latin' ? style.fontFamily : undefined);
      if (family === undefined) continue;
      roles[role] = family;
      sources['fontRoles.' + role] = origin(explicit ? 'fontRoles.' + role : 'fontFamily');
    }
  }
  if (Object.keys(roles).length) {
    values.fontRoles = Object.freeze(roles);
    const primary = roleNames.find(role => role !== 'symbol' && roles[role] !== undefined);
    if (primary && roles[primary] !== undefined) {
      values.fontFamily = roles[primary];
      const source = sources['fontRoles.' + primary];
      if (source !== undefined) sources.fontFamily = source;
      const themeKey = pptxThemeFontKeys[String(roles[primary])];
      if (themeKey && typeof fonts[themeKey] === 'string' && fonts[themeKey]) {
        values.resolvedFontFamily = fonts[themeKey];
        sources.resolvedFontFamily = 'theme.' + themeKey;
      }
    }
  }
  return { values: Object.freeze(values), sources: Object.freeze(sources) };
}

// A missing noProof must not mask the explicit value on a paragraph or master.
const proofDefault: Layer = { style: { noProof: false }, source: 'iso-2026-default' };

function hasStyleProperty<T extends object>(style:T, key:string):key is keyof T & string {
  return Object.hasOwn(style,key);
}

export function effectivePptxRun(paragraph: {defaultRunProperties?:CharacterStyle; defaultRunSources?:StringMap | string}, run: CharacterStyle, fonts?: StringMap) {
  return pptxTextCascade([
    proofDefault,
    { style: paragraph.defaultRunProperties ?? {}, source: paragraph.defaultRunSources ?? 'paragraph' },
    { style: run, source: 'run' },
  ], fonts);
}
