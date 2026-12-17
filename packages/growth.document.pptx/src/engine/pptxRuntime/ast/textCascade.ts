import { PPTX_DESIGN_FONT_TOKENS } from './masterDesign.js';

type Fields = Readonly<Record<string, unknown>>;
type Layer = { style: Fields; source: string | Fields };

export const pptxThemeFontKeys: Readonly<Record<string, string>> = PPTX_DESIGN_FONT_TOKENS;

const roleNames = ['latin', 'eastAsian', 'complexScript', 'symbol'] as const;
const runMetadata = new Set(['id', 'text', 'math', 'fieldType', 'fieldId', 'break', 'resolvedFontFamily', 'fontRoles']);

// Only combine projected style values. Native syntax, especially omitted, false
// and empty attributes, stays on its owner and is never written from this view.
export function pptxTextCascade(layers: readonly Layer[], fonts: Fields = {}) {
  const values: Record<string, unknown> = {};
  const sources: Record<string, string> = {};
  const roles: Record<string, unknown> = {};
  for (const { style, source } of layers) {
    const origin = (key: string) => typeof source === 'string' ? source : String(source[key] ?? 'paragraph');
    if (style.textPaint !== undefined) {
      // noFill and gradients also supersede a solid color inherited from below.
      delete values.color;
      delete values.transparency;
      delete sources.color;
      delete sources.transparency;
    }
    for (const [key, value] of Object.entries(style)) {
      if (value === undefined || runMetadata.has(key)) continue;
      values[key] = value;
      sources[key] = origin(key);
    }
    const explicit = style.fontRoles as Fields | undefined;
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
    if (primary) {
      values.fontFamily = roles[primary];
      sources.fontFamily = sources['fontRoles.' + primary]!;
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

export function effectivePptxRun(paragraph: Fields, run: Fields, fonts?: Fields) {
  return pptxTextCascade([
    proofDefault,
    { style: (paragraph.defaultRunProperties ?? {}) as Fields, source: (paragraph.defaultRunSources ?? 'paragraph') as Fields | string },
    { style: run, source: 'run' },
  ], fonts);
}
