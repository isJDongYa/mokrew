// @ts-nocheck
import { pptxMatchesTypeface, pptxTypefaceAttribute, pptxTypefaceKey } from '../ast/typefaces.js';
import { copyPptxThemeProjection } from '../presentation/drawingModel.js';

const FONT_FIELDS = new Set(['fontFamily', 'resolvedFontFamily', 'bulletFont']);
const PRESERVE = new Set(['meta', 'placeholderSources', 'sourceAnchor', 'embeddedFonts', 'package', 'relationshipSets']);

export function replacePptxAstTypefaces(ast, command) {
  const from = command.all === true ? null : pptxTypefaceKey(fontName(command.from));
  const to = fontName(command.to);
  const apply = family => typeof family === 'string' && family !== to && pptxMatchesTypeface(family, from) ? to : family;
  const visited = new WeakMap();
  const map = (value, fontMap = false) => {
    if (fontMap && typeof value === 'string') return apply(value);
    if (!value || typeof value !== 'object' || ArrayBuffer.isView(value)) return value;
    if (!fontMap && visited.has(value)) return visited.get(value);
    let result;
    if (Array.isArray(value)) {
      const items = value.map(item => map(item, fontMap));
      result = items.some((item, index) => item !== value[index]) ? Object.freeze(items) : value;
    } else {
      const nativeAttribute = value.kind === 'element' && pptxTypefaceAttribute(value);
      let changed;
      for (const [key, item] of Object.entries(value)) {
        if (PRESERVE.has(key) || (key === 'source' && value.kind !== undefined)) continue;
        const replacement = FONT_FIELDS.has(key) ? apply(item)
          : map(item, fontMap || key === 'fonts' || key === 'fontRoles' || key === 'supplementalFonts');
        if (replacement !== item) (changed ??= {})[key] = replacement;
      }
      if (nativeAttribute && apply(nativeAttribute.value) !== nativeAttribute.value) {
        (changed ??= {}).attributes = Object.freeze(value.attributes.map(attribute => attribute === nativeAttribute
          ? Object.freeze({ ...attribute, value: to }) : attribute));
      }
      result = !changed ? value : value.colors && value.fonts && value.partPath
        ? copyPptxThemeProjection(value, changed) : Object.freeze({ ...value, ...changed });
    }
    if (!fontMap) visited.set(value, result);
    return result;
  };
  const next = {
    presentation: map(ast.presentation),
    textInheritance: map(ast.textInheritance),
    textBodiesBySlide: map(ast.textBodiesBySlide),
    shapeStructureEdits: map(ast.shapeStructureEdits),
    authoredTypefaces: map(ast.authoredTypefaces, true),
  };
  if (!Object.entries(next).some(([key, value]) => ast[key] !== value)) return undefined;
  return { ...next, command: { kind: command.kind, ...(from === null ? { all: true } : { from }), to } };
}

function fontName(value) {
  if (typeof value !== 'string' || !value.trim() || value.trim().length > 255 || /[\u0000-\u001f]/u.test(value)) {
    throw new TypeError('PPTX font names must contain 1–255 characters');
  }
  return value.trim();
}
