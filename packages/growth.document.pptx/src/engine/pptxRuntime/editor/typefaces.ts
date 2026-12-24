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
import { isList } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { pptxMatchesTypeface, pptxTypefaceAttribute, pptxTypefaceKey, type PptxTypefaceElement } from '../ast/typefaces.js';
import { retainPptxThemeFormat } from '../presentation/drawingModel.js';

const FONT_FIELDS = new Set(['fontFamily', 'resolvedFontFamily', 'bulletFont']);
const PRESERVE = new Set(['meta', 'placeholderSources', 'sourceAnchor', 'embeddedFonts', 'package', 'relationshipSets']);

function isXmlName(value: unknown) {
  return !!value && typeof value === 'object' && 'namespaceUri' in value && typeof value.namespaceUri === 'string'
    && 'localName' in value && typeof value.localName === 'string';
}

function isTypefaceElement(value: object): value is Required<PptxTypefaceElement> {
  if (!('kind' in value) || value.kind !== 'element' || !('name' in value) || !isXmlName(value.name)
    || !('attributes' in value) || !isList(value.attributes)) return false;
  const attributes: readonly unknown[] = value.attributes;
  return attributes.every(item => !!item && typeof item === 'object' && 'name' in item && isXmlName(item.name)
    && 'value' in item && typeof item.value === 'string');
}

function isTheme(value: object): value is {partPath: string} {
  return 'partPath' in value && typeof value.partPath === 'string' && 'colors' in value && 'fonts' in value;
}

export function replacePptxAstTypefaces(ast: PresentationSnapshot, command: PresentationEdit) {
  const from = command.all === true ? null : pptxTypefaceKey(fontName(command.from));
  const to = fontName(command.to);
  const apply = (family: string) => typeof family === 'string' && family !== to && pptxMatchesTypeface(family, from) ? to : family;
  const { slideIds, slideId, masterPartPath } = command;
  const scoped = slideIds !== undefined || slideId !== undefined || masterPartPath !== undefined;
  const visited = new WeakMap<object, object>();
  // Follow the existing structure and copy just the branches containing renamed fonts.
  function map<T extends object>(value: T, fontMap = false): T {
    if (ArrayBuffer.isView(value)) return value;
    let result = value;
    const replace = (key: string, replacement: string | object) => {
      if (result === value) result = Object.assign(isList(value) ? [] : {}, value);
      Object.defineProperty(result, key, { value: replacement, enumerable: true, writable: true, configurable: true });
    };
    for (const key in value) {
      if (!Object.hasOwn(value, key) || PRESERVE.has(key) || (key === 'source' && 'kind' in value && value.kind !== undefined)) continue;
      if (scoped && (key === 'resolvedFontFamily' || key === 'inheritedListStyles' || key === 'inheritedBoxProperties')) continue;
      const item = value[key];
      const fonts = fontMap || key === 'fonts' || key === 'fontRoles' || key === 'supplementalFonts';
      if (typeof item === 'string' && (fonts || FONT_FIELDS.has(key))) {
        const next = apply(item);
        if (next !== item) replace(key, next);
      } else if (item && typeof item === 'object') {
        const next = (!fonts && visited.get(item)) || map(item, fonts);
        if (next !== item) replace(key, next);
      }
    }
    if (isTypefaceElement(value)) {
      const attribute = pptxTypefaceAttribute(value);
      if (attribute && apply(attribute.value) !== attribute.value) {
        replace('attributes', Object.freeze(value.attributes.map(item => item === attribute
          ? Object.freeze({ ...item, value: to }) : item)));
      }
    }
    if (result !== value) {
      if (isTheme(value) && isTheme(result)) retainPptxThemeFormat(value, result);
      Object.freeze(result);
    }
    if (!fontMap) visited.set(value, result);
    return result;
  }
  if (scoped) {
    if (slideIds === null || command.includeNotes !== undefined && typeof command.includeNotes !== 'boolean') {
      throw new Error('请选择有效的字体替换范围。');
    }
    const ids = slideIds ?? (slideId === undefined ? undefined : [slideId]);
    const deck = ast.presentation;
    if (slideId !== undefined && slideIds !== undefined || ids !== undefined && (!isList(ids) || !ids.length ||
      new Set(ids).size !== ids.length || ids.some(id=>typeof id !== 'string' || !deck.slides.some((s: PresentationSlide)=>s.id===id)))) {
      throw new Error('请选择有效且唯一的幻灯片。');
    }
    if (masterPartPath !== undefined && !deck.masters.some((master: Record<string, unknown>)=>master.partPath===masterPartPath)) throw new Error('未找到指定母版。');
    const selected = deck.slides.filter((s: PresentationSlide)=>(!ids || ids.includes(s.id)) && (masterPartPath === undefined || s.master?.partPath===masterPartPath));
    if (!selected.length || ids && selected.length !== ids.length) throw new Error('选择的页面不属于该母版。');
    const partPaths = new Set<string>(), changedSlides: string[] = [], bodies = { ...ast.textBodiesBySlide };
    const drawings = (list: readonly PresentationDrawing[]): readonly PresentationDrawing[] => {
      const result = list.map(shape=>{
        if (shape.type === 'group' && shape.children) {
          const children = drawings(shape.children);
          return children === shape.children ? shape : Object.freeze({ ...shape,children });
        }
        if (!['shape','table','connector'].includes(shape.type)) return shape;
        const next = map(shape);
        if (next !== shape && (shape.locks?.noTextEdit || shape.locks?.noSelect)) throw new Error('目标文字已锁定 ' + shape.id);
        return next;
      });
      return list.some((s,i)=>s!==result[i]) ? Object.freeze(result) : list;
    };
    const update = <T extends { elements: readonly PresentationDrawing[]; directElements?: readonly PresentationDrawing[]; partPath?: string }>(page: T) => {
      const elements = drawings(page.elements), directElements = page.directElements && drawings(page.directElements);
      if (elements === page.elements && directElements === page.directElements) return page;
      if (page.partPath) partPaths.add(page.partPath);
      return Object.freeze({ ...page,elements,directElements });
    };
    const slides = deck.slides.map((slide: PresentationSlide)=>{
      if (!selected.includes(slide)) return slide;
      const page = update(slide);
      const notes = command.includeNotes && slide.notes?.partPath ? update(slide.notes) : slide.notes;
      if (slide === page && notes === slide.notes) return slide;
      changedSlides.push(slide.id);
      const source = bodies[slide.id];
      if (source) bodies[slide.id] = map(source);
      return notes === page.notes ? page : Object.freeze({ ...page,notes });
    });
    if (!changedSlides.length) return undefined;
    const index = { ...ast.typefacesByPart };
    for (const part of partPaths) {
      const previous = index[part];
      if (previous) index[part] = map(previous, true);
    }
    return { presentation:Object.freeze({ ...deck,slides:Object.freeze(slides) }),textBodiesBySlide:Object.freeze(bodies),
      typefacesByPart:Object.freeze(index), authoredTypefaces:Object.freeze([...new Set(Object.values(index).flat())]),
      command:{kind:command.kind,...(from===null?{all:true}:{from}),to,partPaths:[...partPaths],changedSlides} };
  }
  const next = {
    presentation: map(ast.presentation),
    textInheritance: ast.textInheritance && map(ast.textInheritance),
    textBodiesBySlide: map(ast.textBodiesBySlide),
    shapeStructureEdits: map(ast.shapeStructureEdits),
    authoredTypefaces: map(ast.authoredTypefaces, true),
    typefacesByPart: map(ast.typefacesByPart,true),
  };
  const fields = ['presentation', 'textInheritance', 'textBodiesBySlide', 'shapeStructureEdits',
    'authoredTypefaces', 'typefacesByPart'] as const;
  if (!fields.some(key => ast[key] !== next[key])) return undefined;
  return { ...next, command: { kind: command.kind, ...(from === null ? { all: true } : { from }), to } };
}

function fontName(value: string | undefined) {
  if (typeof value !== 'string' || !value.trim() || value.trim().length > 255 || /[\u0000-\u001f]/u.test(value)) {
    throw new TypeError('PPTX font names must contain 1–255 characters');
  }
  return value.trim();
}
