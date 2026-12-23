import type { PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { pptxMatchesTypeface, pptxTypefaceAttribute, pptxTypefaceKey } from '../ast/typefaces.js';
import { copyPptxThemeProjection } from '../presentation/drawingModel.js';

const FONT_FIELDS = new Set(['fontFamily', 'resolvedFontFamily', 'bulletFont']);
const PRESERVE = new Set(['meta', 'placeholderSources', 'sourceAnchor', 'embeddedFonts', 'package', 'relationshipSets']);

export function replacePptxAstTypefaces(ast: PresentationSnapshot, command: PresentationEdit) {
  const from = command.all === true ? null : pptxTypefaceKey(fontName(command.from));
  const to = fontName(command.to);
  const apply = (family: string) => typeof family === 'string' && family !== to && pptxMatchesTypeface(family, from) ? to : family;
  const { slideIds, slideId, masterPartPath } = command;
  const scoped = slideIds !== undefined || slideId !== undefined || masterPartPath !== undefined;
  const visited = new WeakMap();
  const map = (value: Record<string, any>, fontMap = false) : any => {
    if (fontMap && typeof value === 'string') return apply(value);
    if (!value || typeof value !== 'object' || ArrayBuffer.isView(value)) return value;
    if (!fontMap && visited.has(value)) return visited.get(value);
    let result;
    if (Array.isArray(value)) {
      const items = value.map(item => map(item, fontMap));
      result = items.some((item: unknown, index: number) => item !== value[index]) ? Object.freeze(items) : value;
    } else {
      const nativeAttribute = value.kind === 'element' && pptxTypefaceAttribute(value);
      let changed;
      for (const [key, item] of Object.entries(value)) {
        if (PRESERVE.has(key) || (key === 'source' && value.kind !== undefined)) continue;
        if (scoped && (key === 'resolvedFontFamily' || key === 'inheritedListStyles' || key === 'inheritedBoxProperties')) continue;
        const replacement = FONT_FIELDS.has(key) ? apply(item)
          : map(item, fontMap || key === 'fonts' || key === 'fontRoles' || key === 'supplementalFonts');
        if (replacement !== item) (changed ??= {})[key] = replacement;
      }
      if (nativeAttribute && apply(nativeAttribute.value) !== nativeAttribute.value) {
        (changed ??= {}).attributes = Object.freeze(value.attributes.map((attribute: unknown) => attribute === nativeAttribute
          ? Object.freeze({ ...attribute, value: to }) : attribute));
      }
      result = !changed ? value : value.colors && value.fonts && value.partPath
        ? copyPptxThemeProjection(value, changed) : Object.freeze({ ...value, ...changed });
    }
    if (!fontMap) visited.set(value, result);
    return result;
  };
  if (scoped) {
    if (slideIds === null || command.includeNotes !== undefined && typeof command.includeNotes !== 'boolean') {
      throw new Error('请选择有效的字体替换范围。');
    }
    const ids = slideIds ?? (slideId === undefined ? undefined : [slideId]);
    const deck = ast.presentation;
    if (slideId !== undefined && slideIds !== undefined || ids !== undefined && (!Array.isArray(ids) || !ids.length ||
      new Set(ids).size !== ids.length || ids.some(id=>typeof id !== 'string' || !deck.slides.some((s: PresentationSlide)=>s.id===id)))) {
      throw new Error('请选择有效且唯一的幻灯片。');
    }
    if (masterPartPath !== undefined && !deck.masters.some((master: Record<string, unknown>)=>master.partPath===masterPartPath)) throw new Error('未找到指定母版。');
    const selected = deck.slides.filter((s: PresentationSlide)=>(!ids || ids.includes(s.id)) && (masterPartPath === undefined || s.master?.partPath===masterPartPath));
    if (!selected.length || ids && selected.length !== ids.length) throw new Error('选择的页面不属于该母版。');
    const partPaths = new Set(), changedSlides: any[] = [], bodies = { ...ast.textBodiesBySlide };
    const drawings = (list: any[]): readonly any[] => {
      if (!list) return list;
      const result = list.map(shape=>{
        if (shape.type === 'group') {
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
    const update = (page: Record<string, any>) => {
      const elements = drawings(page.elements), directElements = drawings(page.directElements);
      if (elements === page.elements && directElements === page.directElements) return page;
      partPaths.add(page.partPath);
      return Object.freeze({ ...page,elements,directElements });
    };
    const slides = deck.slides.map((slide: PresentationSlide)=>{
      if (!selected.includes(slide)) return slide;
      const page = update(slide);
      const notes = command.includeNotes && slide.notes?.partPath ? update(slide.notes) : slide.notes;
      if (slide === page && notes === slide.notes) return slide;
      changedSlides.push(slide.id);
      if (bodies[slide.id]) bodies[slide.id] = map(bodies[slide.id]);
      return notes === (page as Record<string, any>).notes ? page : Object.freeze({ ...page,notes });
    });
    if (!changedSlides.length) return undefined;
    const index = { ...ast.typefacesByPart };
    for (const part of partPaths) if (index[part as string]) index[part as string] = map(index[part as string],true);
    return { presentation:Object.freeze({ ...deck,slides:Object.freeze(slides) }),textBodiesBySlide:Object.freeze(bodies),
      typefacesByPart:Object.freeze(index), authoredTypefaces:Object.freeze([...new Set(Object.values(index).flat())]),
      command:{kind:command.kind,...(from===null?{all:true}:{from}),to,partPaths:[...partPaths],changedSlides} };
  }
  const next = {
    presentation: map(ast.presentation),
    textInheritance: map(ast.textInheritance),
    textBodiesBySlide: map(ast.textBodiesBySlide),
    shapeStructureEdits: map(ast.shapeStructureEdits),
    authoredTypefaces: map(ast.authoredTypefaces, true),
    typefacesByPart: map(ast.typefacesByPart,true),
  };
  if (!Object.entries(next).some(([key, value]) => ast[key] !== value)) return undefined;
  return { ...next, command: { kind: command.kind, ...(from === null ? { all: true } : { from }), to } };
}

function fontName(value: string) {
  if (typeof value !== 'string' || !value.trim() || value.trim().length > 255 || /[\u0000-\u001f]/u.test(value)) {
    throw new TypeError('PPTX font names must contain 1–255 characters');
  }
  return value.trim();
}
