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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { isDeepStrictEqual } from 'node:util';
import { effectivePptxRun } from '../ast/textCascade.js';

import type { PresentationDrawing, PresentationEdit, PresentationSnapshot, TextStyle, TextSettings } from '../presentationTypes.js';

const typography = ['fontFamily','fontSize','bold','italic','color'] as const;
const paragraphKeys = ['alignment','lineSpacing','marginLeft','marginRight','indent'] as const;
const properties = [...typography,...paragraphKeys] as const;
type StyleKey = typeof properties[number];
type StyleValues = Pick<TextStyle,typeof typography[number]> & Pick<TextSettings,typeof paragraphKeys[number]>;
type Target = {slideId: string; shapeId:string};
type RunStyle = {effective:StyleValues; direct:StyleValues; sources:Partial<Record<StyleKey,string>>};
type Candidate = Target & RunStyle & {source:PresentationDrawing['placeholderSources']; mixed:StyleKey[]};
export type StyleOptions = {
  sectionId?:string; masterPartPath?:string; slideId?:string; shapeId?:string; page?:number;
  style?:StyleValues; role?:string; action?:string; exceptions?:readonly Target[]; includeHidden?:boolean;
};

function pick<T extends object,K extends keyof T>(source: T, keys: readonly K[]) {
  const values: Partial<Pick<T,K>> = {};
  for (const key of keys) if (source[key] !== undefined) values[key] = source[key];
  return values;
}
function typographyValues(values: ReturnType<typeof effectivePptxRun>['values']): StyleValues {
  const {fontFamily, fontSize, bold, italic, color} = values;
  return pick({
    ...optionalField('fontFamily', typeof fontFamily === 'string' ? fontFamily : undefined),
    ...optionalField('fontSize', typeof fontSize === 'number' ? fontSize : undefined),
    ...optionalField('bold', typeof bold === 'boolean' ? bold : undefined),
    ...optionalField('italic', typeof italic === 'boolean' ? italic : undefined),
    ...optionalField('color', typeof color === 'string' ? color : undefined),
  },typography);
}
function isStyleKey(key:string): key is StyleKey {
  return properties.some(name => name === key);
}
const runDefaults: Pick<TextStyle,typeof typography[number]> = {};
const paragraphDefaults: Pick<TextSettings,typeof paragraphKeys[number]> = {};
function roleOf(shape: PresentationDrawing) {
  const type = shape.placeholder?.type;
  if (type === 'title' || type === 'ctrTitle') return 'title';
  if (type === 'subTitle') return 'subtitle';
  if (type === 'body' || type === 'obj') return 'body';
  if (!shape.placeholder && shape.type === 'shape') return 'text-box';
  return undefined;
}

// Return only ordinary editor commands. Suggestions based on the majority are
// read-only. A repair requires an explicit rule, and never changes the theme.
export function stylePlan(presentation: PresentationSnapshot['presentation'], options: StyleOptions) {
  const { sectionId, masterPartPath, slideId, shapeId, style, exceptions = [] } = options;
  const role = options.action === 'title-styles' ? 'title' : options.role;
  if (!role || !['title','subtitle','body','text-box'].includes(role)) throw new Error('需要指定样式检查角色。');
  if (style !== undefined && (!style || typeof style !== 'object' || !Object.keys(style).length ||
    Object.keys(style).some(k => !isStyleKey(k)))) throw new Error('请指定可批量应用的文字或段落样式。');
  const section = sectionId === undefined ? undefined : presentation.sections.filter(s => s.id === sectionId);
  if (section && section.length !== 1) throw new Error('分节不存在或身份冲突。');
  if (masterPartPath !== undefined && presentation.masters.filter(m=>m.partPath === masterPartPath).length !== 1) {
    throw new Error('母版不存在或身份冲突。');
  }
  const selected = options.page === undefined ? undefined : presentation.slides[options.page - 1];
  if (options.page !== undefined && (!Number.isSafeInteger(options.page) || !selected || slideId && selected.id !== slideId)) {
    throw new Error('幻灯片页码与 ID 不匹配。');
  }
  const pageId = selected?.id ?? slideId;
  if (pageId !== undefined && presentation.slides.filter(s => s.id === pageId).length !== 1 ||
    shapeId !== undefined && pageId === undefined) throw new Error('请使用唯一的幻灯片和对象 ID。');
  if (options.exceptions !== undefined && !isList(options.exceptions) || exceptions.length > 500 || exceptions.some(e => !e ||
    typeof e.slideId !== 'string' || typeof e.shapeId !== 'string')) throw new Error('例外项需要幻灯片和对象 ID。');
  const exempt = new Set(exceptions.map(e => JSON.stringify([e.slideId,e.shapeId])));
  const candidates: Candidate[] = [], skipped: {slideId:string;shapeId?:string;reason:string;fields?:StyleKey[]}[] = [], commands: PresentationEdit[] = [];
  const counts = new Map<string, number>();
  for (const slide of presentation.slides) {
    if (section && !section[0]?.slideIds.includes(slide.id) || pageId !== undefined && slide.id !== pageId ||
      masterPartPath !== undefined && slide.master?.partPath !== masterPartPath) continue;
    const eligible = slide.elements.filter(s => roleOf(s) === role && (shapeId === undefined || s.id === shapeId));
    if (shapeId !== undefined && eligible.length !== 1) throw new Error('样式目标与对象角色不匹配。');
    if (role === 'title' && eligible.length !== 1) { skipped.push({ slideId: slide.id, reason: 'no-unique-title' }); continue }
    for (const shape of eligible) {
      const target = { slideId:slide.id, shapeId:shape.id };
      const excluded = exempt.has(JSON.stringify([slide.id,shape.id])) ? 'exception'
        : slide.hidden && !options.includeHidden || shape.hidden ? 'hidden'
        : shape.locks?.noSelect || shape.locks?.noTextEdit ? 'locked'
        : shape.decorative ? 'decorative' : undefined;
      if (excluded) { skipped.push({...target,reason:excluded}); continue }
      const paragraphs = shape.textBody?.paragraphs ?? [];
      const source = slide.directElements?.find(s => s.id === shape.id);
      const styles:RunStyle[] = [];
      let restricted = false;
      for (const [index,p] of paragraphs.entries()) {
        for (const [i,run] of (p.runs ?? []).entries()) {
          if (('field' in run && run.field) || run.fieldId || run.fieldType || run.math || run.hyperlink || ('clickAction' in run && run.clickAction)) restricted = true;
          if (!run.text) continue;
          const authored = source?.textBody?.paragraphs?.[index];
          const cascade = effectivePptxRun(p,run,slide.theme?.fonts);
          const effective = { ...typographyValues(cascade.values), ...pick(p,paragraphKeys) };
          styles.push({ effective, sources:pick(cascade.sources,typography),
            direct:{ ...pick(authored?.runs?.[i] ?? runDefaults,typography), ...pick(authored ?? paragraphDefaults,paragraphKeys) } });
        }
      }
      if (!styles[0] || restricted) { skipped.push({...target, reason:!styles.length ? 'empty' : 'rich-'+role}); continue }
      const first = styles[0];
      // A local emphasis is not a template error. Limit repairs to uniform
      // fields and leave mixed properties on individual runs untouched.
      const mixed = properties.filter(k => styles.some(s=>!isDeepStrictEqual(first.effective[k],s.effective[k])));
      if (mixed.length && (!style || Object.keys(style).some(k=>isStyleKey(k) && mixed.includes(k)))) {
        skipped.push({...target,reason:'mixed-style',fields:mixed}); continue;
      }
      const key = JSON.stringify(first.effective);
      counts.set(key,(counts.get(key) ?? 0)+1);
      candidates.push({...target,...first,source:shape.placeholderSources,mixed});
    }
  }
  const ordered = [...counts].sort((a,b)=>b[1]-a[1]);
  const consensus = ordered[0] && ordered[0][1] > candidates.length / 2 ? candidates.find(item => JSON.stringify(item.effective) === ordered[0]?.[0])?.effective : undefined;
  const expected = style ?? consensus, deviations: (Candidate & {different:StyleKey[]})[] = [];
  if (expected) for (const item of candidates) {
    const different = Object.keys(expected).filter(isStyleKey).filter(k=>!isDeepStrictEqual(item.effective[k],expected[k]));
    if (!different.length) continue;
    deviations.push({...item,different});
    if (!style) continue;
    const target = {slideId:item.slideId,shapeId:item.shapeId};
    const text = pick(style,typography.filter(k=>different.includes(k)));
    const paragraph = pick(style,paragraphKeys.filter(k=>different.includes(k)));
    if (Object.keys(text).length) commands.push({kind:'presentation.formatTextRange',...target,style:text});
    if (Object.keys(paragraph).length) commands.push({kind:'presentation.setParagraphProperties',...target,properties:paragraph});
  }
  return { commands, role, expected, source:style ? 'explicit' : consensus ? 'majority' : 'no-consensus',
    sectionId, masterPartPath, pageId, shapeId, deviations, skipped, evaluated:candidates.length, changesTheme:false };
}
