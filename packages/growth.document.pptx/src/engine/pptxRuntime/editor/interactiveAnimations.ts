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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type {
  PresentationDrawing, PresentationEdit, PresentationNamespaces, PresentationSlide,
  PresentationSnapshot,
} from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { isDeepStrictEqual } from 'node:util';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { capturePptxTiming } from '../ast/timingModel.js';
import { optionalAnimationFields } from '../presentation/animationSettings.js';
import { PPTX_EDITABLE_ANIMATIONS } from '../presentation/editorConstants.js';
import { attribute, descendants, firstChildInNamespace } from '../presentation/editorXmlSupport.js';
import { applyPptxMediaTiming, applyPptxTimingTreeEdit } from './timingTree.js';

const prefix = 'presentation.';
const actionByCommand = Object.freeze({
  [prefix + 'addAnimation']: 'insert',
  [prefix + 'updateAnimation']: 'property',
  [prefix + 'moveAnimation']: 'move',
  [prefix + 'removeAnimation']: 'delete',
});

function timingContext(ast: PresentationSnapshot, slide: PresentationSlide) {
  const profile = ast.source.conformance === 'strict'
    ? { presentationml: OOXML_NAMESPACE.strictPresentationml, drawingml: OOXML_NAMESPACE.strictDrawingml }
    : { presentationml: OOXML_NAMESPACE.presentationml, drawingml: OOXML_NAMESPACE.drawingml };
  const slideName = ooxmlName(slide.timingPrefix ?? 'p', 'sld', profile.presentationml);
  const slideRoot = cloneOoxmlNode(ooxmlElement(slideName, [...slide.timingAttributes ?? []], slide.timing ? [slide.timing] : []));
  return { inspection: { profile }, slideRoot };
}

function projectTiming(slideRoot: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'presentationml'>, timing: OoxmlXmlElement | undefined) {
  const [projected] = processMarkupCompatibility({ kind: 'document', children: [slideRoot] }, SUPPORTED_PPTX_NAMESPACES).children;
  const effectiveTiming = firstChildInNamespace(projected?.kind === 'element' ? projected : undefined, 'timing', profile.presentationml);
  return capturePptxTiming(timing, effectiveTiming);
}

export function withPptxMediaTiming<T extends { ast: PresentationSnapshot }>(result: T, slideId: string, shapeId: string, previous?: PresentationDrawing['playback']) {
  const { ast } = result;
  const slides = [...ast.presentation.slides];
  const index = slides.findIndex(item => item.id === slideId);
  const slide = slides[index];
  if (!slide) throw new Error('Missing PPTX slide: ' + slideId);
  const context = timingContext(ast, slide);
  const { slideRoot, inspection: { profile } } = context;
  const shape = findShape(slide.elements, shapeId);
  if (!shape) throw new Error('PPTX media shape was not found: ' + shapeId);
  applyPptxMediaTiming(context, shape, previous);
  return publishTiming(result,slides,index,slideRoot,profile);
}

// Match unchanged paragraph prefixes and suffixes. Newly inserted leading
// paragraphs must not acquire the explicit effects of the old first line.
export function shiftParagraphTiming<T extends {
  ast: PresentationSnapshot; changed: boolean; changedNodeIds: readonly string[];
  structuralChanges?: readonly { kind: string }[];
}>(before: PresentationSnapshot, result: T, command: PresentationEdit) {
  if (!result?.changed || !command.slideId || !command.shapeId) return result;
  const old=before.presentation.slides.find((s: PresentationSlide)=>s.id===command.slideId);
  const builds=old?.animations.filter(a=>a.targetShapeId===command.shapeId) ?? [];
  const dynamic=builds.some(a=>a.paragraphBuild==='p' && a.presetClass==='entr' && a.trigger==='onClick' && a.paragraphStart===undefined);
  if(!dynamic && !builds.some(a=>a.paragraphStart!==undefined))return result;
  const {ast}=result;
  const slides=ast.presentation.slides;
  const index=slides.findIndex((s: PresentationSlide)=>s.id===command.slideId);
  const slide=slides[index];
  if(!old || !slide || slide.timing!==old.timing) return result;
  const paragraphs=(s: PresentationSlide)=>findShape(s.elements,command.shapeId)?.textBody?.paragraphs;
  const a=paragraphs(old),b=paragraphs(slide);
  if(!a || !b || a.length===b.length) return result;
  const delta=b.length-a.length;
  let start=0,last=a.length;
  while(start<a.length && start<b.length && a[start]?.text===b[start]?.text) start++;
  while(last>start && last+delta>start && a[last-1]?.text===b[last-1+delta]?.text) last--;
  if(!dynamic && last===a.length)return result;
  const {inspection:{profile},slideRoot}=timingContext(ast,slide);
  const ns=profile.presentationml;
  let changed=dynamic;
  for(const target of descendants(slideRoot,'spTgt')) {
    if(target.name.namespaceUri!==ns || attribute(target,'spid')!==command.shapeId)continue;
    const range=firstChildInNamespace(firstChildInNamespace(target,'txEl',ns),'pRg',ns);
    if(!range)continue;
    const from=Number(attribute(range,'st')),to=Number(attribute(range,'end'));
    if(!Number.isSafeInteger(from)||!Number.isSafeInteger(to)||from<0||to<from||to>=a.length||to<last)continue;
    const lower=from>=last?from+delta:from;
    if(lower<0 || lower>to+delta)continue;
    setOoxmlAttribute(range,ooxmlName('','st',''),String(lower));
    setOoxmlAttribute(range,ooxmlName('','end',''),String(to+delta));
    changed=true;
  }
  if (!changed)return result;
  const id='pptx:slide:'+command.slideId;
  return publishTiming({...result,
    changedNodeIds:Object.freeze([...new Set([...result.changedNodeIds,id])]),
    structuralChanges:Object.freeze([...result.structuralChanges ?? [],Object.freeze({kind:'property',nodeId:id,property:'paragraphTiming'})]),
    inverse:Object.freeze({kind:'pptx.internal.restore',commandKind:command.kind}),
  },[...slides],index,slideRoot,profile);
}

function publishTiming<T extends { ast: PresentationSnapshot }>(result: T,slides: PresentationSlide[],index: number,slideRoot: OoxmlXmlElement,profile: Pick<PresentationNamespaces, 'presentationml'>) {
  const {ast}=result, slide=slides[index];
  if (!slide) throw new Error('Missing PPTX slide for timing');
  const timing = firstChildInNamespace(slideRoot, 'timing', profile.presentationml);
  slides[index] = Object.freeze({ ...slide, ...projectTiming(slideRoot, profile, timing), meta: dirtyNodeMeta(slide.meta) });
  const id = `pptx:slide:${slide.id}`;
  const fields = Object.freeze([...new Set([...(ast.dirtyFields[id] ?? []), 'animations'])]);
  return Object.freeze({
    ...result,
    ast: Object.freeze({
      ...ast,
      presentation: Object.freeze({ ...ast.presentation, slides: Object.freeze(slides) }),
      dirtyFields: Object.freeze({ ...ast.dirtyFields, [id]: fields }),
    }),
  });
}

export function editPptxAstAnimation(ast: PresentationSnapshot, command: PresentationEdit) {
  const action = actionByCommand[command.kind];
  if (!action) return undefined;
  const slideIndex = ast.presentation.slides.findIndex((item: PresentationSlide) => item.id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const before = slide.animations;
  const beforeIndex = before.findIndex(item => item.id === command.animationId);
  const previous = before[beforeIndex];
  if (action !== 'insert' && !previous) throw new Error(`PPTX animation was not found: ${command.animationId}`);
  if (action === 'move' && command.position === beforeIndex) return noChange(ast);

  const { inspection: { profile }, slideRoot } = timingContext(ast, slide);
  const requireShape = (id: string, purpose = 'shape') => {
    const found = findShape(slide.elements, id);
    if (!found) throw new Error(`PPTX ${purpose} was not found: ${id}`);
    return found;
  };
  const context = {
    inspection: { profile },
    slideRoot,
    requireShape,
    hasTextShape: (id: string) => !!requireShape(id).textBody,
    textOf: (id: string) => requireShape(id).text,
    requireMediaBookmark(shapeId: string, name: string) {
      const media = requireShape(shapeId);
      if (!['audio', 'video'].includes(media.type)) throw new TypeError('PPTX media playback target is not audio or video');
      if (!media.mediaBookmarks?.some(item => item.name === name)) throw new Error(`PPTX media bookmark was not found: ${name}`);
    },
  };
  applyPptxTimingTreeEdit(context, command, previous);
  const timing = firstChildInNamespace(slideRoot, 'timing', profile.presentationml);
  if (isDeepStrictEqual(slide.timing, timing)) return noChange(ast);
  const updatedTiming = projectTiming(slideRoot, profile, timing);
  const { animations } = updatedTiming;
  const known = new Set(before.map(item => item.id));
  const animation = action === 'insert' ? animations.find(item => !known.has(item.id))
    : animations.find(item => item.id === command.animationId);
  const animationId = animation?.id ?? previous?.id;
  if (!animationId) throw new Error('PPTX timing edit produced no animation identity');
  const afterIndex = animations.findIndex(item => item.id === animationId);
  if ((action === 'delete' && afterIndex >= 0) || (action === 'move' && afterIndex !== command.position)) {
    throw new Error(`PPTX timing edit could not preserve the active time-node structure: ${animationId}`);
  }
  // A native pRg may be one authored click. Only an explicit paragraph
  // build edit or an exactly reconstructed series authorizes expansion.
  const bounded = new Set(slide.paragraphClickIds?.filter((id: string) => known.has(id)));
  if (animation?.paragraphBuild !== 'p' || animation.paragraphEnd === undefined || animation.paragraphStart === undefined || animation.paragraphEnd <= animation.paragraphStart) {
    bounded.delete(animationId);
  } else if (command.paragraphBuild === 'p' && Number.isInteger(command.paragraphStart) && Number.isInteger(command.paragraphEnd) &&
      (action === 'insert' || previous?.paragraphBuild !== 'p' ||
       previous.paragraphStart !== animation.paragraphStart || previous.paragraphEnd !== animation.paragraphEnd)) {
    bounded.add(animationId);
  }
  const slideNodeId = `pptx:slide:${slide.id}`;
  const nodeId = `pptx:animation:${slide.id}:${animationId}`;
  const structuralChange = changeDetails(action, nodeId, slideNodeId, beforeIndex, afterIndex, previous, animation);
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...slide, ...updatedTiming,
    ...(bounded.size || slide.paragraphClickIds ? { paragraphClickIds: Object.freeze([...bounded]) } : {}),
    meta: dirtyNodeMeta(slide.meta),
  });
  const meta = dirtyNodeMeta(ast.meta);
  const dirtyFields = new Set(ast.dirtyFields[slideNodeId] ?? []);
  dirtyFields.add('animations');
  const changedNodeIds = Object.freeze([slideNodeId, nodeId]);
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta,
      presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      dirtyFields: Object.freeze({ ...ast.dirtyFields, [slideNodeId]: Object.freeze([...dirtyFields]) }),
    }),
    changed: true,
    changedParts: Object.freeze([slide.partPath]),
    changedNodeIds,
    structuralChanges: Object.freeze([Object.freeze(structuralChange)]),
    inverse: Object.freeze(inverseEdit(command, animationId, previous, beforeIndex)),
  });
}

function findShape(elements: readonly PresentationDrawing[], id: string | undefined): PresentationDrawing | undefined {
  for (const element of elements) {
    if (element.id === id) return element;
    const child = findShape(element.children ?? [], id);
    if (child) return child;
  }
  return undefined;
}

function changeDetails(action: string, nodeId: string, slideNodeId: string, beforeIndex: number, afterIndex: number, before: unknown, after: unknown) {
  if (action === 'move') return { kind: 'move', nodeId, before: beforeIndex, after: afterIndex };
  if (action === 'property') return { kind: 'property', nodeId, property: 'timing', before, after };
  return { kind: action, nodeId, parentNodeId: slideNodeId + ':animations', position: action === 'insert' ? afterIndex : beforeIndex };
}

function inverseEdit(command: PresentationEdit, animationId: string, before: import('../ast/timingModel.js').ProjectedAnimation | undefined, position: number) {
  const slideId = command.slideId;
  if (command.kind === 'presentation.addAnimation') return { kind: 'presentation.removeAnimation', ...optionalField('slideId', slideId), animationId };
  if (!before) throw new Error('Missing PPTX animation for undo');
  switch (command.kind) {
    case 'presentation.moveAnimation':
      return { kind: command.kind, ...optionalField('slideId', slideId), animationId, position };
    case 'presentation.updateAnimation':
      if(command.preset!==undefined||command.presetSubtype!==undefined) {
        return {kind:'pptx.internal.restore',commandKind:command.kind};
      }
      return {
        kind: command.kind, ...optionalField('slideId', slideId), animationId,
        ...Object.fromEntries((['trigger', 'delayMs', 'durationMs', ...optionalAnimationFields] as const)
          .filter(field => command[field] !== undefined)
          .map(field => [field, before[field] ?? null])),
        ...(command.trigger !== undefined || command.triggerShapeId !== undefined
          ? { trigger: before.trigger, triggerShapeId: before.triggerShapeId ?? null, ...before.mediaBookmarkTrigger } : {}),
      };
    default:
      if (!PPTX_EDITABLE_ANIMATIONS[before.preset] || PPTX_EDITABLE_ANIMATIONS[before.preset]?.tracks || !before.behaviorTimeNodeId) {
        return { kind: 'pptx.internal.restore', commandKind: command.kind };
      }
      return {
        kind: 'presentation.addAnimation', ...optionalField('slideId', slideId), animationId, ...optionalField('shapeId', before.targetShapeId), preset: before.preset,
        trigger: before.trigger, ...optionalField('delayMs', before.delayMs), ...optionalField('durationMs', before.durationMs), ...before.mediaBookmarkTrigger,
        ...Object.fromEntries(optionalAnimationFields.filter(field => before[field] !== undefined).map(field => [field, before[field]])),
        ...(['fly-in','crawl-in','fly-out','crawl-out'].includes(before.preset)?{...optionalField('presetSubtype', before.presetSubtype)}:{}),
        behaviorTimeNodeId: before.behaviorTimeNodeId, position,
      };
  }
}

function dirtyNodeMeta(meta: ReturnType<typeof createNodeMeta>) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
