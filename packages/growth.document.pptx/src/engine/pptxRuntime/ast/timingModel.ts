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
import { compactPptxFields as compact } from './dictionary.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { pptxEffectById,pptxNumberProperty } from '@mokrew/pptx-shared/pptx-timeline';
import { effectivePptxTimingValue } from './timingDefaults.js';
import { paragraphBuilds } from './timingReferences.js';
import { readParagraphClicks } from '../compatibility/paragraphTiming.js';
import { isDeepStrictEqual } from 'node:util';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';

/** Freeze the owned PresentationML timing syntax subtree for the document snapshot. */
export function freezePptxTiming<T extends OoxmlXmlNode | undefined>(node: T): T {
  if (!node) return node;
  if (node.kind === 'element') {
    Object.freeze(node.name);
    for (const attribute of node.attributes) {
      Object.freeze(attribute.name);
      Object.freeze(attribute);
    }
    Object.freeze(node.attributes);
    for (const child of node.children) freezePptxTiming(child);
    Object.freeze(node.children);
  }
  return Object.freeze(node);
}

/** Keep source timing for the compiler and its effective compatibility branch for readers. */
export function capturePptxTiming(source: OoxmlXmlElement | undefined, effective: OoxmlXmlElement | undefined, shapes?: Parameters<typeof readParagraphClicks>[1]) {
  const direct = isDeepStrictEqual(source, effective);
  const bounded = new Set<string>();
  const timing = freezePptxTiming((direct && source && shapes ? readParagraphClicks(source, shapes, bounded) : source));
  const activeTiming = direct ? timing : freezePptxTiming(effective);
  return { timing, activeTiming, animations: projectPptxAnimations(activeTiming), timingNodeIds: pptxTimingNodeIds(activeTiming),
    ...(bounded.size ? { paragraphClickIds: Object.freeze([...bounded]) } : {}) };
}

export function pptxTimingNodeIds(timing: OoxmlXmlNode | undefined) {
  return Object.freeze(descendants(timing?.kind === 'element' ? timing : undefined, 'cTn').map(node => attribute(node, 'id')).filter((id): id is string => !!id));
}

export function projectPptxAnimations(timing: OoxmlXmlElement | undefined) {
  if (!timing) return Object.freeze([]);
  const output: ReturnType<typeof readEffect>[] = [];
  const buildFor = paragraphBuilds(timing);
  const clickTrigger = (node: OoxmlXmlElement) => {
    const start = firstChild(node, 'stCondLst');
    const condition = elementChildren(start, 'cond').find(item => attribute(item, 'evt') === 'onClick' && firstDescendant(item, 'spTgt'));
    return attribute(firstDescendant(condition, 'spTgt'), 'spid');
  };
  const walk = (node: OoxmlXmlElement, inheritedTrigger?: string) => {
    const isTimeNode = node.name.localName === 'cTn';
    const shapeTrigger = isTimeNode ? clickTrigger(node) ?? inheritedTrigger : inheritedTrigger;
    const presetId = isTimeNode ? attribute(node, 'presetID') : undefined;
    if (presetId) output.push(readEffect(node, presetId, shapeTrigger));
    for (const child of elementChildren(node)) walk(child, shapeTrigger);
  };
  const readEffect = (node: OoxmlXmlElement, presetId: string, shapeTrigger: string | undefined) => {
    const filter = firstChild(firstChild(node, 'childTnLst'), 'animEffect');
    const timed = attribute(filter,'filter') === 'fade' && attribute(filter,'transition') === 'in' ? filter : node;
    const behavior = firstDescendant(timed, 'cBhvr');
    const target = behavior ? firstChild(firstChild(behavior, 'tgtEl'), 'spTgt') : firstDescendant(node, 'spTgt');
    const condition = firstDescendant(firstChild(node, 'stCondLst'), 'cond');
    const bookmarkTarget = descendants(condition, 'bmkTgt')
      .find(({ name }) => name.namespaceUri === OOXML_NAMESPACE.powerpoint2010);
    const behaviorTimeNode = firstDescendant(behavior, 'cTn');
    const repeated = attribute(node, 'repeatCount');
    const timeValue = (name: 'presetSubtype' | 'restart') => effectivePptxTimingValue('CT_TLCommonTimeNodeData', name, attribute(node, name));
    // A fade wrapper may delegate its duration to the nested behavior.
    // Resolve that actual duration before applying the schema's zero.
    const authoredDuration = attribute(node, 'dur') ?? (timed !== node ? attribute(behaviorTimeNode, 'dur') : undefined);
    const color = attribute(firstDescendant(firstChild(firstDescendant(node, 'animClr'), 'to'), 'srgbClr'), 'val');
    const shapeId = attribute(target, 'spid');
    const build = shapeId ? buildFor(shapeId, attribute(node, 'grpId')) : undefined;
    const paragraphRange = firstDescendant(target, 'pRg');
    const motion = firstDescendant(node, 'animMotion');
    const angle = optionalInteger(attribute(motion,'rAng'));
    const bounceTargets = elementChildren(firstChild(node,'childTnLst')).filter(child =>
      child.name.namespaceUri === node.name.namespaceUri && ['anim','animRot','animScale','animMotion'].includes(child.name.localName));
    const bounceHost = motion ?? bounceTargets[0];
    const iterate=firstChild(node,'iterate');
    const letters=attribute(iterate,'type')==='lt' && attribute(iterate,'backwards')!=='1' && attribute(iterate,'backwards')!=='true';
    return Object.freeze(compact({
      id: attribute(node, 'id') ?? '',
      behaviorTimeNodeId: attribute(behaviorTimeNode, 'id'),
      presetId: integer(presetId, 0),
      presetClass: attribute(node, 'presetClass'),
      presetSubtype: optionalInteger(timeValue('presetSubtype')),
      preset: attribute(node,'presetClass')==='entr'&&presetId==='22'&&attribute(filter,'prLst')===pptxNumberProperty
        ? 'count-up':animationPreset(attribute(node, 'presetClass'), integer(presetId, 0)),
      trigger: bookmarkTarget ? 'mediaBookmark' : shapeTrigger ? 'shapeClick' : animationTrigger(attribute(node, 'nodeType')),
      triggerShapeId: bookmarkTarget ? undefined : shapeTrigger,
      sequenceTrigger: shapeTrigger ? animationTrigger(attribute(node, 'nodeType')) : undefined,
      mediaBookmarkTrigger: bookmarkTarget ? Object.freeze({
        mediaShapeId: attribute(bookmarkTarget, 'spid') ?? '',
        bookmarkName: attribute(bookmarkTarget, 'bmkName') ?? '',
      }) : undefined,
      targetShapeId: attribute(target, 'spid'),
      delayMs: condition ? duration(effectivePptxTimingValue('CT_TLTimeCondition', 'delay', attribute(condition, 'delay'))) : undefined,
      durationMs: duration(effectivePptxTimingValue('CT_TLCommonTimeNodeData', 'dur', authoredDuration)),
      repeatCount: repeated,
      repeatTimes: animationPercentage(repeated),
      accelerate: animationPercentage(attribute(node, 'accel')),
      decelerate: animationPercentage(attribute(node, 'decel')),
      ...bouncePercentage(node,'presetBounceEnd'),
      ...bouncePercentage(bounceHost,'bounceEnd'),
      color: color && /^[0-9a-f]{6}$/iu.test(color) ? '#' + color.toUpperCase() : undefined,
      // A preset hint alone cannot supply a target fill. A native fade with
      // transition="none" still owns a click and an interval in the sequence.
      timingOnly: attribute(node, 'presetClass') === 'emph' && presetId === '1'
        && elementChildren(firstChild(node, 'childTnLst')).length === 1
        && filter?.name.namespaceUri === node.name.namespaceUri && attribute(filter, 'filter') === 'fade'
        && attribute(filter, 'transition') === 'none' && !firstDescendant(node, 'animClr')
        && (duration(authoredDuration) ?? 0) > 0 ? true : undefined,
      motionPath: attribute(motion, 'path'),
      motionOrigin: motion ? effectivePptxTimingValue('CT_TLAnimateMotionBehavior','origin',attribute(motion,'origin')) : undefined,
      motionAngle: angle === undefined ? undefined : angle / 60000,
      paragraphBuild: attribute(build, 'build'),
      textIntervalMs: letters ? optionalInteger(attribute(firstChild(iterate,'tmAbs'),'val')) : undefined,
      paragraphStart: optionalInteger(attribute(paragraphRange, 'st')),
      paragraphEnd: optionalInteger(attribute(paragraphRange, 'end')),
      autoReverse: optionalBoolean(attribute(node, 'autoRev')),
      fill: attribute(node, 'fill'),
      restart: timeValue('restart'),
    }));
  };
  walk(timing);
  return Object.freeze(output);
}

function bouncePercentage(node: OoxmlXmlElement | undefined,key: 'presetBounceEnd' | 'bounceEnd'): {
  presetBounceEnd?: number; bounceEnd?: number; presetBounceEndInvalid?: string; bounceEndInvalid?: string;
} {
  const value = node && getOoxmlAttribute(node,OOXML_NAMESPACE.powerpoint2010,key);
  if (value === undefined) return {};
  const text = value.trim();
  const n = /^(?:[+]?[0-9]+|[+]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)%)$/u.test(text)
    ? animationPercentage(text) : undefined;
  return n === undefined || n < 0 || n > 100 ? { [key+'Invalid']:value } : { [key]:n };
}

function animationPercentage(value: string | undefined) {
  if (value === undefined || value === 'indefinite') return undefined;
  const number = value.endsWith('%') ? Number.parseFloat(value) : Number(value) / 1000;
  return Number.isFinite(number) ? number : undefined;
}

function animationTrigger(nodeType: string | undefined) {
  return ({
    clickEffect: 'onClick',
    withEffect: 'withPrevious',
    afterEffect: 'afterPrevious',
  })[nodeType ?? ''] ?? 'onClick';
}

function animationPreset(presetClass: string | undefined, presetId: number) {
  if (presetClass==='path'&&presetId===1)return 'motion-path';
  return (presetClass ? pptxEffectById(presetClass,presetId)?.key : undefined) ?? `preset-${presetClass ?? 'unknown'}-${presetId}`;
}


function attribute(node: OoxmlXmlElement | undefined, name: string) {
  return getOoxmlAttribute(node, undefined, name);
}

function elementChildren(node: OoxmlXmlElement | undefined, name?: string) {
  return node ? childOoxmlElements(node, undefined, name) : [];
}

function firstChild(node: OoxmlXmlElement | undefined, name: string) {
  return elementChildren(node, name)[0];
}

function descendants(node: OoxmlXmlElement | undefined, name: string) {
  const result: OoxmlXmlElement[] = [];
  if (node) visitOoxmlElements(node, child => {
    if (child.name.localName === name) result.push(child);
  });
  return result;
}

function firstDescendant(node: OoxmlXmlElement | undefined, name: string): OoxmlXmlElement | undefined {
  for (const child of elementChildren(node)) {
    if (child.name.localName === name) return child;
    const result = firstDescendant(child, name);
    if (result) return result;
  }
  return undefined;
}

export type ProjectedAnimation = ReturnType<typeof projectPptxAnimations>[number];

function integer(value: string | undefined, fallback: number) {
  return optionalInteger(value) ?? fallback;
}

function optionalInteger(value: string | undefined) {
  const parsed = value === undefined ? NaN : Number(value);
  return Number.isSafeInteger(parsed) ? parsed : undefined;
}

function optionalBoolean(value: string | undefined) {
  return value === undefined ? undefined : value === '1' || value === 'true' || value === 'on';
}

function duration(value: string | undefined) {
  if (value === undefined || value === 'indefinite') return undefined;
  if (/^\d+$/u.test(value)) return Number(value);
  const clock = /^(?:(\d+):)?(\d+):(\d+(?:\.\d+)?)$/u.exec(value);
  if (!clock) return undefined;
  return Math.round(((Number(clock[1] ?? 0) * 60 + Number(clock[2])) * 60 + Number(clock[3])) * 1000);
}
