// @ts-nocheck
import { pptxEffectById,pptxNumberProperty } from '@mokrew/pptx-shared/pptx-timeline';
import { effectivePptxTimingValue } from './timingDefaults.js';
import { paragraphBuilds } from './timingReferences.js';
import { readParagraphClicks } from '../compatibility/paragraphTiming.js';
import { isDeepStrictEqual } from 'node:util';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';

/** Freeze the owned PresentationML timing syntax subtree for the document snapshot. */
export function freezePptxTiming(node) {
  if (!node) return undefined;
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
export function capturePptxTiming(source, effective, shapes) {
  const direct = isDeepStrictEqual(source, effective);
  const bounded = new Set();
  const timing = freezePptxTiming(direct && source && shapes ? readParagraphClicks(source, shapes, bounded) : source);
  const activeTiming = direct ? timing : freezePptxTiming(effective);
  return { timing, activeTiming, animations: projectPptxAnimations(activeTiming), timingNodeIds: pptxTimingNodeIds(activeTiming),
    ...(bounded.size ? { paragraphClickIds: Object.freeze([...bounded]) } : {}) };
}

export function pptxTimingNodeIds(timing) {
  return Object.freeze(descendants(timing, 'cTn').map(node => attribute(node, 'id')).filter(Boolean));
}

export function projectPptxAnimations(timing) {
  if (!timing) return Object.freeze([]);
  const output = [];
  const buildFor = paragraphBuilds(timing);
  const clickTrigger = node => {
    const start = firstChild(node, 'stCondLst');
    const condition = elementChildren(start, 'cond').find(item => attribute(item, 'evt') === 'onClick' && firstDescendant(item, 'spTgt'));
    return attribute(firstDescendant(condition, 'spTgt'), 'spid');
  };
  const walk = (node, inheritedTrigger) => {
    const isTimeNode = node.name.localName === 'cTn';
    const shapeTrigger = isTimeNode ? clickTrigger(node) ?? inheritedTrigger : inheritedTrigger;
    const presetId = isTimeNode ? attribute(node, 'presetID') : undefined;
    if (presetId) readEffect(node, presetId, shapeTrigger);
    for (const child of elementChildren(node)) walk(child, shapeTrigger);
  };
  const readEffect = (node, presetId, shapeTrigger) => {
    const filter = firstChild(firstChild(node, 'childTnLst'), 'animEffect');
    const timed = attribute(filter,'filter') === 'fade' && attribute(filter,'transition') === 'in' ? filter : node;
    const behavior = firstDescendant(timed, 'cBhvr');
    const target = behavior ? firstChild(firstChild(behavior, 'tgtEl'), 'spTgt') : firstDescendant(node, 'spTgt');
    const condition = firstDescendant(firstChild(node, 'stCondLst'), 'cond');
    const bookmarkTarget = descendants(condition, 'bmkTgt')
      .find(({ name }) => name.namespaceUri === OOXML_NAMESPACE.powerpoint2010);
    const behaviorTimeNode = firstDescendant(behavior, 'cTn');
    const repeated = attribute(node, 'repeatCount');
    const timeValue = name => effectivePptxTimingValue('CT_TLCommonTimeNodeData', name, attribute(node, name));
    // A fade wrapper may delegate its duration to the nested behavior.
    // Resolve that actual duration before applying the schema's zero.
    const authoredDuration = attribute(node, 'dur') ?? (timed !== node ? attribute(behaviorTimeNode, 'dur') : undefined);
    const color = attribute(firstDescendant(firstChild(firstDescendant(node, 'animClr'), 'to'), 'srgbClr'), 'val');
    const build = buildFor(attribute(target, 'spid'), attribute(node, 'grpId'));
    const paragraphRange = firstDescendant(target, 'pRg');
    const motion = firstDescendant(node, 'animMotion');
    const angle = optionalInteger(attribute(motion,'rAng'));
    const bounceTargets = elementChildren(firstChild(node,'childTnLst')).filter(child =>
      child.name.namespaceUri === node.name.namespaceUri && ['anim','animRot','animScale','animMotion'].includes(child.name.localName));
    const bounceHost = motion ?? bounceTargets[0];
    const iterate=firstChild(node,'iterate');
    const letters=attribute(iterate,'type')==='lt' && attribute(iterate,'backwards')!=='1' && attribute(iterate,'backwards')!=='true';
    output.push(Object.freeze(compact({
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
      color: /^[0-9a-f]{6}$/iu.test(color ?? '') ? '#' + color.toUpperCase() : undefined,
      // A preset hint alone cannot supply a target fill. A native fade with
      // transition="none" still owns a click and an interval in the sequence.
      timingOnly: attribute(node, 'presetClass') === 'emph' && presetId === '1'
        && elementChildren(firstChild(node, 'childTnLst')).length === 1
        && filter?.name.namespaceUri === node.name.namespaceUri && attribute(filter, 'filter') === 'fade'
        && attribute(filter, 'transition') === 'none' && !firstDescendant(node, 'animClr')
        && duration(authoredDuration) > 0 ? true : undefined,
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
    })));
  };
  walk(timing);
  return Object.freeze(output);
}

function bouncePercentage(node,key) {
  const value = node && getOoxmlAttribute(node,OOXML_NAMESPACE.powerpoint2010,key);
  if (value === undefined) return {};
  const text = value.trim();
  const n = /^(?:[+]?[0-9]+|[+]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)%)$/u.test(text)
    ? animationPercentage(text) : undefined;
  return n === undefined || n < 0 || n > 100 ? { [key+'Invalid']:value } : { [key]:n };
}

function animationPercentage(value) {
  if (value === undefined || value === 'indefinite') return undefined;
  const number = value.endsWith('%') ? Number.parseFloat(value) : Number(value) / 1000;
  return Number.isFinite(number) ? number : undefined;
}

function animationTrigger(nodeType) {
  return ({
    clickEffect: 'onClick',
    withEffect: 'withPrevious',
    afterEffect: 'afterPrevious',
  })[nodeType] ?? 'onClick';
}

function animationPreset(presetClass, presetId) {
  if (presetClass==='path'&&presetId===1)return 'motion-path';
  return pptxEffectById(presetClass,presetId)?.key ?? `preset-${presetClass ?? 'unknown'}-${presetId}`;
}


function attribute(node, name) {
  return getOoxmlAttribute(node, undefined, name);
}

function elementChildren(node, name) {
  return node ? childOoxmlElements(node, undefined, name) : [];
}

function firstChild(node, name) {
  return elementChildren(node, name)[0];
}

function descendants(node, name) {
  const result = [];
  if (node) visitOoxmlElements(node, child => {
    if (child.name.localName === name) result.push(child);
  });
  return result;
}

function firstDescendant(node, name) {
  for (const child of elementChildren(node)) {
    if (child.name.localName === name) return child;
    const result = firstDescendant(child, name);
    if (result) return result;
  }
}

function compact(value) {
  return Object.fromEntries(Object.entries(value).filter(([, item]) => item !== undefined));
}

function integer(value, fallback) {
  return optionalInteger(value) ?? fallback;
}

function optionalInteger(value) {
  const parsed = value === undefined ? NaN : Number(value);
  return Number.isSafeInteger(parsed) ? parsed : undefined;
}

function optionalBoolean(value) {
  return value === undefined ? undefined : value === '1' || value === 'true' || value === 'on';
}

function duration(value) {
  if (value === undefined || value === 'indefinite') return undefined;
  if (/^\d+$/u.test(value)) return Number(value);
  const clock = /^(?:(\d+):)?(\d+):(\d+(?:\.\d+)?)$/u.exec(value);
  if (!clock) return undefined;
  return Math.round(((Number(clock[1] ?? 0) * 60 + Number(clock[2])) * 60 + Number(clock[3])) * 1000);
}
