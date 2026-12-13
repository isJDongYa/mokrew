// @ts-nocheck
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
export function capturePptxTiming(source, effective) {
  const timing = freezePptxTiming(source);
  const activeTiming = isDeepStrictEqual(source, effective) ? timing : freezePptxTiming(effective);
  return { timing, activeTiming, animations: projectPptxAnimations(activeTiming), timingNodeIds: pptxTimingNodeIds(activeTiming) };
}

export function pptxTimingNodeIds(timing) {
  return Object.freeze(descendants(timing, 'cTn').map(node => attribute(node, 'id')).filter(Boolean));
}

export function projectPptxAnimations(timing) {
  if (!timing) return Object.freeze([]);
  const output = [];
  const builds = new Map(elementChildren(firstChild(timing, 'bldLst'), 'bldP').map(entry =>
    [attribute(entry, 'spid') + ':' + attribute(entry, 'grpId'), entry]));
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
    const target = firstDescendant(behavior ?? node, 'spTgt');
    const condition = firstDescendant(firstChild(node, 'stCondLst'), 'cond');
    const bookmarkTarget = descendants(condition, 'bmkTgt')
      .find(({ name }) => name.namespaceUri === OOXML_NAMESPACE.powerpoint2010);
    const behaviorTimeNode = firstDescendant(behavior, 'cTn');
    const repeated = attribute(node, 'repeatCount');
    const color = attribute(firstDescendant(firstChild(firstDescendant(node, 'animClr'), 'to'), 'srgbClr'), 'val');
    const build = builds.get(attribute(target, 'spid') + ':' + attribute(node, 'grpId'));
    const paragraphRange = firstDescendant(target, 'pRg');
    output.push(Object.freeze(compact({
      id: attribute(node, 'id') ?? '',
      behaviorTimeNodeId: attribute(behaviorTimeNode, 'id'),
      presetId: integer(presetId, 0),
      presetClass: attribute(node, 'presetClass'),
      presetSubtype: optionalInteger(attribute(node, 'presetSubtype')),
      preset: animationPreset(attribute(node, 'presetClass'), integer(presetId, 0)),
      trigger: bookmarkTarget ? 'mediaBookmark' : shapeTrigger ? 'shapeClick' : animationTrigger(attribute(node, 'nodeType')),
      triggerShapeId: bookmarkTarget ? undefined : shapeTrigger,
      sequenceTrigger: shapeTrigger ? animationTrigger(attribute(node, 'nodeType')) : undefined,
      mediaBookmarkTrigger: bookmarkTarget ? Object.freeze({
        mediaShapeId: attribute(bookmarkTarget, 'spid') ?? '',
        bookmarkName: attribute(bookmarkTarget, 'bmkName') ?? '',
      }) : undefined,
      targetShapeId: attribute(target, 'spid'),
      delayMs: duration(attribute(condition, 'delay')),
      durationMs: duration(attribute(node, 'dur') ?? (timed !== node ? attribute(behaviorTimeNode, 'dur') : undefined)),
      repeatCount: repeated,
      repeatTimes: animationPercentage(repeated),
      accelerate: animationPercentage(attribute(node, 'accel')),
      decelerate: animationPercentage(attribute(node, 'decel')),
      color: /^[0-9a-f]{6}$/iu.test(color ?? '') ? '#' + color.toUpperCase() : undefined,
      motionPath: attribute(firstDescendant(node, 'animMotion'), 'path'),
      paragraphBuild: attribute(build, 'build'),
      paragraphStart: optionalInteger(attribute(paragraphRange, 'st')),
      paragraphEnd: optionalInteger(attribute(paragraphRange, 'end')),
      autoReverse: optionalBoolean(attribute(node, 'autoRev')),
      fill: attribute(node, 'fill'),
      restart: attribute(node, 'restart'),
    })));
  };
  walk(timing);
  return Object.freeze(output);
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
  const common = {
    'entr:1': 'appear', 'entr:2': 'fly-in', 'entr:3': 'blinds', 'entr:4': 'box', 'entr:7': 'crawl-in',
    'entr:8': 'diamond', 'entr:10': 'fade', 'entr:18': 'strips', 'entr:21': 'wheel', 'entr:22': 'wipe',
    'exit:1': 'disappear', 'exit:2': 'fly-out', 'exit:10': 'fade-out',
    'emph:1': 'change-fill-color', 'path:1': 'motion-path',
  };
  return common[`${presetClass}:${presetId}`] ?? `preset-${presetClass ?? 'unknown'}-${presetId}`;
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
