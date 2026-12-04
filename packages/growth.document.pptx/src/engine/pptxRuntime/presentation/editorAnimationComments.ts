// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/editorAnimationComments.mjs
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  cloneOoxmlNode,
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import { groupTopLevelPptxShapes, ungroupTopLevelPptxShape } from './shapeGrouping.js';
import { createPptxTableGraphicFrame } from './tableCreation.js';
import { createPptxChart } from './chartCreation.js';
import { arrangeTopLevelPptxShapes } from './shapeArrangement.js';
import { validatePptxTransitionEffect } from './transitionValidation.js';
import { SLIDE_CONTENT_TYPE, NOTES_CONTENT_TYPE, COMMENTS_CONTENT_TYPE, COMMENT_AUTHORS_CONTENT_TYPE, LEGACY_COMMENT_PRESENCE_EXTENSION_URI, CHART_CONTENT_TYPE, IMAGE_FORMATS, VIDEO_FORMATS, AUDIO_FORMATS, SLIDE_SIZE_TYPES, CATEGORY_VALUE_CHARTS, INSERTABLE_PRESET_SHAPES, INSERTABLE_CONNECTOR_PRESETS, BASIC_ENTRANCE_ANIMATIONS, ANIMATION_TRIGGER_NODE_TYPES, SAFE_PPTX_TEXT_ACTIONS, PPTX_RELATIVE_SHAPE_ACTIONS, SECTION_EXTENSION_URI, MEDIA_EXTENSION_URI, MEDIA_RELATIONSHIP_TYPE } from './editorConstants.js';
import { slideEditContext, requiredSlide, requiredShape, drawingLockContext, setShapeLocks, directShapeIdentity, shapeLockEnabled, assertShapeUnlocked, explicitShapeTransform, assertShapeTransformUnlocked, selectedTopLevelShapes, assertShapeArrangementUnlocked, projectedArrangementBounds, allShapeNodes, shapeIdentity, placeholderType, ensureTextBody, createTextBody, replaceTextBodyParagraphs, paragraphElement, textCharacterPropertiesElement, tabStopListElement, highlightElement, runHyperlinkElement, textSpacingElement, bulletElement, textElement, ensureTransform, transformElement, ensureShapeProperties, setSolidFill, solidFillElement, setLine, removeFillChildren, replaceOrderedChildren, replaceString, distributeText, setElementText, validateParagraphs, validateBounds, allocateSlideId, allocateShapeId, allocateRelationshipId, allocateSiblingPart, allocatePart, relationshipPart, relativeTarget, deletePart, insertionPosition, existingPosition, insertElementAt, insertBeforeNamedChildren, ensureChild, findParent, removeNode, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace, firstChild, allDescendants, descendants, firstDescendant, attribute, elementText, paragraphAlignment, validateColor, validatedId, nonemptyString, string, safeInteger, positiveSafeInteger, nonnegativeInteger, finite, textCoordinate32, positiveFinite, nonnegativeFinite, percentageNumber, requiredBoolean, xmlToken } from './editorXmlSupport.js';
import { relationshipReferences } from './editorSlideLifecycle.js';
import { powerpoint2010Media } from './editorXmlSupport.js';
import { PPTX_EDITABLE_ANIMATIONS } from './editorConstants.js';
import { validatePptxAnimationSettings } from './animationSettings.js';
export function applyPptxAnimationEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  if (command.kind === 'presentation.removeAnimation') {
    removeAnimationById(context.slideRoot, validatedId(command.animationId, 'animationId'));
  } else if (command.kind === 'presentation.updateAnimation') {
    updateAnimation(context, command);
  } else if (command.kind === 'presentation.moveAnimation') {
    moveAnimation(context, command);
  } else if (command.kind === 'presentation.addAnimation') {
    const shapeId = validatedId(command.shapeId, 'shapeId');
    requiredShape(context.slideRoot, shapeId);
    const preset = nonemptyString(command.preset, 'preset');
    const definition = PPTX_EDITABLE_ANIMATIONS[preset];
    if (!definition) throw new TypeError(`PPTX animation preset is unsupported: ${preset}`);
    const delayMs = command.delayMs === undefined ? 0 : nonnegativeInteger(command.delayMs, 'delayMs');
    const durationMs = command.durationMs === undefined ? 500 : nonnegativeInteger(command.durationMs, 'durationMs');
    const trigger = animationTrigger(command.trigger);
    const mediaBookmarkTrigger = validateAnimationMediaBookmarkTrigger(context, command, trigger);
    const triggerShapeId = animationTriggerShape(context, trigger, command.triggerShapeId);
    const effectSettings = validatePptxAnimationSettings({
      ...(definition.effect === 'color' ? { color: '#D97634' } : {}),
      ...(definition.effect === 'path' ? { motionPath: 'M 0 0 L 0.25 0 E' } : {}),
      ...command,
    }, preset);
    addNativeAnimation(context, {
      shapeId, delayMs, durationMs, trigger, mediaBookmarkTrigger,
      triggerShapeId, effectSettings,
      animationId: command.animationId,
      behaviorTimeNodeId: command.behaviorTimeNodeId,
      ...definition,
    });
    if (command.position !== undefined) moveAnimation(context, {
      animationId: command.animationId,
      position: command.position,
    });
  } else throw new Error(`Unsupported PPTX animation command: ${command.kind}`);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxMediaPlaybackEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const shapeId = validatedId(command.shapeId, 'shapeId');
  const picture = requiredShape(context.slideRoot, shapeId);
  const kind = mediaShapeKind(context, picture);
  if (command.playback === null) {
    const timing = firstChild(context.slideRoot, 'timing');
    const mediaNodes = allDescendants(timing).filter((node) => ['audio', 'video'].includes(node.name.localName)
      && attribute(firstDescendant(node, 'spTgt'), 'spid') === shapeId);
    for (const mediaNode of mediaNodes) {
      const parent = findParent(timing, mediaNode);
      if (parent) removeNode(parent, mediaNode);
    }
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  const playback = command.playback && typeof command.playback === 'object' && !Array.isArray(command.playback)
    ? command.playback
    : command;
  if (playback.fullScreen !== undefined && kind !== 'video') throw new TypeError('PPTX fullScreen applies only to video');
  if (playback.narration !== undefined && kind !== 'audio') throw new TypeError('PPTX narration applies only to audio');
  const updates = ['volume', 'muted', 'playAcrossSlides', 'showWhenStopped', 'loop', 'rewind', 'fullScreen', 'narration', 'autoplay', 'startDelayMs']
    .filter((field) => playback[field] !== undefined);
  if (updates.length === 0) throw new TypeError('PPTX media playback edit must change at least one property');
  const { timing, rootChildren } = ensureTimingRoot(context);
  let mediaNode = allDescendants(timing).find((node) => node.name.localName === kind
    && attribute(firstDescendant(node, 'spTgt'), 'spid') === shapeId);
  if (!mediaNode) {
    mediaNode = createMediaTimingNode(context, kind, shapeId, timing);
    rootChildren.children.push(mediaNode);
  }
  const common = firstChild(mediaNode, 'cMediaNode');
  const timeNode = firstChild(common, 'cTn');
  if (!common || !timeNode) throw new Error(`PPTX ${kind} timing node is malformed: ${shapeId}`);
  if (playback.volume !== undefined) setOoxmlAttribute(common, ooxmlName('', 'vol', ''), String(Math.round(percentageNumber(playback.volume, 'volume') * 1000)));
  if (playback.muted !== undefined) setOoxmlAttribute(common, ooxmlName('', 'mute', ''), requiredBoolean(playback.muted, 'muted') ? '1' : '0');
  if (playback.playAcrossSlides !== undefined) setOoxmlAttribute(common, ooxmlName('', 'numSld', ''), String(positiveSafeInteger(playback.playAcrossSlides, 'playAcrossSlides')));
  if (playback.showWhenStopped !== undefined) setOoxmlAttribute(common, ooxmlName('', 'showWhenStopped', ''), requiredBoolean(playback.showWhenStopped, 'showWhenStopped') ? '1' : '0');
  if (playback.loop !== undefined) setOoxmlAttribute(timeNode, ooxmlName('', 'repeatCount', ''), requiredBoolean(playback.loop, 'loop') ? 'indefinite' : undefined);
  if (playback.rewind !== undefined) setOoxmlAttribute(timeNode, ooxmlName('', 'fill', ''), requiredBoolean(playback.rewind, 'rewind') ? 'remove' : 'hold');
  if (playback.fullScreen !== undefined) setOoxmlAttribute(mediaNode, ooxmlName('', 'fullScrn', ''), requiredBoolean(playback.fullScreen, 'fullScreen') ? '1' : '0');
  if (playback.narration !== undefined) setOoxmlAttribute(mediaNode, ooxmlName('', 'isNarration', ''), requiredBoolean(playback.narration, 'narration') ? '1' : '0');
  if (playback.autoplay !== undefined || playback.startDelayMs !== undefined) {
    const auto = playback.autoplay === undefined || requiredBoolean(playback.autoplay, 'autoplay');
    const startDelay = nonnegativeInteger(playback.startDelayMs ?? 0, 'startDelayMs');
    const p = context.inspection.profile.presentationml;
    const name = value => ooxmlName('p', value, p);
    const current = firstChild(timeNode, 'stCondLst');
    const condition = ooxmlElement(name('cond'), [
      ...(auto ? [] : [{ name: ooxmlName('', 'evt', ''), value: 'onClick' }]),
      { name: ooxmlName('', 'delay', ''), value: String(auto ? startDelay : 0) },
    ], auto ? [] : [ooxmlElement(name('tgtEl'), [], [
      ooxmlElement(name('spTgt'), [{ name: ooxmlName('', 'spid', ''), value: shapeId }]),
    ])]);
    const replacement = ooxmlElement(name('stCondLst'), [], [condition]);
    if (current) timeNode.children.splice(timeNode.children.indexOf(current), 1, replacement);
    else timeNode.children.unshift(replacement);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function mediaShapeKind(context, picture) {
  if (picture.name.localName !== 'pic') throw new TypeError('PPTX media playback target must be a picture shape');
  const mediaElement = ['audioFile', 'videoFile', 'quickTimeFile', 'media']
    .map((localName) => firstDescendant(picture, localName))
    .find(Boolean);
  const relationshipId = relationshipReferences(mediaElement)[0];
  const relationship = context.slide.relationships.find(({ id }) => id === relationshipId);
  const relationshipKind = relationship?.type.slice(relationship.type.lastIndexOf('/') + 1);
  if (mediaElement?.name.localName === 'audioFile' || relationshipKind === 'audio') return 'audio';
  if (mediaElement || ['media', 'video'].includes(relationshipKind)) return 'video';
  throw new TypeError('PPTX media playback target is not audio or video');
}

function createMediaTimingNode(context, kind, shapeId, timing) {
  const p = context.inspection.profile.presentationml;
  return ooxmlElement(ooxmlName('p', kind, p), [], [
    ooxmlElement(ooxmlName('p', 'cMediaNode', p), [
      { name: ooxmlName('', 'vol', ''), value: '50000' },
      { name: ooxmlName('', 'mute', ''), value: '0' },
      { name: ooxmlName('', 'numSld', ''), value: '1' },
      { name: ooxmlName('', 'showWhenStopped', ''), value: '1' },
    ], [
      ooxmlElement(ooxmlName('p', 'cTn', p), [
        { name: ooxmlName('', 'id', ''), value: allocateTimeNodeId(timing) },
        { name: ooxmlName('', 'dur', ''), value: 'indefinite' },
        { name: ooxmlName('', 'fill', ''), value: 'hold' },
      ]),
      ooxmlElement(ooxmlName('p', 'tgtEl', p), [], [
        ooxmlElement(ooxmlName('p', 'spTgt', p), [{ name: ooxmlName('', 'spid', ''), value: shapeId }]),
      ]),
    ]),
  ]);
}

function ensureTimingRoot(context) {
  const p = context.inspection.profile.presentationml;
  let timing = firstChild(context.slideRoot, 'timing');
  if (!timing) {
    timing = ooxmlElement(ooxmlName('p', 'timing', p), [], [
      ooxmlElement(ooxmlName('p', 'tnLst', p), [], [
        ooxmlElement(ooxmlName('p', 'par', p), [], [
          ooxmlElement(ooxmlName('p', 'cTn', p), [
            { name: ooxmlName('', 'id', ''), value: '1' },
            { name: ooxmlName('', 'dur', ''), value: 'indefinite' },
            { name: ooxmlName('', 'restart', ''), value: 'never' },
            { name: ooxmlName('', 'nodeType', ''), value: 'tmRoot' },
          ], [ooxmlElement(ooxmlName('p', 'childTnLst', p))]),
        ]),
      ]),
    ]);
    insertBeforeNamedChildren(context.slideRoot, timing, ['extLst']);
  }
  const rootChildren = firstDescendant(timing, 'childTnLst');
  if (!rootChildren) throw new Error('PPTX timing tree has no root child time-node list');
  return { timing, rootChildren };
}

function addNativeAnimation(context, animation) {
  const p = context.inspection.profile.presentationml;
  const { timing, rootChildren } = ensureTimingRoot(context);
  const explicitIds = animation.animationId !== undefined || animation.behaviorTimeNodeId !== undefined;
  if (explicitIds && (animation.animationId === undefined || animation.behaviorTimeNodeId === undefined)) {
    throw new TypeError('PPTX animation restoration requires both timing node identities');
  }
  const firstId = explicitIds ? validatedId(animation.animationId, 'animationId') : allocateTimeNodeId(timing);
  const behaviorId = explicitIds ? validatedId(animation.behaviorTimeNodeId, 'behaviorTimeNodeId') : String(Number(firstId) + 1);
  const usedIds = new Set(descendants(timing, 'cTn').map((node) => attribute(node, 'id')));
  if (firstId === behaviorId || usedIds.has(firstId) || usedIds.has(behaviorId)) {
    throw new Error(`PPTX animation timing node identity already exists: ${firstId}/${behaviorId}`);
  }
  const target = () => ooxmlElement(ooxmlName('p', 'tgtEl', p), [], [
    ooxmlElement(ooxmlName('p', 'spTgt', p), [
      { name: ooxmlName('', 'spid', ''), value: animation.shapeId },
    ]),
  ]);
  const behaviorTime = () => ooxmlElement(ooxmlName('p', 'cTn', p), [
    { name: ooxmlName('', 'id', ''), value: behaviorId },
    { name: ooxmlName('', 'dur', ''), value: String(animation.durationMs) },
    { name: ooxmlName('', 'fill', ''), value: 'hold' },
  ]);
  const behavior = animation.effect === 'fade'
    ? ooxmlElement(ooxmlName('p', 'animEffect', p), [
      { name: ooxmlName('', 'transition', ''), value: animation.presetClass === 'exit' ? 'out' : 'in' },
      { name: ooxmlName('', 'filter', ''), value: 'fade' },
    ], [ooxmlElement(ooxmlName('p', 'cBhvr', p), [], [behaviorTime(), target()])])
    : animation.effect === 'color' || animation.effect === 'path'
      ? createSpecialAnimation(context, animation, behaviorTime(), target())
      : ooxmlElement(ooxmlName('p', 'set', p), [], [
      ooxmlElement(ooxmlName('p', 'cBhvr', p), [], [
        behaviorTime(),
        target(),
        ooxmlElement(ooxmlName('p', 'attrNameLst', p), [], [
          ooxmlElement(ooxmlName('p', 'attrName', p), [], [{ kind: 'text', value: 'style.visibility' }]),
        ]),
      ]),
      ooxmlElement(ooxmlName('p', 'to', p), [], [
        ooxmlElement(ooxmlName('p', 'strVal', p), [{ name: ooxmlName('', 'val', ''), value: 'visible' }]),
      ]),
    ]);
  const effect = ooxmlElement(ooxmlName('p', 'cTn', p), [
      { name: ooxmlName('', 'id', ''), value: firstId },
      { name: ooxmlName('', 'dur', ''), value: String(animation.durationMs) },
      { name: ooxmlName('', 'fill', ''), value: 'hold' },
      { name: ooxmlName('', 'presetID', ''), value: String(animation.presetId) },
      { name: ooxmlName('', 'presetClass', ''), value: animation.presetClass },
      { name: ooxmlName('', 'presetSubtype', ''), value: '0' },
      { name: ooxmlName('', 'nodeType', ''), value: ANIMATION_TRIGGER_NODE_TYPES[animation.trigger] },
    ], [
      ooxmlElement(ooxmlName('p', 'stCondLst', p), [], [
        ooxmlElement(ooxmlName('p', 'cond', p), [
          { name: ooxmlName('', 'delay', ''), value: String(animation.delayMs) },
        ], animation.mediaBookmarkTrigger ? [createAnimationMediaBookmarkTarget(context, animation.mediaBookmarkTrigger)] : []),
      ]),
      ooxmlElement(ooxmlName('p', 'childTnLst', p), [], [behavior]),
    ]);
  setAnimationPacing(effect, animation.effectSettings);
  setAnimationTextBuild(context, timing, effect, animation.shapeId, animation.effectSettings.paragraphBuild);
  rootChildren.children.push(ooxmlElement(ooxmlName('p', 'par', p), [], [effect]));
  if (animation.triggerShapeId) setInteractiveAnimationGate(context,timing,effect,animation.triggerShapeId);
}

function createSpecialAnimation(context, animation, time, target) {
  const p = context.inspection.profile.presentationml;
  const name = local => ooxmlName('p', local, p);
  const attrs = fields => Object.entries(fields).map(([field, value]) => ({ name: ooxmlName('', field, ''), value }));
  const children = [time, target];
  if (animation.effect === 'path') {
    return ooxmlElement(name('animMotion'), attrs({ origin: 'layout', pathEditMode: 'relative', path: animation.effectSettings.motionPath }), [
      ooxmlElement(name('cBhvr'), [], children),
    ]);
  }
  children.push(ooxmlElement(name('attrNameLst'), [], [
    ooxmlElement(name('attrName'), [], [{ kind: 'text', value: 'fillcolor' }]),
  ]));
  return ooxmlElement(name('animClr'), attrs({ clrSpc: 'rgb', dir: 'cw' }), [
    ooxmlElement(name('cBhvr'), [], children),
    ooxmlElement(name('to'), [], [animationColor(context, animation.effectSettings.color)]),
  ]);
}

function animationColor(context, rgb) {
  const drawing = context.inspection.profile.drawingml;
  return ooxmlElement(ooxmlName('a', 'srgbClr', drawing), [
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: drawing },
    { name: ooxmlName('', 'val', ''), value: rgb.slice(1) },
  ]);
}

function setAnimationPacing(node, settings) {
  for (const [field, attributeName] of [['repeatTimes', 'repeatCount'], ['accelerate', 'accel'], ['decelerate', 'decel']]) {
    const value = settings[field];
    if (value === undefined) continue;
    setOoxmlAttribute(node, ooxmlName('', attributeName, ''), value === null ? undefined : String(Math.round(value * 1000)));
  }
}

function setAnimationTextBuild(context, timing, effect, shapeId, build) {
  if (build === undefined) return;
  const p = context.inspection.profile.presentationml;
  const id = attribute(effect, 'grpId') ?? attribute(effect, 'id');
  let buildList = firstChild(timing, 'bldLst');
  const previous = elementChildren(buildList, 'bldP').find(node => attribute(node, 'spid') === shapeId && attribute(node, 'grpId') === id);
  if (build === null) {
    if (previous) removeNode(buildList, previous);
    if (buildList && !elementChildren(buildList).length) removeNode(timing, buildList);
    setOoxmlAttribute(effect, ooxmlName('', 'grpId', ''), undefined);
    return;
  }
  if (!firstChild(requiredShape(context.slideRoot, shapeId), 'txBody')) throw new TypeError('PPTX paragraph build requires an animated text shape');
  if (!buildList) {
    buildList = ooxmlElement(ooxmlName('p', 'bldLst', p));
    timing.children.push(buildList);
  }
  const paragraph = previous ?? ooxmlElement(ooxmlName('p', 'bldP', p), [
    { name: ooxmlName('', 'spid', ''), value: shapeId },
    { name: ooxmlName('', 'grpId', ''), value: id },
  ]);
  setOoxmlAttribute(paragraph, ooxmlName('', 'build', ''), build);
  setOoxmlAttribute(effect, ooxmlName('', 'grpId', ''), id);
  if (!previous) buildList.children.push(paragraph);
}

function updateAnimation(context, command) {
  const timing = firstChild(context.slideRoot, 'timing');
  const animationId = validatedId(command.animationId, 'animationId');
  const animation = animationById(timing, animationId);
  if (!animation) throw new Error(`PPTX animation was not found: ${animationId}`);
  if (command.trigger !== undefined || command.triggerShapeId !== undefined) {
    const condition = ensureAnimationStartCondition(context,animation);
    const currentLocalTrigger = animationClickTarget(animation);
    const activeGate = interactiveAnimationGate(timing,animation);
    const existingShapeTrigger = currentLocalTrigger ?? animationClickTarget(activeGate);
    const trigger = animationTrigger(command.trigger ?? (existingShapeTrigger ? 'shapeClick' : 'onClick'));
    const mediaBookmarkTrigger = validateAnimationMediaBookmarkTrigger(context,command,trigger);
    const triggerShapeId = animationTriggerShape(context,trigger,command.triggerShapeId ?? (trigger === 'shapeClick' ? existingShapeTrigger : undefined));
    if (!activeGate || !triggerShapeId || existingShapeTrigger !== triggerShapeId) {
      setOoxmlAttribute(animation,ooxmlName('','nodeType',''),ANIMATION_TRIGGER_NODE_TYPES[trigger]);
    }
    removeAnimationMediaBookmarkTargets(condition);
    if (currentLocalTrigger) {
      for (const target of elementChildren(condition,'tgtEl')) if (firstDescendant(target,'spTgt')) removeNode(condition,target);
      setOoxmlAttribute(condition,ooxmlName('','evt',''),undefined);
    }
    setInteractiveAnimationGate(context,timing,animation,triggerShapeId);
    if (mediaBookmarkTrigger) condition.children.push(createAnimationMediaBookmarkTarget(context,mediaBookmarkTrigger));
  } else if (command.mediaShapeId !== undefined || command.bookmarkName !== undefined) {
    throw new TypeError('PPTX animation mediaShapeId and bookmarkName require trigger mediaBookmark');
  }
  const gate = interactiveAnimationGate(timing, animation);
  const triggerShapeId = animationClickTarget(gate);
  if (triggerShapeId) ensureInteractiveSequenceControls(context, timing, gate, triggerShapeId);
  if (command.delayMs !== undefined) {
    const condition = ensureAnimationStartCondition(context, animation);
    setOoxmlAttribute(condition, ooxmlName('', 'delay', ''), String(nonnegativeInteger(command.delayMs, 'delayMs')));
  }
  if (command.durationMs !== undefined) {
    const durationMs = nonnegativeInteger(command.durationMs, 'durationMs');
    const filter = firstChild(firstChild(animation, 'childTnLst'), 'animEffect');
    const timed = attribute(filter,'filter') === 'fade' && attribute(filter,'transition') === 'in' ? filter : animation;
    if (timed === animation || attribute(animation,'dur') !== undefined) {
      setOoxmlAttribute(animation, ooxmlName('', 'dur', ''), String(durationMs));
    }
    const behaviorTime = firstDescendant(firstDescendant(timed, 'cBhvr'), 'cTn');
    if (behaviorTime) setOoxmlAttribute(behaviorTime, ooxmlName('', 'dur', ''), String(durationMs));
  }
  const colorBehavior = firstDescendant(animation, 'animClr');
  const motionBehavior = firstDescendant(animation, 'animMotion');
  const settings = validatePptxAnimationSettings(command, colorBehavior ? 'change-fill-color' : motionBehavior ? 'motion-path' : '');
  setAnimationPacing(animation, settings);
  setAnimationTextBuild(context, timing, animation, attribute(firstDescendant(firstDescendant(animation, 'cBhvr'), 'spTgt'), 'spid'), settings.paragraphBuild);
  if (settings.motionPath) setOoxmlAttribute(motionBehavior, ooxmlName('', 'path', ''), settings.motionPath);
  if (settings.color) {
    const paint = firstChild(colorBehavior, 'to') ?? ooxmlElement(ooxmlName('p', 'to', context.inspection.profile.presentationml));
    for (const child of elementChildren(paint)) removeNode(paint, child);
    paint.children.push(animationColor(context, settings.color));
    if (!firstChild(colorBehavior, 'to')) colorBehavior.children.push(paint);
  }
}

function animationTriggerShape(context, trigger, requestedShapeId) {
  if (trigger !== 'shapeClick') {
    if (requestedShapeId != null) throw new TypeError('PPTX shape trigger requires the shapeClick start');
    return undefined;
  }
  const id = validatedId(requestedShapeId, 'triggerShapeId');
  requiredShape(context.slideRoot, id);
  return id;
}

function createAnimationShapeTarget(context, id) {
  const p = context.inspection.profile.presentationml;
  return ooxmlElement(ooxmlName('p', 'tgtEl', p), [], [ooxmlElement(ooxmlName('p', 'spTgt', p), [
    { name: ooxmlName('', 'spid', ''), value: id },
  ])]);
}

function animationClickTarget(time) {
  const condition = elementChildren(firstChild(time,'stCondLst'),'cond').find(node =>
    attribute(node,'evt') === 'onClick' && firstDescendant(node,'spTgt'));
  return attribute(firstDescendant(condition,'spTgt'),'spid');
}

function interactiveClickCondition(context, shapeId) {
  return ooxmlElement(ooxmlName('p', 'cond', context.inspection.profile.presentationml), [
    { name:ooxmlName('', 'evt', ''), value:'onClick' },
    { name:ooxmlName('', 'delay', ''), value:'0' },
  ], [createAnimationShapeTarget(context, shapeId)]);
}

function ensureInteractiveSequenceControls(context, timing, gate, triggerShapeId) {
  const sequence = findParent(timing, gate);
  if (sequence?.name.localName !== 'seq') return;
  const name = local => ooxmlName('p', local, context.inspection.profile.presentationml);
  const attr = (key, value) => ({ name:ooxmlName('', key, ''), value });
  // PowerPoint consumes the shape click in an interactive sequence only with this filter (MS-OI29500 2.1.1157m).
  setOoxmlAttribute(gate, ooxmlName('', 'evtFilter', ''), 'cancelBubble');
  if (!firstChild(gate, 'endSync')) {
    const end = ooxmlElement(name('endSync'), [attr('evt','end'), attr('delay','0')], [
      ooxmlElement(name('rtn'), [attr('val','all')]),
    ]);
    insertBeforeNamedChildren(gate, end, ['iterate','childTnLst','subTnLst']);
  }
  if (!firstChild(sequence, 'nextCondLst')) {
    sequence.children.push(ooxmlElement(name('nextCondLst'), [], [interactiveClickCondition(context, triggerShapeId)]));
  }
  // PowerPoint serializes the click and its effect group as separate immediate time nodes.
  const children = firstChild(gate, 'childTnLst');
  for (const branch of elementChildren(children, 'par')) {
    if (attribute(firstChild(branch, 'cTn'), 'presetID') === undefined) continue;
    const outerId = allocateTimeNodeId(timing);
    const innerId = allocateTimeNodeId(timing, [outerId]);
    const holdGroup = (id, child) => ooxmlElement(name('par'), [], [
      ooxmlElement(name('cTn'), [attr('id',id), attr('fill','hold')], [
        ooxmlElement(name('stCondLst'), [], [ooxmlElement(name('cond'), [attr('delay','0')])]),
        ooxmlElement(name('childTnLst'), [], [child]),
      ]),
    ]);
    children.children.splice(children.children.indexOf(branch),1,holdGroup(outerId,holdGroup(innerId,branch)));
  }
  for (const effect of descendants(gate,'cTn')) ensureInteractiveFadeVisibility(context,timing,effect);
}

function ensureInteractiveFadeVisibility(context, timing, effect) {
  if (attribute(effect,'presetClass') !== 'entr') return;
  const children = firstChild(effect,'childTnLst');
  const fade = firstChild(children,'animEffect');
  if (attribute(fade,'filter') !== 'fade' || attribute(fade,'transition') !== 'in') return;
  const shapeId = attribute(firstDescendant(fade,'spTgt'),'spid');
  if (!shapeId || elementChildren(children,'set').some(item =>
    attribute(firstDescendant(item,'spTgt'),'spid') === shapeId
    && elementText(firstDescendant(item,'attrName')) === 'style.visibility'
    && attribute(firstDescendant(item,'strVal'),'val') === 'visible')) return;
  const name = local => ooxmlName('p',local,context.inspection.profile.presentationml);
  const attr = (key,value) => ({ name:ooxmlName('',key,''),value });
  // PowerPoint initially hides the entrance target. Reveal it as its filter begins.
  const reveal = ooxmlElement(name('set'),[],[
    ooxmlElement(name('cBhvr'),[],[
      ooxmlElement(name('cTn'),[attr('id',allocateTimeNodeId(timing)),attr('dur','1'),attr('fill','hold')],[
        ooxmlElement(name('stCondLst'),[],[ooxmlElement(name('cond'),[attr('delay','0')])]),
      ]),
      createAnimationShapeTarget(context,shapeId),
      ooxmlElement(name('attrNameLst'),[],[
        ooxmlElement(name('attrName'),[],[{kind:'text',value:'style.visibility'}]),
      ]),
    ]),
    ooxmlElement(name('to'),[],[ooxmlElement(name('strVal'),[attr('val','visible')])]),
  ]);
  children.children.splice(children.children.indexOf(fade),0,reveal);
}

function interactiveAnimationGate(timing,animation) {
  for (let ancestor = findParent(timing,animation); ancestor; ancestor=findParent(timing,ancestor)) {
    if (ancestor.name.localName === 'cTn' && attribute(ancestor,'nodeType') === 'interactiveSeq') return ancestor;
  }
}

function removeEmptyInteractiveGate(timing,gate) {
  if (!gate) return;
  const references = new Set(descendants(timing,'tn').map(node => attribute(node,'val')));
  const pruneEmptyGroups = list => {
    for (const branch of elementChildren(list,'par')) {
      const time = firstChild(branch,'cTn');
      if (!time || elementChildren(branch).length !== 1 || references.has(attribute(time,'id'))
        || attribute(time,'fill') !== 'hold' || time.attributes.some(item => !['fill','id'].includes(item.name.localName))) continue;
      const conditions = firstChild(time,'stCondLst');
      const condition = firstChild(conditions,'cond');
      if (elementChildren(conditions).length !== 1 || condition.attributes.length !== 1
        || attribute(condition,'delay') !== '0' || elementChildren(condition).length) continue;
      const children = firstChild(time,'childTnLst');
      if (!children || elementChildren(time).length !== 2) continue;
      pruneEmptyGroups(children);
      if (!elementChildren(children).length) removeNode(list,branch);
    }
  };
  const groups = firstChild(gate,'childTnLst');
  pruneEmptyGroups(groups);
  if (elementChildren(groups).length || elementChildren(firstChild(gate,'subTnLst')).length) return;
  const gateId = attribute(gate,'id');
  if (references.has(gateId)) return;
  const sequence = findParent(timing,gate);
  const parent = sequence?.name.localName === 'seq' ? findParent(timing,sequence) : undefined;
  if (parent) removeNode(parent,sequence);
}

function setInteractiveAnimationGate(context,timing,animation,triggerShapeId) {
  const gate = interactiveAnimationGate(timing,animation);
  if ((!gate && !triggerShapeId) || (gate && triggerShapeId && animationClickTarget(gate) === triggerShapeId)) return;
  const parent = findParent(timing,animation);
  const wrapped = parent?.name.localName === 'par';
  const list = wrapped ? findParent(timing,parent) : parent;
  if (!list || !parent) throw new Error('PPTX animation has no native time-node list');
  const root = firstDescendant(timing,'childTnLst');
  if (!root) throw new Error('PPTX timing tree has no root child time-node list');
  const p = context.inspection.profile.presentationml;
  const attr = (name,value) => ({ name:ooxmlName('',name,''),value });
  const node = (local,attrs=[],children=[]) => ooxmlElement(ooxmlName('p',local,p),attrs,children);
  const previous = wrapped ? parent : animation;
  const wrapper = wrapped ? parent : node('par',[],[animation]);
  const container = elementChildren(root).find(child => child === previous || allDescendants(child).includes(animation));
  const index = root.children.indexOf(container);
  removeNode(list,previous);
  removeEmptyInteractiveGate(timing,gate);
  const remaining = root.children.indexOf(container);
  const insert = index < 0 ? root.children.length : remaining >= 0 ? remaining + 1 : index;
  if (!triggerShapeId) {
    root.children.splice(insert,0,wrapper);
    return;
  }
  // A shape click starts an interactive sequence. The effect retains its delay within that sequence.
  const start = node('stCondLst',[],[interactiveClickCondition(context,triggerShapeId)]);
  const children = node('childTnLst',[],[wrapper]);
  const gateId = allocateTimeNodeId(timing,[attribute(animation,'id'),...descendants(animation,'cTn').map(item => attribute(item,'id'))]);
  const interactive = node('cTn',[attr('id',gateId),attr('nodeType','interactiveSeq'),attr('restart','whenNotActive'),attr('fill','hold')],[
    start,children,
  ]);
  root.children.splice(insert,0,node('seq',[attr('concurrent','1'),attr('nextAc','seek')],[interactive]));
  ensureInteractiveSequenceControls(context, timing, interactive, triggerShapeId);
}

function moveAnimation(context, command) {
  const timing = firstChild(context.slideRoot, 'timing');
  const animationId = validatedId(command.animationId, 'animationId');
  const animation = animationById(timing, animationId);
  if (!animation) throw new Error(`PPTX animation was not found: ${animationId}`);
  const rootChildren = firstDescendant(timing, 'childTnLst');
  if (!rootChildren) throw new Error('PPTX timing tree has no root child time-node list');
  const wrappers = elementChildren(rootChildren).filter((node) => descendants(node, 'cTn').some((candidate) => attribute(candidate, 'presetID') !== undefined));
  const wrapper = wrappers.find((node) => node === animation || descendants(node, 'cTn').includes(animation));
  if (!wrapper) throw new Error(`PPTX animation is not a direct root sequence item: ${animationId}`);
  const position = nonnegativeInteger(command.position, 'position');
  if (position >= wrappers.length) throw new RangeError(`PPTX animation position is out of range: ${position}`);
  const reordered = wrappers.filter((candidate) => candidate !== wrapper);
  reordered.splice(position, 0, wrapper);
  const slots = rootChildren.children.flatMap((node, index) => wrappers.includes(node) ? [index] : []);
  for (let index = 0; index < slots.length; index += 1) rootChildren.children[slots[index]] = reordered[index];
  const gate = interactiveAnimationGate(timing, animation);
  const triggerShapeId = animationClickTarget(gate);
  if (triggerShapeId) ensureInteractiveSequenceControls(context, timing, gate, triggerShapeId);
}

function animationById(timing, animationId) {
  return descendants(timing, 'cTn').find((node) => (
    attribute(node, 'id') === animationId && attribute(node, 'presetID') !== undefined
  ));
}

function animationTrigger(value = 'onClick') {
  const trigger = nonemptyString(value, 'trigger');
  if (!ANIMATION_TRIGGER_NODE_TYPES[trigger]) throw new TypeError(`PPTX animation trigger is unsupported: ${trigger}`);
  return trigger;
}

function validateAnimationMediaBookmarkTrigger(context, command, trigger) {
  const hasMediaShapeId = command.mediaShapeId !== undefined;
  const hasBookmarkName = command.bookmarkName !== undefined;
  if (trigger !== 'mediaBookmark') {
    if (hasMediaShapeId || hasBookmarkName) {
      throw new TypeError('PPTX animation mediaShapeId and bookmarkName require trigger mediaBookmark');
    }
    return undefined;
  }
  if (!hasMediaShapeId || !hasBookmarkName) {
    throw new TypeError('PPTX mediaBookmark animation trigger requires mediaShapeId and bookmarkName');
  }
  const mediaShapeId = validatedId(command.mediaShapeId, 'mediaShapeId');
  const bookmarkName = nonemptyString(command.bookmarkName, 'bookmarkName');
  const picture = requiredShape(context.slideRoot, mediaShapeId);
  mediaShapeKind(context, picture);
  const media = powerpoint2010Media(picture);
  const bookmarkExists = elementChildren(firstChild(media, 'bmkLst'), 'bmk')
    .some((bookmark) => attribute(bookmark, 'name') === bookmarkName);
  if (!bookmarkExists) throw new Error(`PPTX media bookmark was not found: ${bookmarkName}`);
  return Object.freeze({ mediaShapeId, bookmarkName });
}

function ensureAnimationStartCondition(context, animation) {
  const p = context.inspection.profile.presentationml;
  const conditionList = firstChild(animation, 'stCondLst')
    ?? ooxmlElement(ooxmlName('p', 'stCondLst', p));
  if (!firstChild(animation, 'stCondLst')) animation.children.unshift(conditionList);
  const condition = firstChild(conditionList, 'cond')
    ?? ooxmlElement(ooxmlName('p', 'cond', p));
  if (!firstChild(conditionList, 'cond')) conditionList.children.push(condition);
  return condition;
}

function createAnimationMediaBookmarkTarget(context, trigger) {
  const p = context.inspection.profile.presentationml;
  setOoxmlAttribute(context.slideRoot, ooxmlName('xmlns', 'p14', OOXML_NAMESPACE.xmlns), OOXML_NAMESPACE.powerpoint2010);
  return ooxmlElement(ooxmlName('p', 'tgtEl', p), [], [
    ooxmlElement(ooxmlName('p14', 'bmkTgt', OOXML_NAMESPACE.powerpoint2010), [
      { name: ooxmlName('', 'spid', ''), value: trigger.mediaShapeId },
      { name: ooxmlName('', 'bmkName', ''), value: trigger.bookmarkName },
    ]),
  ]);
}

function removeAnimationMediaBookmarkTargets(condition) {
  for (const target of elementChildren(condition, 'tgtEl')) {
    const bookmarkTarget = allDescendants(target)
      .find(({ name }) => name.localName === 'bmkTgt' && name.namespaceUri === OOXML_NAMESPACE.powerpoint2010);
    if (bookmarkTarget) removeNode(condition, target);
  }
}

function allocateTimeNodeId(timing, reserved = []) {
  const ids = [...descendants(timing,'cTn').map(node => attribute(node,'id')),...reserved];
  const maximum = ids.reduce((current,id) => {
    const value = Number(id);
    return Number.isSafeInteger(value) && value >= 0 ? Math.max(current, value) : current;
  }, 0);
  if (maximum > Number.MAX_SAFE_INTEGER - 2) throw new RangeError('PPTX timing node id space is exhausted');
  return String(maximum + 1);
}

function removeAnimationById(slideRoot, animationId) {
  const timing = firstChild(slideRoot, 'timing');
  const animation = animationById(timing, animationId);
  if (!animation) throw new Error(`PPTX animation was not found: ${animationId}`);
  removeAnimationNode(timing, animation);
  removeEmptyTiming(slideRoot, timing);
}

function removeAnimationsForShape(slideRoot, shapeId) {
  const timing = firstChild(slideRoot, 'timing');
  if (!timing) return;
  const mediaNodes = allDescendants(timing).filter((node) => ['audio', 'video'].includes(node.name.localName)
    && attribute(firstDescendant(node, 'spTgt'), 'spid') === shapeId);
  for (const mediaNode of mediaNodes) {
    const parent = findParent(timing, mediaNode);
    if (parent) removeNode(parent, mediaNode);
  }
  const animations = descendants(timing, 'cTn').filter((node) => (
    attribute(node, 'presetID') !== undefined
      && (attribute(firstDescendant(firstDescendant(node,'cBhvr'),'spTgt'),'spid') === shapeId
        || animationClickTarget(node) === shapeId
        || animationClickTarget(interactiveAnimationGate(timing,node)) === shapeId
        || allDescendants(firstChild(node, 'stCondLst')).some((candidate) => (
          candidate.name.localName === 'bmkTgt'
            && candidate.name.namespaceUri === OOXML_NAMESPACE.powerpoint2010
            && attribute(candidate, 'spid') === shapeId
        )))
  ));
  for (const animation of animations) removeAnimationNode(timing, animation);
  removeEmptyTiming(slideRoot, timing);
}

function removeAnimationNode(timing, animation) {
  const gate = interactiveAnimationGate(timing,animation);
  const wrapper = findParent(timing, animation);
  if (!wrapper) throw new Error('PPTX animation parent was not found');
  const parent = wrapper.name?.localName === 'par' ? findParent(timing, wrapper) : undefined;
  removeNode(parent ?? wrapper, parent ? wrapper : animation);
  removeEmptyInteractiveGate(timing,gate);
  const groupId = attribute(animation, 'grpId');
  if (!groupId) return;
  const shapeId = attribute(firstDescendant(firstDescendant(animation, 'cBhvr'), 'spTgt'), 'spid');
  const buildList = firstChild(timing, 'bldLst');
  if (allDescendants(timing).some(node => node.name.localName === 'cTn' && attribute(node, 'grpId') === groupId)) return;
  for (const build of elementChildren(buildList, 'bldP')) {
    if (attribute(build, 'grpId') === groupId && attribute(build, 'spid') === shapeId) removeNode(buildList, build);
  }
  if (buildList && !elementChildren(buildList).length) removeNode(timing, buildList);
}

function removeEmptyTiming(slideRoot, timing) {
  const rootChildren = firstDescendant(timing, 'childTnLst');
  if (elementChildren(rootChildren).length > 0) return;
  removeNode(slideRoot, timing);
}

export function applyPptxCommentEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const commentId = validatedId(command.commentId, 'commentId');
  for (const relationship of context.slide.relationships.filter(({ type }) => type === `${context.inspection.profile.documentRelationships}/comments`)) {
    if (relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) continue;
    const document = parseOoxmlXml(readArchiveText(entries, relationship.resolvedTarget), relationship.resolvedTarget);
    const documentRoot = root(document);
    const comment = descendants(documentRoot, 'cm').find((element) =>
      (attribute(element, 'id') ?? attribute(element, 'idx')) === commentId
      && (command.authorId === undefined || attribute(element, 'authorId') === command.authorId));
    if (!comment) continue;
    if (command.kind === 'presentation.deleteComment') {
      const parent = findParent(documentRoot, comment);
      if (!parent) throw new Error(`PPTX comment parent was not found: ${commentId}`);
      removeNode(parent, comment);
    } else {
      const updatesText = command.text !== undefined;
      const updatesPosition = command.x !== undefined || command.y !== undefined;
      const updatesDate = command.createdAt !== undefined;
      if (!updatesText && !updatesPosition && !updatesDate) throw new TypeError('PPTX comment update must change text, position, or createdAt');
      if ((command.x === undefined) !== (command.y === undefined)) throw new TypeError('PPTX comment position update requires both x and y');
      if (updatesText) {
        const text = string(command.text, 'text');
        const directText = firstChild(comment, 'text');
        const textElements = directText ? [directText] : descendants(comment, 't');
        if (textElements.length === 0) {
          comment.children.push(ooxmlElement(ooxmlName(comment.name.prefix, 'text', comment.name.namespaceUri), [], [{ kind: 'text', value: text }]));
        } else {
          setElementText(textElements[0], text);
          for (const extra of textElements.slice(1)) setElementText(extra, '');
        }
      }
      if (updatesPosition) {
        const position = firstChild(comment, 'pos') ?? ooxmlElement(ooxmlName(comment.name.prefix, 'pos', comment.name.namespaceUri));
        if (!firstChild(comment, 'pos')) comment.children.unshift(position);
        setOoxmlAttribute(position, ooxmlName('', 'x', ''), String(nonnegativeInteger(command.x, 'comment x')));
        setOoxmlAttribute(position, ooxmlName('', 'y', ''), String(nonnegativeInteger(command.y, 'comment y')));
      }
      if (updatesDate) setOoxmlAttribute(comment, ooxmlName('', 'dt', ''), commentTimestamp(command.createdAt));
    }
    writeArchiveText(entries, relationship.resolvedTarget, serializeOoxmlXml(document));
    return;
  }
  throw new Error(`PPTX comment was not found: ${commentId}`);
}

export function applyPptxAddCommentEdit(entries, command, options = {}) {
  const context = slideEditContext(entries, command.slideId);
  const text = nonemptyString(command.text, 'comment text');
  const x = nonnegativeInteger(command.x, 'comment x');
  const y = nonnegativeInteger(command.y, 'comment y');
  const authorName = nonemptyString(command.authorName, 'comment author name');
  const authorInitials = nonemptyString(command.authorInitials, 'comment author initials');
  const createdAt = commentTimestamp(command.createdAt, options.clock);
  const comments = pptxCommentDocuments(entries, context.inspection);
  const authors = ensureCommentAuthorsPart(entries, context);
  const author = selectCommentAuthor(authors.root, comments, { name: authorName, initials: authorInitials });
  const index = nextCommentIndex(author.element, comments, author.id);
  setOoxmlAttribute(author.element, ooxmlName('', 'lastIdx', ''), index);
  const target = ensureSlideCommentsPart(entries, context);
  target.root.children.push(createCommentElement(context.inspection.profile, {
    authorId: author.id,
    createdAt,
    index,
    text,
    x,
    y,
  }));
  writeArchiveText(entries, authors.partPath, serializeOoxmlXml(authors.document));
  writeArchiveText(entries, target.partPath, serializeOoxmlXml(target.document));
}

export function applyPptxCommentAuthorEdit(entries, command) {
  const inspection = inspectPptxPackage(entries);
  const part = inspection.parts.commentAuthors;
  if (!part?.partPath || !entries.has(part.partPath)) {
    throw new Error('PPTX comment author part was not found');
  }
  const authorId = validatedId(command.authorId, 'authorId');
  const name = nonemptyString(command.name, 'comment author name');
  const initials = nonemptyString(command.initials, 'comment author initials');
  const presence = legacyCommentAuthorPresenceCommand(command);
  const document = parseOoxmlXml(readArchiveText(entries, part.partPath), part.partPath);
  const author = elementChildren(root(document), 'cmAuthor')
    .find((element) => attribute(element, 'id') === authorId);
  if (!author) throw new Error(`PPTX comment author was not found: ${authorId}`);
  setOoxmlAttribute(author, ooxmlName('', 'name', ''), name);
  setOoxmlAttribute(author, ooxmlName('', 'initials', ''), initials);
  if (presence !== undefined) updateLegacyCommentAuthorPresence(author, presence);
  writeArchiveText(entries, part.partPath, serializeOoxmlXml(document));
}

function legacyCommentAuthorPresenceCommand(command) {
  const hasUserId = command.userId !== undefined;
  const hasProviderId = command.providerId !== undefined;
  if (hasUserId !== hasProviderId) {
    throw new TypeError('PPTX legacy comment author presence requires both userId and providerId');
  }
  if (!hasUserId) return undefined;
  if (command.userId === null || command.providerId === null) {
    if (command.userId !== null || command.providerId !== null) {
      throw new TypeError('PPTX legacy comment author presence userId and providerId must both be null when clearing');
    }
    return null;
  }
  return Object.freeze({
    userId: nonemptyString(command.userId, 'comment author presence userId'),
    providerId: nonemptyString(command.providerId, 'comment author presence providerId'),
  });
}

function updateLegacyCommentAuthorPresence(author, presence) {
  const namespaceUri = author.name.namespaceUri;
  let extensionList = firstChildInNamespace(author, 'extLst', namespaceUri);
  let extensions = elementChildrenInNamespace(extensionList, 'ext', namespaceUri)
    .filter((extension) => attribute(extension, 'uri') === LEGACY_COMMENT_PRESENCE_EXTENSION_URI);
  if (extensions.length > 1) throw new Error('PPTX legacy comment author has duplicate presence extensions');
  let extension = extensions[0];
  const existing = extension
    ? elementChildrenInNamespace(extension, 'presenceInfo', OOXML_NAMESPACE.powerpoint2012)
    : [];
  if (existing.length > 1) throw new Error('PPTX legacy comment author has duplicate presenceInfo elements');

  if (presence === null) {
    if (existing[0]) removeNode(extension, existing[0]);
    if (extension && elementChildren(extension).length === 0) removeNode(extensionList, extension);
    if (extensionList && elementChildren(extensionList).length === 0) removeNode(author, extensionList);
    return;
  }

  if (!extensionList) {
    extensionList = ooxmlElement(ooxmlName(author.name.prefix, 'extLst', namespaceUri));
    author.children.push(extensionList);
  }
  if (!extension) {
    extension = ooxmlElement(ooxmlName(author.name.prefix, 'ext', namespaceUri), [
      { name: ooxmlName('', 'uri', ''), value: LEGACY_COMMENT_PRESENCE_EXTENSION_URI },
    ]);
    extensionList.children.push(extension);
  }
  const node = existing[0] ?? ooxmlElement(ooxmlName('p15', 'presenceInfo', OOXML_NAMESPACE.powerpoint2012), [
    { name: ooxmlName('xmlns', 'p15', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.powerpoint2012 },
  ]);
  if (!existing[0]) extension.children.push(node);
  setOoxmlAttribute(node, ooxmlName('', 'userId', ''), presence.userId);
  setOoxmlAttribute(node, ooxmlName('', 'providerId', ''), presence.providerId);
}

function pptxCommentDocuments(entries, inspection) {
  const partPaths = new Set(inspection.parts.slides.flatMap(({ relationships }) => relationships
    .filter(({ type, targetMode, resolvedTarget }) => type === `${inspection.profile.documentRelationships}/comments`
      && targetMode === 'Internal' && entries.has(resolvedTarget))
    .map(({ resolvedTarget }) => resolvedTarget)));
  return [...partPaths].map((partPath) => {
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    return { partPath, document, root: root(document) };
  });
}

function ensureCommentAuthorsPart(entries, context) {
  const existing = context.inspection.parts.commentAuthors;
  if (existing) {
    const document = parseOoxmlXml(readArchiveText(entries, existing.partPath), existing.partPath);
    return { partPath: existing.partPath, document, root: root(document) };
  }
  const profile = context.inspection.profile;
  const directory = path.posix.dirname(context.inspection.parts.presentation);
  const preferredPart = path.posix.join(directory, 'commentAuthors.xml');
  const partPath = entries.has(preferredPart) ? allocatePart(entries, directory, 'commentAuthors', '.xml') : preferredPart;
  const document = presentationDocument(profile, 'cmAuthorLst');
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: COMMENT_AUTHORS_CONTENT_TYPE } });
  const presentationRelationships = pptxRelationshipsFor(
    context.inspection.packageModel,
    context.inspection.parts.presentation,
  );
  updateOoxmlRelationships(entries, context.inspection.parts.presentation, { upsert: [{
    id: allocateRelationshipId(presentationRelationships),
    type: `${profile.documentRelationships}/commentAuthors`,
    target: relativeTarget(context.inspection.parts.presentation, partPath),
    targetMode: 'Internal',
  }] });
  return { partPath, document, root: root(document) };
}

function selectCommentAuthor(authorRoot, commentDocuments, identity) {
  const authorElements = elementChildren(authorRoot, 'cmAuthor');
  const matching = authorElements.find((element) => (
    attribute(element, 'name') === identity.name && attribute(element, 'initials') === identity.initials
  ));
  if (matching) return { id: attribute(matching, 'id'), element: matching };
  const declaredIds = new Set(authorElements.map((element) => attribute(element, 'id')).filter(Boolean));
  const referencedIds = new Set(commentDocuments.flatMap(({ root: commentRoot }) => descendants(commentRoot, 'cm')
    .map((comment) => attribute(comment, 'authorId')).filter(Boolean)));
  let id;
  if (authorElements.length === 0 && referencedIds.size > 0) {
    id = [...referencedIds].sort(compareNumericText)[0];
  } else {
    id = allocateNumericTextIdentity(new Set([...declaredIds, ...referencedIds]));
  }
  const element = ooxmlElement(ooxmlName(authorRoot.name.prefix, 'cmAuthor', authorRoot.name.namespaceUri), [
    { name: ooxmlName('', 'id', ''), value: id },
    { name: ooxmlName('', 'name', ''), value: identity.name },
    { name: ooxmlName('', 'initials', ''), value: identity.initials },
    { name: ooxmlName('', 'lastIdx', ''), value: '0' },
    { name: ooxmlName('', 'clrIdx', ''), value: String(Number(id) % 10) },
  ]);
  authorRoot.children.push(element);
  return { id, element };
}

function nextCommentIndex(author, commentDocuments, authorId) {
  const values = [attribute(author, 'lastIdx'), ...commentDocuments.flatMap(({ root: commentRoot }) => descendants(commentRoot, 'cm')
    .filter((comment) => attribute(comment, 'authorId') === authorId)
    .map((comment) => attribute(comment, 'idx')))]
    .map(Number)
    .filter((value) => Number.isSafeInteger(value) && value >= 0);
  return String(Math.max(0, ...values) + 1);
}

function ensureSlideCommentsPart(entries, context) {
  const relationships = context.slide.relationships.filter(({ type }) => type === `${context.inspection.profile.documentRelationships}/comments`);
  if (relationships.length > 1) throw new Error(`PPTX slide has multiple comment relationships: ${context.slide.partPath}`);
  if (relationships.length === 1) {
    const relationship = relationships[0];
    if (relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) {
      throw new Error(`PPTX slide comment relationship is invalid: ${context.slide.partPath}`);
    }
    const document = parseOoxmlXml(readArchiveText(entries, relationship.resolvedTarget), relationship.resolvedTarget);
    return { partPath: relationship.resolvedTarget, document, root: root(document) };
  }
  const profile = context.inspection.profile;
  const directory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'comments');
  const partPath = allocatePart(entries, directory, 'comments', '.xml');
  const document = presentationDocument(profile, 'cmLst');
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: COMMENTS_CONTENT_TYPE } });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id: allocateRelationshipId(context.slide.relationships),
    type: `${profile.documentRelationships}/comments`,
    target: relativeTarget(context.slide.partPath, partPath),
    targetMode: 'Internal',
  }] });
  return { partPath, document, root: root(document) };
}

function presentationDocument(profile, localName) {
  const xmlns = 'http://www.w3.org/2000/xmlns/';
  return {
    kind: 'document',
    declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' },
    children: [ooxmlElement(ooxmlName('p', localName, profile.presentationml), [
      { name: ooxmlName('xmlns', 'p', xmlns), value: profile.presentationml },
    ])],
  };
}

function createCommentElement(profile, comment) {
  return ooxmlElement(ooxmlName('p', 'cm', profile.presentationml), [
    { name: ooxmlName('', 'authorId', ''), value: comment.authorId },
    { name: ooxmlName('', 'dt', ''), value: comment.createdAt },
    { name: ooxmlName('', 'idx', ''), value: comment.index },
  ], [
    ooxmlElement(ooxmlName('p', 'pos', profile.presentationml), [
      { name: ooxmlName('', 'x', ''), value: String(comment.x) },
      { name: ooxmlName('', 'y', ''), value: String(comment.y) },
    ]),
    ooxmlElement(ooxmlName('p', 'text', profile.presentationml), [], [{ kind: 'text', value: comment.text }]),
  ]);
}

function commentTimestamp(value, clock) {
  const candidate = value === undefined ? clock?.now?.() : new Date(nonemptyString(value, 'comment createdAt'));
  if (!(candidate instanceof Date) || !Number.isFinite(candidate.valueOf())) throw new TypeError('PPTX comment createdAt must be a valid date-time');
  return candidate.toISOString();
}

function allocateNumericTextIdentity(ids) {
  let candidate = 0;
  while (ids.has(String(candidate))) candidate += 1;
  return String(candidate);
}

function compareNumericText(left, right) {
  const numeric = Number(left) - Number(right);
  return Number.isFinite(numeric) && numeric !== 0 ? numeric : left.localeCompare(right);
}

export { mediaShapeKind, removeAnimationsForShape };
