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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationDrawing, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { pptxNumericLabel,pptxNumberProperty } from '@mokrew/pptx-shared/pptx-timeline';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxLocalReferenceId, pptxTimingNodeReference } from '../ast/timingReferences.js';
import { type PptxAnimationDefinition, ANIMATION_TRIGGER_NODE_TYPES, PPTX_EDITABLE_ANIMATIONS } from '../presentation/editorConstants.js';
import { validatePptxAnimationSettings } from '../presentation/animationSettings.js';
import {
  allDescendants, attribute, descendants, elementChildren, elementText, findParent,
  firstChild, firstDescendant, insertBeforeNamedChildren, nonemptyString,
  nonnegativeInteger, removeNode, validatedId,
} from '../presentation/editorXmlSupport.js';

type EffectSettings = ReturnType<typeof validatePptxAnimationSettings>;
type AnimationBehavior = PptxAnimationDefinition & { effectSettings: EffectSettings };
type NewAnimation = AnimationBehavior & {
  animationId?: string; behaviorTimeNodeId?: string; shapeId: string;
  delayMs: number; durationMs: number; trigger: keyof typeof ANIMATION_TRIGGER_NODE_TYPES; triggerShapeId?: string;
  mediaBookmarkTrigger?: ReturnType<typeof validateAnimationMediaBookmarkTrigger>;
};
type TimingContext = {
  inspection: { profile: Pick<PresentationNamespaces, 'presentationml' | 'drawingml'> };
  slideRoot: OoxmlXmlElement;
};
type AnimationContext = TimingContext & {
  hasTextShape(id: string): boolean;
  requireMediaBookmark(shapeId: string, name: string): void;
} & (
  { requireShape(id: string, purpose?: string): OoxmlXmlElement; textOf?: undefined } |
  { requireShape(id: string, purpose?: string): PresentationDrawing; textOf(id: string): string | undefined }
);

export function applyPptxTimingTreeEdit(context: AnimationContext, command: PresentationEdit, previous?: import('../ast/timingModel.js').ProjectedAnimation) {
  if (command.kind === 'presentation.removeAnimation') {
    removeAnimationById(context.slideRoot, validatedId(command.animationId, 'animationId'));
  } else if (command.kind === 'presentation.updateAnimation') {
    updateAnimation(context, command, previous);
  } else if (command.kind === 'presentation.moveAnimation') {
    moveAnimation(context, command);
  } else if (command.kind === 'presentation.addAnimation') {
    const shapeId = validatedId(command.shapeId, 'shapeId');
    context.requireShape(shapeId);
    const preset = nonemptyString(command.preset, 'preset');
    const definition = effectDefinition(preset, command.presetSubtype);
    validateEffectTarget(context,definition,shapeId);
    const delayMs = command.delayMs === undefined ? 0 : nonnegativeInteger(command.delayMs, 'delayMs');
    const durationMs = command.durationMs === undefined ? (['crawl-in','crawl-out'].includes(preset) ? 2500 : 500) : nonnegativeInteger(command.durationMs, 'durationMs');
    const trigger = animationTrigger(command.trigger);
    const mediaBookmarkTrigger = validateAnimationMediaBookmarkTrigger(context, command, trigger);
    const triggerShapeId = animationTriggerShape(context, trigger, command.triggerShapeId ?? undefined);
    const effectSettings = validatePptxAnimationSettings({
      ...(definition.effect === 'color' ? { color: '#D97634' } : {}),
      ...(definition.effect === 'path' ? { motionPath: 'M 0 0 L 0.25 0 E' } : {}),
      ...command,
    }, preset);
    const addedId = addNativeAnimation(context, omitUndefined({
      shapeId, delayMs, durationMs, trigger, mediaBookmarkTrigger,
      triggerShapeId, effectSettings,
      animationId: command.animationId,
      behaviorTimeNodeId: command.behaviorTimeNodeId,
      ...definition,
    }));
    if (command.position !== undefined) moveAnimation(context, { kind: 'presentation.moveAnimation',
      animationId: addedId,
      position: command.position,
    });
  } else throw new Error(`Unsupported PPTX animation command: ${command.kind}`);
  if (command.kind === 'presentation.moveAnimation' || command.kind === 'presentation.removeAnimation'
    || command.trigger !== undefined || command.triggerShapeId !== undefined) {
    joinAdjacentMainSequences(firstChild(context.slideRoot,'timing'));
  }
}

export function ensureTimingRoot(context: TimingContext) {
  const p = context.inspection.profile.presentationml;
  let timing = firstChild(context.slideRoot, 'timing');
  if (!timing) {
    timing = ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'timing', p), [], [
      ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'tnLst', p), [], [
        ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'par', p), [], [
          ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cTn', p), [
            { name: ooxmlName('', 'id', ''), value: '1' },
            { name: ooxmlName('', 'dur', ''), value: 'indefinite' },
            { name: ooxmlName('', 'restart', ''), value: 'never' },
            { name: ooxmlName('', 'nodeType', ''), value: 'tmRoot' },
          ], [ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'childTnLst', p))]),
        ]),
      ]),
    ]);
    insertBeforeNamedChildren(context.slideRoot, timing, ['extLst']);
  }
  // Some presentations retain an empty tmRoot after removing its last effect. Never
  // substitute a descendant list from a media/interactive branch.
  const root = firstChild(firstChild(firstChild(timing, 'tnLst'), 'par'), 'cTn');
  let rootChildren = firstChild(root, 'childTnLst');
  if (root && !rootChildren && attribute(root, 'nodeType') === 'tmRoot') {
    rootChildren = ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'childTnLst', p));
    insertBeforeNamedChildren(root, rootChildren, ['subTnLst']);
  }
  if (!rootChildren) throw new Error('PPTX timing tree has no root child time-node list');
  return { timing, rootChildren };
}

// Media and animation commands share one immutable timing tree in the slide AST.
// Only change the requested values, preserving unrecognised starts and repeats.
export function applyPptxMediaTiming(context: TimingContext, media: Pick<PresentationDrawing, 'id' | 'type' | 'playback'>, previous: PresentationDrawing['playback']) {
  const { id: shapeId, type: kind, playback } = media;
  const pml = context.inspection.profile.presentationml;
  const parentTiming = firstChild(context.slideRoot, 'timing');
  const targets = allDescendants(parentTiming).filter(node => node.name.namespaceUri === pml
    && node.name.localName === kind
    && attribute(firstChild(firstChild(firstChild(node, 'cMediaNode'), 'tgtEl'), 'spTgt'), 'spid') === shapeId);
  if (!playback) {
    for (const node of targets) removeNode(findParent(parentTiming, node), node);
    if (targets.length) removeEmptyTiming(context.slideRoot, parentTiming);
    return;
  }
  let mediaNode = targets[0];
  if (!mediaNode) {
    const { timing, rootChildren } = ensureTimingRoot(context);
    mediaNode = createMediaTimingNode(context, kind, shapeId, timing);
    rootChildren.children.push(mediaNode);
    previous = undefined;
  }
  const common = firstChild(mediaNode, 'cMediaNode');
  const timeNode = firstChild(common, 'cTn');
  if (!common || !timeNode) throw new Error(`PPTX ${kind} timing node is malformed: ${shapeId}`);
  if (playback.volume !== previous?.volume) setOoxmlAttribute(common, ooxmlName('', 'vol', ''), String(Math.round(playback.volume * 1000)));
  if (playback.muted !== previous?.muted) setOoxmlAttribute(common, ooxmlName('', 'mute', ''), playback.muted ? '1' : '0');
  if (playback.playAcrossSlides !== previous?.playAcrossSlides) setOoxmlAttribute(common, ooxmlName('', 'numSld', ''), String(playback.playAcrossSlides));
  if (playback.showWhenStopped !== previous?.showWhenStopped) setOoxmlAttribute(common, ooxmlName('', 'showWhenStopped', ''), playback.showWhenStopped ? '1' : '0');
  if (playback.loop !== previous?.loop) {
    const loop = playback.loop;
    const count = playback.repeatTimes !== undefined
      ? String(Math.round(playback.repeatTimes * 1000))
      : playback.repeatCountIndefinite || (loop && !playback.repeatDurationIndefinite) ? 'indefinite' : undefined;
    const duration = playback.repeatDurationIndefinite ? 'indefinite'
      : playback.repeatDurationMs === undefined ? undefined : String(playback.repeatDurationMs);
    setOoxmlAttribute(timeNode, ooxmlName('', 'repeatCount', ''), count);
    setOoxmlAttribute(timeNode, ooxmlName('', 'repeatDur', ''), duration);
  }
  if (playback.rewind !== previous?.rewind) setOoxmlAttribute(timeNode, ooxmlName('', 'fill', ''), playback.rewind ? 'remove' : 'hold');
  if (playback.fullScreen !== previous?.fullScreen) setOoxmlAttribute(mediaNode, ooxmlName('', 'fullScrn', ''), playback.fullScreen ? '1' : '0');
  if (playback.narration !== previous?.narration) setOoxmlAttribute(mediaNode, ooxmlName('', 'isNarration', ''), playback.narration ? '1' : '0');
  if (playback.autoplay !== previous?.autoplay || playback.startDelayMs !== previous?.startDelayMs) {
    const auto = playback.autoplay === undefined || playback.autoplay;
    const startDelay = playback.startDelayMs ?? 0;
    const p = context.inspection.profile.presentationml;
    const name = (value: string) => ooxmlName(context.slideRoot.name.prefix, value, p);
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
}

function createMediaTimingNode(context: TimingContext, kind: string, shapeId: string, timing: OoxmlXmlElement) {
  const p = context.inspection.profile.presentationml;
  return ooxmlElement(ooxmlName(context.slideRoot.name.prefix, kind, p), [], [
    ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cMediaNode', p), [
      { name: ooxmlName('', 'vol', ''), value: '50000' },
      { name: ooxmlName('', 'mute', ''), value: '0' },
      { name: ooxmlName('', 'numSld', ''), value: '1' },
      { name: ooxmlName('', 'showWhenStopped', ''), value: '1' },
    ], [
      ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cTn', p), [
        { name: ooxmlName('', 'id', ''), value: allocateTimeNodeId(timing) },
        { name: ooxmlName('', 'dur', ''), value: 'indefinite' },
        { name: ooxmlName('', 'fill', ''), value: 'hold' },
      ]),
      ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'tgtEl', p), [], [
        ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'spTgt', p), [{ name: ooxmlName('', 'spid', ''), value: shapeId }]),
      ]),
    ]),
  ]);
}

function addNativeAnimation(context: AnimationContext, animation: NewAnimation) {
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
  const target = () => ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'tgtEl', p), [], [
    ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'spTgt', p), [
      { name: ooxmlName('', 'spid', ''), value: animation.shapeId },
    ]),
  ]);
  const behaviorTime = () => ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cTn', p), [
    { name: ooxmlName('', 'id', ''), value: behaviorId },
    { name: ooxmlName('', 'dur', ''), value: String(animation.durationMs) },
    { name: ooxmlName('', 'fill', ''), value: 'hold' },
  ]);
  const reserved=[firstId,behaviorId];
  const behaviors = createBehaviors(context, animation, behaviorTime(), target(), () => {
    const id=allocateTimeNodeId(timing,reserved);
    reserved.push(id);
    return id;
  });
  const effect = ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cTn', p), [
      { name: ooxmlName('', 'id', ''), value: firstId },
      { name: ooxmlName('', 'dur', ''), value: String(animation.durationMs) },
      { name: ooxmlName('', 'fill', ''), value: 'hold' },
      { name: ooxmlName('', 'presetID', ''), value: String(animation.presetId) },
      { name: ooxmlName('', 'presetClass', ''), value: animation.presetClass },
      { name: ooxmlName('', 'presetSubtype', ''), value: String(animation.presetSubtype ?? 0) },
      { name: ooxmlName('', 'nodeType', ''), value: ANIMATION_TRIGGER_NODE_TYPES[animation.trigger] },
    ], [
      ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'stCondLst', p), [], [
        ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cond', p), [
          { name: ooxmlName('', 'delay', ''), value: String(animation.delayMs) },
        ], animation.mediaBookmarkTrigger ? [createAnimationMediaBookmarkTarget(context, animation.mediaBookmarkTrigger)] : []),
      ]),
      ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'childTnLst', p), [], behaviors),
    ]);
  setAnimationPacing(effect, animation.effectSettings);
  setTextInterval(context,effect,animation.shapeId,animation.effectSettings.textIntervalMs);
  setAnimationTextBuild(context, timing, effect, animation.shapeId, animation.effectSettings.paragraphBuild);
  setParagraphTarget(context,effect,animation.shapeId,animation.effectSettings);
  rootChildren.children.push(ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'par', p), [], [effect]));
  if (animation.triggerShapeId) setInteractiveAnimationGate(context,timing,effect,animation.triggerShapeId);
  else if (!animation.mediaBookmarkTrigger) attachMainEffect(context, timing, effect);
  return firstId;
}

// A playback engine can discard a preset attached directly to tmRoot when it rewrites a
// slide. Store the native sequence, click group and navigation conditions
// on the editable tree so reads, clipboard and both compilers see the same IDs.
function attachMainEffect(context: AnimationContext, timing: OoxmlXmlElement | undefined, effect: OoxmlXmlElement) {
  const root = firstDescendant(timing, 'childTnLst');
  const branch = findParent(timing, effect);
  if (!branch || !root) return;
  const index = root.children.indexOf(branch);
  if (index < 0 || branch.name.localName !== 'par' || elementChildren(branch).length !== 1) return;
  const node = (local: string, fields: Record<string, string> = {}, children: OoxmlXmlElement[] = []) => ooxmlElement(
    ooxmlName(context.slideRoot.name.prefix, local, context.inspection.profile.presentationml),
    Object.entries(fields).map(([key, value]) => ({ name: ooxmlName('', key, ''), value })), children);
  const navigation = (list: string, evt: string) => node(list, {}, [
    node('cond', { evt, delay: '0' }, [node('tgtEl', {}, [node('sldTgt')])]),
  ]);
  const siblings = elementChildren(root);
  const previous = siblings[siblings.indexOf(branch) - 1];
  const precedingTime = firstChild(previous, 'cTn');
  let groups = previous?.name.localName === 'seq' && attribute(precedingTime, 'nodeType') === 'mainSeq'
    ? firstChild(precedingTime, 'childTnLst') : undefined;
  if (!groups) {
    groups = node('childTnLst');
    const main = node('cTn', { id: allocateTimeNodeId(timing), dur: 'indefinite', nodeType: 'mainSeq' }, [groups]);
    root.children.splice(index, 0, node('seq', { concurrent: '1', nextAc: 'seek' }, [
      main, navigation('prevCondLst', 'onPrev'), navigation('nextCondLst', 'onNext'),
    ]));
  }
  const hold = (list: OoxmlXmlElement, delay: string) => {
    const nested = node('childTnLst');
    list.children.push(node('par', {}, [node('cTn', { id: allocateTimeNodeId(timing), fill: 'hold' }, [
      node('stCondLst', {}, [node('cond', { delay })]), nested,
    ])]));
    return nested;
  };
  const start = attribute(effect, 'nodeType');
  const last = firstChild(elementChildren(groups).at(-1), 'cTn');
  let phases = start !== 'clickEffect' && isHoldGroup(last) ? firstChild(last, 'childTnLst') : undefined;
  if (!phases) phases = hold(groups, start === 'clickEffect' ? 'indefinite' : '0');
  const phase = firstChild(elementChildren(phases).at(-1), 'cTn');
  let list = start === 'withEffect' && isHoldGroup(phase) ? firstChild(phase, 'childTnLst') : undefined;
  if (!list) {
    const delay = start === 'afterEffect' && phase ? animationNodes(phase).reduce((max, item) =>
      Math.max(max, Number(attribute(firstChild(firstChild(item, 'stCondLst'), 'cond'), 'delay') ?? 0)
        + Number(attribute(item, 'dur') ?? 0)), 0) : 0;
    list = hold(phases, Number.isFinite(delay) ? String(delay) : '0');
  }
  removeNode(root, branch);
  list.children.push(branch);
  ensureInteractiveFadeVisibility(context, timing, effect);
}

function isHoldGroup(time: OoxmlXmlElement | undefined) {
  return !!time && attribute(time, 'fill') === 'hold' && time.attributes.every(item => ['id','fill'].includes(item.name.localName))
    && elementChildren(time).length === 2 && !!firstChild(time, 'childTnLst')
    && elementChildren(firstChild(time, 'stCondLst'), 'cond').length === 1;
}

function effectDefinition(preset: string, subtype?: number) {
  if (!Object.hasOwn(PPTX_EDITABLE_ANIMATIONS,preset)) throw new TypeError(`PPTX animation preset is unsupported: ${preset}`);
  const definition=PPTX_EDITABLE_ANIMATIONS[preset];
  if (!definition) throw new TypeError('Unknown PPTX animation preset');
  if (subtype===undefined) return definition;
  if (!['fly-in','crawl-in','fly-out','crawl-out'].includes(preset) || ![1,2,3,4,6,8,9,12].includes(subtype)) {
    throw new TypeError('PPTX directional animation requires a supported presetSubtype');
  }
  return {...definition,presetSubtype:subtype};
}

function validateEffectTarget(context: AnimationContext,definition: PptxAnimationDefinition,shapeId: string) {
  if (!definition.textOnly)return;
  const text=context.textOf?context.textOf(shapeId):descendants(firstChild(context.requireShape(shapeId),'txBody'),'t').map(elementText).join('');
  if(definition.effect==='count-up'&&!pptxNumericLabel(text))throw new TypeError('PPTX counter requires one numeric label');
  if (!context.hasTextShape(shapeId)||!text?.trim()) throw new TypeError('PPTX animation requires a text shape');
}

const trackNames=Object.freeze({
  x:'ppt_x',y:'ppt_y',stageY:'ppt_y',scaleX:'ppt_w',scaleY:'ppt_h',rotate:'r',opacity:'style.opacity',
});
function trackName(type: string) {
  const name = Object.entries(trackNames).find(([key]) => key === type)?.[1];
  if (!name) throw new TypeError('Invalid PPTX animation track ' + type);
  return name;
}
function trackValue(type: string,value: number) {
  if (type==='x'||type==='y') return '#ppt_'+type+'+('+value+')*#ppt_'+(type==='x'?'w':'h');
  if (type==='stageY') return '#ppt_y+('+value+')';
  if (type==='scaleX'||type==='scaleY') return '#'+trackNames[type]+'*('+value+')';
  return String(value);
}

// Every editable component owns a cBhvr ID and an exact copy of the target,
// including any paragraph range. All value lists use PML's 0..100000 clock.
function createTrackBehaviors(context: AnimationContext, animation: AnimationBehavior, time: OoxmlXmlElement, target: OoxmlXmlElement, nextId: () => string) {
  const namespace=context.inspection.profile.presentationml;
  const p=(key: string,attrs: Record<string, string | number>={},children: OoxmlXmlNode[]=[])=>ooxmlElement(ooxmlName(context.slideRoot.name.prefix,key,namespace),
    Object.entries(attrs).map(([key,value])=>({name:ooxmlName('',key,''),value:String(value)})),children);
  const nodes: OoxmlXmlElement[]=[];
  const common=(key: string)=>{
    const clock=nodes.length?cloneOoxmlNode(time):time;
    if(nodes.length)setOoxmlAttribute(clock,ooxmlName('','id',''),nextId());
    return p('cBhvr',{additive:'base'},[clock,nodes.length?cloneOoxmlNode(target):target,
      p('attrNameLst',{},[p('attrName',{},[{kind:'text',value:key}])])]);
  };
  if(animation.colorAttribute) nodes.push(createSpecialAnimation(context,animation,time,target));
  if(animation.tint) {
    const [hue,sat,lum]=animation.tint;
    nodes.push(p('animClr',{clrSpc:'hsl',dir:'cw'},[
      common('fillcolor'),p('by',{},[p('hsl',{h:hue*60000,s:sat*1000,l:lum*1000})]),
    ]));
  }
  if(animation.style) {
    const [key,value]=animation.style;
    nodes.push(p('set',{},[common(key),p('to',{},[p('strVal',{val:value})])]));
  }
  for (const [type,values] of Object.entries(animation.tracks??{})) {
    const items=values.map((value,index)=>p('tav',{tm:Math.round(100000*index/(values.length-1))},
      [p('val',{},[p('strVal',{val:trackValue(type,value)})])]));
    nodes.push(p('anim',{calcmode:'lin',valueType:'num'},[common(trackName(type)),p('tavLst',{},items)]));
  }
  return nodes;
}

function createBehaviors(context: AnimationContext, animation: AnimationBehavior, time: OoxmlXmlElement, target: OoxmlXmlElement, nextId: () => string) {
  if(animation.tracks||animation.tint||animation.style) return createTrackBehaviors(context,animation,time,target,nextId);
  const first=createBehavior(context,animation,time,target);
  const flags=animation.presetSubtype ?? 0;
  if (!['fly-in','crawl-in','fly-out','crawl-out'].includes(animation.effect) || !(flags&5) || !(flags&10)) return [first];
  const companionTime=cloneOoxmlNode(time);
  setOoxmlAttribute(companionTime,ooxmlName('','id',''),nextId());
  return [first,createBehavior(context,{...animation,presetSubtype:flags&5},companionTime,cloneOoxmlNode(target))];
}

function createBehavior(context: AnimationContext, animation: AnimationBehavior, time: OoxmlXmlElement, target: OoxmlXmlElement) {
  const p=context.inspection.profile.presentationml;
  return animation.effect === 'fade' || animation.filter
    ? ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'animEffect', p), [
      { name: ooxmlName('', 'transition', ''), value: animation.presetClass === 'exit' ? 'out' : 'in' },
      { name: ooxmlName('', 'filter', ''), value: animation.filter ?? 'fade' },
      ...(animation.effect==='count-up'?[{name:ooxmlName('','prLst',''),value:pptxNumberProperty}]:[]),
    ], [ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cBhvr', p), [], [time, target])])
    : animation.effect === 'color' || animation.effect === 'path' || ['fly-in','crawl-in','fly-out','crawl-out'].includes(animation.effect)
      ? createSpecialAnimation(context, animation, time, target)
      : ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'set', p), [], [
      ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cBhvr', p), [], [
        time,
        target,
        ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'attrNameLst', p), [], [
          ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'attrName', p), [], [{ kind: 'text', value: 'style.visibility' }]),
        ]),
      ]),
      ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'to', p), [], [
        ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'strVal', p), [{ name: ooxmlName('', 'val', ''), value: animation.presetClass==='exit'?'hidden':'visible' }]),
      ]),
    ]);
}

// Retain the effect's trigger group, timing ID, build and precise text target.
// Do not reinterpret composite or vendor-specific effects as a single action.
function replaceEffect(context: AnimationContext,timing: OoxmlXmlElement | undefined,animation: OoxmlXmlElement,previous: import('../ast/timingModel.js').ProjectedAnimation,command: PresentationEdit) {
  const preset=command.preset===undefined?previous.preset:nonemptyString(command.preset,'preset');
  const definition=effectDefinition(preset,command.presetSubtype);
  if (!previous.targetShapeId) throw new Error('PPTX animation has no shape target');
  validateEffectTarget(context,definition,previous.targetShapeId);
  const behaviors=firstChild(animation,'childTnLst');
  const items=elementChildren(behaviors);
  const [primary,_secondary]=items;
  const paired=items.length===2 && ['fly-in','crawl-in','fly-out','crawl-out'].includes(previous.preset)
    && items.every(item=>item.name.localName==='anim' && attribute(firstDescendant(item,'spTgt'),'spid')===previous.targetShapeId)
    && items.map(item=>elementText(firstDescendant(item,'attrName'))).join(',')==='ppt_x,ppt_y';
  const common=firstChild(primary,'cBhvr');
  const target=firstChild(common,'tgtEl');
  const time=firstChild(common,'cTn');
  const prior=PPTX_EDITABLE_ANIMATIONS[previous.preset];
  const expected: string[]=Object.keys(prior?.tracks??{}).map(trackName);
  if (prior?.style) expected.unshift(prior.style[0]);
  if (prior?.colorAttribute) expected.unshift(prior.colorAttribute);
  const knownProgram=expected.length===items.length&&items.every((item,index)=>
    attribute(firstDescendant(item,'spTgt'),'spid')===previous.targetShapeId&&
    elementText(firstDescendant(item,'attrName'))===expected[index]&&!firstDescendant(item,'stCondLst'));
  if (!behaviors || (!paired && !knownProgram && items.length!==1) || !Object.hasOwn(PPTX_EDITABLE_ANIMATIONS,previous.preset)
    || !target || !time || !previous.targetShapeId || items.some(item=>firstDescendant(item,'extLst'))) {
    throw new Error('PPTX cannot safely replace a composite animation');
  }
  const spare=items.slice(1).map(item=>attribute(firstDescendant(item,'cTn'),'id'));
  const reserved: string[]=[];
  const effectSettings=validatePptxAnimationSettings({
    ...(definition.effect==='color'?{color:previous.color??'#D97634'}:{}),
    ...(definition.effect==='path'?{motionPath:previous.motionPath??'M 0 0 L 0.25 0 E'}:{}),
    ...command,
  },preset);
  const replacements=createBehaviors(context,{...definition,effectSettings},time,target,()=>{
    const id=spare.shift()??allocateTimeNodeId(timing,reserved);
    reserved.push(id);
    return id;
  });
  if(spare.length && allDescendants(timing).some(node=>
    spare.includes(pptxTimingNodeReference(node,context.inspection.profile.presentationml)))) {
    throw new Error('PPTX secondary motion behavior is referenced by another timing condition');
  }
  for (const key of ['presetID','presetClass','presetSubtype'] as const) {
    const field=key==='presetID'?'presetId':key;
    setOoxmlAttribute(animation,ooxmlName('',key,''),String(definition[field]??0));
  }
  if(!attribute(animation,'dur'))setOoxmlAttribute(animation,ooxmlName('','dur',''),String(previous.durationMs??0));
  for(const item of items)removeNode(behaviors,item);
  behaviors.children.push(...replacements);
}

function createSpecialAnimation(context: AnimationContext, animation: AnimationBehavior, time: OoxmlXmlElement, target: OoxmlXmlElement) {
  const p = context.inspection.profile.presentationml;
  const name = (local: string) => ooxmlName(context.slideRoot.name.prefix, local, p);
  const attrs = (fields: Record<string, string>) => Object.entries(fields).map(([field, value]) => ({ name: ooxmlName('', field, ''), value }));
  const children = [time, target];
  if (['fly-in','crawl-in','fly-out','crawl-out'].includes(animation.effect)) {
    // Directions are bit flags for top, right, bottom and left. Diagonal
    // entrances animate both axes with parallel behavior nodes.
    const flags=animation.presetSubtype ?? 0;
    const horizontal=!!(flags&10);
    const axis=horizontal?'ppt_x':'ppt_y';
    const start=(flags&(horizontal?2:4)?'1+':'-')+(horizontal?'#ppt_w/2':'#ppt_h/2');
    const valueAt = (tm: string, val: string) => ooxmlElement(name('tav'), attrs({ tm }), [
      ooxmlElement(name('val'), [], [ooxmlElement(name('strVal'), attrs({ val }))]),
    ]);
    children.push(ooxmlElement(name('attrNameLst'), [], [
      ooxmlElement(name('attrName'), [], [{ kind: 'text', value: axis }]),
    ]));
    return ooxmlElement(name('anim'), attrs({ calcmode: 'lin', valueType: 'num' }), [
      ooxmlElement(name('cBhvr'), attrs({ additive: 'base' }), children),
      ooxmlElement(name('tavLst'), [], animation.presetClass==='exit' ? [valueAt('0','#'+axis),valueAt('100000',start)] : [valueAt('0', start), valueAt('100000', '#'+axis)]),
    ]);
  }
  if (animation.effect === 'path') {
    if (!animation.effectSettings.motionPath) throw new Error('Missing PPTX motion path');
    return ooxmlElement(name('animMotion'), attrs({ origin: 'layout', pathEditMode: 'relative', path: animation.effectSettings.motionPath }), [
      ooxmlElement(name('cBhvr'), [], children),
    ]);
  }
  children.push(ooxmlElement(name('attrNameLst'), [], [
    ooxmlElement(name('attrName'), [], [{ kind: 'text', value: animation.colorAttribute??'fillcolor' }]),
  ]));
  if (!animation.effectSettings.color) throw new Error('Missing PPTX animation color');
  return ooxmlElement(name('animClr'), attrs({ clrSpc: 'rgb', dir: 'cw' }), [
    ooxmlElement(name('cBhvr'), [], children),
    ooxmlElement(name('to'), [], [animationColor(context, animation.effectSettings.color)]),
  ]);
}

function animationColor(context: AnimationContext, rgb: string) {
  const drawing = context.inspection.profile.drawingml;
  return ooxmlElement(ooxmlName('a', 'srgbClr', drawing), [
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: drawing },
    { name: ooxmlName('', 'val', ''), value: rgb.slice(1) },
  ]);
}

function setBouncePercent(target: OoxmlXmlElement | undefined, key: string, value: number | undefined | null) {
  if (value === undefined) return;
  if (!target) {
    if (value === null) return;
    throw new TypeError('This PPTX animation has no bounce behavior');
  }
  const ns=OOXML_NAMESPACE.powerpoint2010;
  const existing=target.attributes.find(a=>a.name.namespaceUri===ns && a.name.localName===key);
  if (value === null) {
    if(existing) setOoxmlAttribute(target,existing.name,undefined);
    return;
  }
  const attr=existing?.name ?? ooxmlName('mkBounce',key,ns);
  if (!existing) {
    const mc=OOXML_NAMESPACE.markupCompatibility;
    setOoxmlAttribute(target,ooxmlName('xmlns','mkBounce',OOXML_NAMESPACE.xmlns),ns);
    const previous=target.attributes.find(a=>a.name.namespaceUri===mc && a.name.localName==='Ignorable');
    if (!previous) setOoxmlAttribute(target,ooxmlName('xmlns','mkBounceMc',OOXML_NAMESPACE.xmlns),mc);
    const prefixes=new Set(previous?.value.split(/\s+/u).filter(Boolean));
    prefixes.add(attr.prefix);
    setOoxmlAttribute(target,previous?.name ?? ooxmlName('mkBounceMc','Ignorable',mc),[...prefixes].join(' '));
  }
  setOoxmlAttribute(target,attr,String(Math.round(value*1000)/1000)+'%');
}

function setAnimationPacing(node: OoxmlXmlElement, settings: EffectSettings) {
  setBouncePercent(node,'presetBounceEnd',settings.presetBounceEnd);
  if (settings.bounceEnd !== undefined) {
    const targets=elementChildren(firstChild(node,'childTnLst')).filter(child=>child.name.namespaceUri===node.name.namespaceUri
      && ['anim','animRot','animScale','animMotion'].includes(child.name.localName));
    setBouncePercent(targets.find(child=>child.name.localName==='animMotion') ?? targets[0],'bounceEnd',settings.bounceEnd);
  }
  if (settings.autoReverse !== undefined) {
    setOoxmlAttribute(node, ooxmlName('', 'autoRev', ''), settings.autoReverse === null ? undefined : settings.autoReverse ? '1' : '0');
  }
  for (const [field, attributeName] of [['repeatTimes', 'repeatCount'], ['accelerate', 'accel'], ['decelerate', 'decel']] as const) {
    const value = settings[field];
    if (value === undefined) continue;
    setOoxmlAttribute(node, ooxmlName('', attributeName, ''), value === null ? undefined : String(Math.round(value * 1000)));
  }
}

function setTextInterval(context: AnimationContext,effect: OoxmlXmlElement,shapeId: string,milliseconds: string | number | boolean | undefined | null) {
  if(milliseconds===undefined)return;
  const previous=firstChild(effect,'iterate');
  if(previous)removeNode(effect,previous);
  if(milliseconds===null)return;
  if(!context.hasTextShape(shapeId) || attribute(effect,'presetClass')!=='entr') {
    throw new TypeError('PPTX letter iteration requires an entrance animation on a text object');
  }
  const name=(local: string)=>ooxmlName(context.slideRoot.name.prefix,local,context.inspection.profile.presentationml);
  const timing=ooxmlElement(name('tmAbs'),[{name:ooxmlName('','val',''),value:String(milliseconds)}]);
  const iterate=ooxmlElement(name('iterate'),[{name:ooxmlName('','type',''),value:'lt'}],[timing]);
  insertBeforeNamedChildren(effect,iterate,['childTnLst','subTnLst']);
}

function setParagraphTarget(context: AnimationContext,effect: OoxmlXmlElement,shapeId: string,{paragraphStart:start,paragraphEnd:end}: EffectSettings) {
  if (start===undefined) return;
  const shape=context.requireShape(shapeId);
  const count='textBody' in shape ? shape.textBody?.paragraphs?.length : undefined;
  if (start!==null && (!count || end == null || end>=count)) throw new RangeError('PPTX animation paragraph is outside the target text');
  const name=(key: string)=>ooxmlName(context.slideRoot.name.prefix,key,context.inspection.profile.presentationml);
  const targets=descendants(effect,'cBhvr').map(behaviorTarget);
  if (!targets.length || !targets.every(node=>node !== undefined) || targets.some(node=> attribute(node,'spid')!==shapeId)) {
    throw new Error('PPTX animation targets do not identify one text object');
  }
  for(const target of targets) {
    const prior=firstChild(target,'txEl');
    if(prior && !firstChild(prior,'pRg') || elementChildren(target).some(child=>child!==prior)) {
      throw new Error('PPTX animation already has a different native sub-target');
    }
    if (prior) removeNode(target,prior);
    if (start!==null) target.children.push(ooxmlElement(name('txEl'),[],[ooxmlElement(name('pRg'),[
      {name:ooxmlName('','st',''),value:String(start)}, {name:ooxmlName('','end',''),value:String(end)},
    ])]));
  }
}

const behaviorTarget = (behavior: OoxmlXmlElement | undefined) => firstChild(firstChild(behavior, 'tgtEl'), 'spTgt');

function sharesBuild(timing: OoxmlXmlElement | undefined, effect: OoxmlXmlElement, shapeId: string, groupId: string) {
  return descendants(timing, 'cTn').some(node => node !== effect && attribute(node, 'grpId') === groupId &&
    descendants(node, 'cBhvr').some(behavior => attribute(behaviorTarget(behavior), 'spid') === shapeId));
}

function setAnimationTextBuild(context: AnimationContext, timing: OoxmlXmlElement | undefined, effect: OoxmlXmlElement, shapeId: string, build: EffectSettings['paragraphBuild']) {
  if (build === undefined) return;
  const p = context.inspection.profile.presentationml;
  const linked = attribute(effect, 'grpId');
  let buildList = firstChild(timing, 'bldLst');
  const matches = linked === undefined ? [] : elementChildren(buildList, 'bldP').filter(node =>
    node.name.namespaceUri === p && attribute(node, 'spid') === shapeId && attribute(node, 'grpId') === linked);
  if (matches.length > 1) throw new TypeError('PPTX paragraph build is ambiguous');
  const shared = linked !== undefined && sharesBuild(timing, effect, shapeId, linked);
  const previous = shared ? undefined : matches[0];
  if (build === null) {
    if (previous) removeNode(buildList, previous);
    if (buildList && !elementChildren(buildList).length) removeNode(timing, buildList);
    setOoxmlAttribute(effect, ooxmlName('', 'grpId', ''), undefined);
    return;
  }
  if (!context.hasTextShape(shapeId)) throw new TypeError('PPTX paragraph build requires an animated text shape');
  if (!timing) throw new Error('PPTX animation is missing its timing tree');
  if (!buildList) {
    buildList = ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'bldLst', p));
    timing.children.push(buildList);
  }
  // The time node number does not identify a build. A retained, unlinked
  // build may already have that number even when its target is identical.
  let id = shared ? undefined : linked;
  if (id === undefined) {
    const used = new Set(allDescendants(timing).map(n => pptxLocalReferenceId(attribute(n,'grpId'))));
    let next = Number(attribute(effect, 'id'));
    if (!Number.isSafeInteger(next) || next < 0) throw new RangeError('Invalid PPTX timing node identity');
    while (used.has(String(next))) ++next;
    if (next > 0xffffffff) throw new RangeError('PPTX build id space is exhausted');
    id = String(next);
  }
  const paragraph = previous ?? ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'bldP', p), [
    { name: ooxmlName('', 'spid', ''), value: shapeId },
    { name: ooxmlName('', 'grpId', ''), value: id },
  ]);
  setOoxmlAttribute(paragraph, ooxmlName('', 'build', ''), build);
  setOoxmlAttribute(effect, ooxmlName('', 'grpId', ''), id);
  if (!previous) buildList.children.push(paragraph);
}

function updateAnimation(context: AnimationContext, command: PresentationEdit, previous?: import('../ast/timingModel.js').ProjectedAnimation) {
  const timing = firstChild(context.slideRoot, 'timing');
  const animationId = validatedId(command.animationId, 'animationId');
  const animation = animationById(timing, animationId);
  if (!animation || !previous) throw new Error(`PPTX animation was not found: ${animationId}`);
  if (!(['preset', 'presetSubtype', 'trigger', 'triggerShapeId', 'delayMs', 'durationMs', 'repeatTimes', 'accelerate', 'decelerate', 'bounceEnd', 'presetBounceEnd', 'autoReverse', 'paragraphBuild', 'paragraphStart', 'paragraphEnd', 'textIntervalMs', 'motionPath', 'color', 'mediaShapeId', 'bookmarkName'] as const)
    .some(field => command[field] !== undefined)) throw new TypeError('PPTX animation update requires timing, trigger, or effect fields');
  if (command.preset!==undefined || command.presetSubtype!==undefined) {
    replaceEffect(context,timing,animation,previous,command);
  }
  if (previous && (command.accelerate !== undefined || command.decelerate !== undefined)) {
    validatePptxAnimationSettings(omitUndefined({
      accelerate: previous.accelerate,
      decelerate: previous.decelerate,
      ...command,
    }), previous.preset);
  }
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
    else if (!triggerShapeId) attachMainEffect(context, timing, animation);
  } else if (command.mediaShapeId !== undefined || command.bookmarkName !== undefined) {
    throw new TypeError('PPTX animation mediaShapeId and bookmarkName require trigger mediaBookmark');
  }
  const gate = interactiveAnimationGate(timing, animation);
  const triggerShapeId = animationClickTarget(gate);
  if (gate && triggerShapeId) ensureInteractiveSequenceControls(context, timing, gate, triggerShapeId);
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
    if(PPTX_EDITABLE_ANIMATIONS[command.preset??previous.preset]?.tracks||['fly-in','crawl-in','fly-out','crawl-out'].includes(command.preset??previous.preset)) {
      for (const motion of elementChildren(firstChild(animation,'childTnLst'),'anim')) {
        const time=firstChild(firstChild(motion,'cBhvr'),'cTn');
        if(time)setOoxmlAttribute(time,ooxmlName('','dur',''),String(durationMs));
      }
    }
  }
  const colorBehavior = firstDescendant(animation, 'animClr');
  const motionBehavior = firstDescendant(animation, 'animMotion');
  const settings = validatePptxAnimationSettings(command, colorBehavior ? (command.preset??previous.preset) : motionBehavior ? 'motion-path' : '');
  setAnimationPacing(animation, settings);
  if (!previous.targetShapeId && (settings.textIntervalMs !== undefined || settings.paragraphStart !== undefined || settings.paragraphBuild !== undefined)) {
    throw new Error('PPTX text animation has no shape target');
  }
  setTextInterval(context,animation,previous.targetShapeId ?? '',settings.textIntervalMs);
  setParagraphTarget(context,animation,previous.targetShapeId ?? '',settings);
  setAnimationTextBuild(context, timing, animation, previous.targetShapeId ?? '', settings.paragraphBuild);
  if (settings.motionPath && motionBehavior) setOoxmlAttribute(motionBehavior, ooxmlName('', 'path', ''), settings.motionPath);
  if (settings.color && colorBehavior) {
    const paint = firstChild(colorBehavior, 'to') ?? ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'to', context.inspection.profile.presentationml));
    for (const child of elementChildren(paint)) removeNode(paint, child);
    paint.children.push(animationColor(context, settings.color));
    if (!firstChild(colorBehavior, 'to')) colorBehavior.children.push(paint);
  }
}

function animationTriggerShape(context: AnimationContext, trigger: string, requestedShapeId: string | undefined) {
  if (trigger !== 'shapeClick') {
    if (requestedShapeId != null) throw new TypeError('PPTX shape trigger requires the shapeClick start');
    return undefined;
  }
  const id = validatedId(requestedShapeId, 'triggerShapeId');
  context.requireShape(id, 'trigger shape');
  return id;
}

function createAnimationShapeTarget(context: AnimationContext, id: string) {
  const p = context.inspection.profile.presentationml;
  return ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'tgtEl', p), [], [ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'spTgt', p), [
    { name: ooxmlName('', 'spid', ''), value: id },
  ])]);
}

function animationClickTarget(time: OoxmlXmlElement | undefined) {
  const condition = elementChildren(firstChild(time,'stCondLst'),'cond').find(node =>
    attribute(node,'evt') === 'onClick' && firstDescendant(node,'spTgt'));
  return attribute(firstDescendant(condition,'spTgt'),'spid');
}

function interactiveClickCondition(context: AnimationContext, shapeId: string) {
  return ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cond', context.inspection.profile.presentationml), [
    { name:ooxmlName('', 'evt', ''), value:'onClick' },
    { name:ooxmlName('', 'delay', ''), value:'0' },
  ], [createAnimationShapeTarget(context, shapeId)]);
}

function ensureInteractiveSequenceControls(context: AnimationContext, timing: OoxmlXmlElement | undefined, gate: OoxmlXmlElement, triggerShapeId: string) {
  const sequence = findParent(timing, gate);
  if (sequence?.name.localName !== 'seq') return;
  const name = (local: string) => ooxmlName(context.slideRoot.name.prefix, local, context.inspection.profile.presentationml);
  const attr = (key: string, value: string) => ({ name:ooxmlName('', key, ''), value });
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
  if (!children) return;
  for (const branch of elementChildren(children, 'par')) {
    if (attribute(firstChild(branch, 'cTn'), 'presetID') === undefined) continue;
    const outerId = allocateTimeNodeId(timing);
    const innerId = allocateTimeNodeId(timing, [outerId]);
    const holdGroup = (id: string, child: OoxmlXmlElement) => ooxmlElement(name('par'), [], [
      ooxmlElement(name('cTn'), [attr('id',id), attr('fill','hold')], [
        ooxmlElement(name('stCondLst'), [], [ooxmlElement(name('cond'), [attr('delay','0')])]),
        ooxmlElement(name('childTnLst'), [], [child]),
      ]),
    ]);
    children.children.splice(children.children.indexOf(branch),1,holdGroup(outerId,holdGroup(innerId,branch)));
  }
  for (const effect of descendants(gate,'cTn')) ensureInteractiveFadeVisibility(context,timing,effect);
}

function ensureInteractiveFadeVisibility(context: AnimationContext, timing: OoxmlXmlElement | undefined, effect: OoxmlXmlElement) {
  if (attribute(effect,'presetClass') !== 'entr') return;
  const children = firstChild(effect,'childTnLst');
  const fade = firstChild(children,'animEffect');
  if (!fade || !children || attribute(fade,'filter') !== 'fade' || attribute(fade,'transition') !== 'in') return;
  const shapeId = attribute(firstDescendant(fade,'spTgt'),'spid');
  if (!shapeId || elementChildren(children,'set').some(item =>
    attribute(firstDescendant(item,'spTgt'),'spid') === shapeId
    && elementText(firstDescendant(item,'attrName')) === 'style.visibility'
    && attribute(firstDescendant(item,'strVal'),'val') === 'visible')) return;
  const name = (local: string) => ooxmlName(context.slideRoot.name.prefix,local,context.inspection.profile.presentationml);
  const attr = (key: string,value: string) => ({ name:ooxmlName('',key,''),value });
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

function interactiveAnimationGate(timing: OoxmlXmlElement | undefined,animation: OoxmlXmlElement,kind = 'interactiveSeq') {
  for (let ancestor = findParent(timing,animation); ancestor; ancestor=findParent(timing,ancestor)) {
    if (ancestor.name.localName === 'cTn' && attribute(ancestor,'nodeType') === kind) return ancestor;
  }
  return undefined;
}

function removeEmptyInteractiveGate(timing: OoxmlXmlElement | undefined,gate: OoxmlXmlElement | undefined) {
  if (!gate) return;
  const references = new Set(descendants(timing,'tn').map(node => attribute(node,'val')));
  const pruneEmptyGroups = (list: OoxmlXmlElement | undefined) => {
    for (const branch of elementChildren(list,'par')) {
      const time = firstChild(branch,'cTn');
      if (!time || elementChildren(branch).length !== 1 || references.has(attribute(time,'id'))
        || attribute(time,'fill') !== 'hold' || time.attributes.some(item => !['fill','id'].includes(item.name.localName))) continue;
      const conditions = firstChild(time,'stCondLst');
      const condition = firstChild(conditions,'cond');
      if (!condition || elementChildren(conditions).length !== 1 || condition.attributes.length !== 1
        || !/^(?:indefinite|[0-9]+)$/u.test(attribute(condition,'delay') ?? '') || elementChildren(condition).length) continue;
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

// Moving an ordinary click into an independent trigger must not move it
// past later clicks. Only split a plain navigation shell. Authored gates,
// extension content and time references must keep their original ownership.
function plainNavigation(sequence: OoxmlXmlElement) {
  if (sequence?.name.localName !== 'seq' || attribute(sequence,'concurrent') !== '1'
      || attribute(sequence,'nextAc') !== 'seek' || sequence.attributes.length !== 2 || elementChildren(sequence).length !== 3) return;
  const time = firstChild(sequence,'cTn');
  if (!time || attribute(time,'nodeType') !== 'mainSeq' || attribute(time,'dur') !== 'indefinite'
      || time.attributes.length !== 3 || elementChildren(time).length !== 1) return;
  for (const [key, event] of [['prevCondLst','onPrev'], ['nextCondLst','onNext']]) {
    const list = firstChild(sequence,key);
    const cond = firstChild(list,'cond');
    const target = firstChild(cond,'tgtEl');
    if (!target || !list || !cond || !firstChild(target,'sldTgt') || [list,cond,target].some(n => elementChildren(n).length !== 1)
      || list.attributes.length || target.attributes.length || cond.attributes.length !== 2
      || attribute(cond,'evt') !== event || attribute(cond,'delay') !== '0') return;
  }
  return firstChild(time, 'childTnLst');
}

function splitMainAtClick(timing: OoxmlXmlElement, root: OoxmlXmlElement, sequence: OoxmlXmlElement | undefined, main: OoxmlXmlElement, animation: OoxmlXmlElement) {
  if (!sequence) return;
  const list = plainNavigation(sequence);
  if (!list || firstChild(sequence,'cTn') !== main) return;
  const group = elementChildren(list).find(g => animationNodes(g).includes(animation));
  if (!group) return;
  const start = list.children.indexOf(group) + 1;
  if (!list.children.slice(start).some(n => n.kind === 'element')) return;
  if (descendants(timing,'tn').some(n => attribute(n,'val') === attribute(main,'id'))) {
    throw new Error('PPTX cannot split a referenced main sequence');
  }
  const id = allocateTimeNodeId(timing);
  const tail = cloneOoxmlNode(sequence);
  const tailTime = firstChild(tail,'cTn');
  const tailChildren = firstChild(tailTime, 'childTnLst');
  if (!tailTime || !tailChildren) return;
  setOoxmlAttribute(tailTime, ooxmlName('', 'id', ''), id);
  tailChildren.children = list.children.splice(start);
  root.children.splice(root.children.indexOf(sequence) + 1, 0, tail);
}

function joinAdjacentMainSequences(timing: OoxmlXmlElement | undefined) {
  const root = firstDescendant(timing,'childTnLst');
  if (!root) return;
  let previous: OoxmlXmlElement | undefined;
  const linked = new Set(descendants(timing,'tn').map(n => attribute(n,'val')));
  for (const sequence of elementChildren(root)) {
    if (!sequence) return;
  const list = plainNavigation(sequence);
    if (previous && list && !linked.has(attribute(firstChild(sequence,'cTn'),'id'))) {
      previous.children.push(...list.children);
      removeNode(root, sequence);
    } else previous = list;
  }
}

function setInteractiveAnimationGate(context: AnimationContext,timing: OoxmlXmlElement | undefined,animation: OoxmlXmlElement,triggerShapeId: string | undefined) {
  const gate = interactiveAnimationGate(timing,animation);
  if ((!gate && !triggerShapeId) || (gate && triggerShapeId && animationClickTarget(gate) === triggerShapeId)) return;
  const parent = findParent(timing,animation);
  const wrapped = parent?.name.localName === 'par';
  const list = wrapped ? findParent(timing,parent) : parent;
  if (!list || !parent) throw new Error('PPTX animation has no native time-node list');
  const root = firstDescendant(timing,'childTnLst');
  if (!root) throw new Error('PPTX timing tree has no root child time-node list');
  const p = context.inspection.profile.presentationml;
  const attr = (name: string,value: string) => ({ name:ooxmlName('',name,''),value });
  const node = (local: string,attrs: OoxmlXmlAttribute[]=[],children: OoxmlXmlElement[]=[]) => ooxmlElement(ooxmlName(context.slideRoot.name.prefix,local,p),attrs,children);
  const previous = wrapped ? parent : animation;
  const wrapper = wrapped ? parent : node('par',[],[animation]);
  const container = elementChildren(root).find(child => child === previous || allDescendants(child).includes(animation));
  const index = container ? root.children.indexOf(container) : -1;
  const main = interactiveAnimationGate(timing,animation,'mainSeq');
  if (timing && main && triggerShapeId) splitMainAtClick(timing, root, container, main, animation);
  removeNode(list,previous);
  removeEmptyInteractiveGate(timing,main);
  removeEmptyInteractiveGate(timing,gate);
  const remaining = container ? root.children.indexOf(container) : -1;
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

function moveAnimation(context: AnimationContext, command: PresentationEdit) {
  const timing = firstChild(context.slideRoot, 'timing');
  const animationId = validatedId(command.animationId, 'animationId');
  const animation = animationById(timing, animationId);
  if (!animation) throw new Error(`PPTX animation was not found: ${animationId}`);
  if (typeof command.position !== 'number') throw new TypeError('Invalid animation position');
  const position = nonnegativeInteger(command.position, 'position');
  const effects = animationNodes(timing);
  const sourceIndex = effects.indexOf(animation);
  if (position >= effects.length) throw new RangeError(`PPTX animation position is out of range: ${position}`);
  if (position === sourceIndex) return;
  const destination = effects[position];
  const sourcePath = branchPath(timing, animation);
  const destinationPath = branchPath(timing, destination);
  const common = sourcePath.find(({ list, branch }) =>
    destinationPath.some(target => target.list === list && target.branch !== branch));
  const destinationBranch = destinationPath.find(branch => branch.list === common?.list)?.branch;
  if (!common || !destinationBranch) {
    throw new Error(`PPTX animations have no common time-node list: ${animationId}`);
  }
  const branches = elementChildren(common.list).filter(branch => animationNodes(branch).length > 0);
  const shifted = branches.filter(branch => branch !== common.branch);
  shifted.splice(shifted.indexOf(destinationBranch) + (position > sourceIndex ? 1 : 0), 0, common.branch);
  const effectOrder = [...effects];
  effectOrder.splice(sourceIndex, 1);
  effectOrder.splice(position, 0, animation);
  const slots = common.list.children.flatMap((child, index) => child.kind === 'element' && branches.includes(child) ? [index] : []);
  for (const [index, slot] of slots.entries()) {
    const replacement = shifted[index];
    if (!replacement) throw new Error('Missing PPTX timing branch');
    common.list.children[slot] = replacement;
  }
  const actualOrder = animationNodes(timing);
  if (effectOrder.some((effect, index) => actualOrder[index] !== effect)) {
    throw new Error(`PPTX animation cannot be moved independently across native time-node groups: ${animationId}`);
  }
  const gate = interactiveAnimationGate(timing, animation);
  const triggerShapeId = animationClickTarget(gate);
  if (gate && triggerShapeId) ensureInteractiveSequenceControls(context, timing, gate, triggerShapeId);
}

function animationNodes(root: OoxmlXmlElement | undefined) {
  return descendants(root, 'cTn').filter(node => attribute(node, 'presetID') !== undefined);
}

function branchPath(root: OoxmlXmlElement | undefined, effect: OoxmlXmlElement | undefined) {
  const branches: { list: OoxmlXmlElement; branch: OoxmlXmlElement }[] = [];
  for (let branch = effect, list = findParent(root, branch); list; branch = list, list = findParent(root, branch)) {
    if (branch && ['tnLst', 'childTnLst', 'subTnLst'].includes(list.name.localName)) branches.push({ list, branch });
  }
  return branches;
}

function animationById(timing: OoxmlXmlElement | undefined, animationId: string) {
  const matches = descendants(timing, 'cTn').filter(node =>
    attribute(node, 'id') === animationId && attribute(node, 'presetID') !== undefined);
  if (matches.length > 1) throw new Error(`PPTX animation timing node identity is ambiguous: ${animationId}`);
  return matches[0];
}

function isAnimationTrigger(value: string): value is keyof typeof ANIMATION_TRIGGER_NODE_TYPES {
  return Object.hasOwn(ANIMATION_TRIGGER_NODE_TYPES, value);
}

function animationTrigger(value = 'onClick') {
  const trigger = nonemptyString(value, 'trigger');
  if (!isAnimationTrigger(trigger)) throw new TypeError(`PPTX animation trigger is unsupported: ${trigger}`);
  return trigger;
}

function validateAnimationMediaBookmarkTrigger(context: AnimationContext, command: PresentationEdit, trigger: string) {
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
  context.requireMediaBookmark(mediaShapeId, bookmarkName);
  return Object.freeze({ mediaShapeId, bookmarkName });
}

function ensureAnimationStartCondition(context: AnimationContext, animation: OoxmlXmlElement) {
  const p = context.inspection.profile.presentationml;
  const conditionList = firstChild(animation, 'stCondLst')
    ?? ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'stCondLst', p));
  if (!firstChild(animation, 'stCondLst')) animation.children.unshift(conditionList);
  const condition = firstChild(conditionList, 'cond')
    ?? ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'cond', p));
  if (!firstChild(conditionList, 'cond')) conditionList.children.push(condition);
  return condition;
}

function createAnimationMediaBookmarkTarget(context: AnimationContext, trigger: {mediaShapeId: string; bookmarkName: string}) {
  const p = context.inspection.profile.presentationml;
  return ooxmlElement(ooxmlName(context.slideRoot.name.prefix, 'tgtEl', p), [
    { name: ooxmlName('xmlns', 'p14', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.powerpoint2010 },
  ], [
    ooxmlElement(ooxmlName('p14', 'bmkTgt', OOXML_NAMESPACE.powerpoint2010), [
      { name: ooxmlName('', 'spid', ''), value: trigger.mediaShapeId },
      { name: ooxmlName('', 'bmkName', ''), value: trigger.bookmarkName },
    ]),
  ]);
}

function removeAnimationMediaBookmarkTargets(condition: OoxmlXmlElement) {
  for (const target of elementChildren(condition, 'tgtEl')) {
    const bookmarkTarget = allDescendants(target)
      .find(({ name }) => name.localName === 'bmkTgt' && name.namespaceUri === OOXML_NAMESPACE.powerpoint2010);
    if (bookmarkTarget) removeNode(condition, target);
  }
}

export function allocateTimeNodeId(timing: OoxmlXmlElement | undefined, reserved: readonly (string | undefined)[] = []) {
  const ids = [...descendants(timing,'cTn').map(node => attribute(node,'id')),...reserved];
  const maximum = ids.reduce((current,id) => {
    const value = Number(id);
    return Number.isSafeInteger(value) && value >= 0 ? Math.max(current, value) : current;
  }, 0);
  if (maximum > Number.MAX_SAFE_INTEGER - 2) throw new RangeError('PPTX timing node id space is exhausted');
  return String(maximum + 1);
}

function removeAnimationById(slideRoot: OoxmlXmlElement, animationId: string) {
  const timing = firstChild(slideRoot, 'timing');
  const animation = animationById(timing, animationId);
  if (!timing || !animation) throw new Error(`PPTX animation was not found: ${animationId}`);
  const namespace = timing.name.namespaceUri;
  const ids = () => new Set(descendants(timing, 'cTn')
    .filter(node => node.name.namespaceUri === namespace)
    .map(node => pptxLocalReferenceId(attribute(node, 'id'))).filter(id => id !== undefined).filter(id => id !== ''));
  const removed = ids();
  removeAnimationNode(timing, animation);
  for (const id of ids()) removed.delete(id);
  if (removed.size) removeDeletedTimeConditions(timing, removed, namespace);
  removeEmptyTiming(slideRoot, timing);
}

// A removed effect also owns its behavior time nodes. Keep unrelated OR
// conditions and their order. A successor with no other start condition
// keeps its own delay relative to its parent, without the deleted event.
function removeDeletedTimeConditions(timing: OoxmlXmlElement | undefined, removed: Set<string>, namespace: string) {
  const referencesRemoved = (condition: OoxmlXmlElement) => elementChildren(condition).some(target =>
    removed.has(pptxTimingNodeReference(target, namespace) ?? ''));
  for (const owner of allDescendants(timing)) {
    if (owner.name.namespaceUri !== namespace) continue;
    for (const list of elementChildren(owner)) {
      if (list.name.namespaceUri !== namespace) continue;
      const name = list.name.localName;
      if (name === 'endSync' && referencesRemoved(list)) removeNode(owner, list);
      if (!['stCondLst', 'endCondLst', 'prevCondLst', 'nextCondLst'].includes(name)) continue;
      const conditions = elementChildren(list, 'cond').filter(node => node.name.namespaceUri === namespace);
      const lost = conditions.filter(referencesRemoved);
      if (!lost.length) continue;
      for (const condition of lost) removeNode(list, condition);
      if (lost.length !== conditions.length) continue;
      if (name !== 'stCondLst') removeNode(owner, list);
      else list.children.push(ooxmlElement(ooxmlName(list.name.prefix, 'cond', namespace), [
        { name: ooxmlName('', 'delay', ''), value: attribute(lost[0], 'delay') ?? '0' },
      ]));
    }
  }
}

export function removeAnimationsForShape(slideRoot: OoxmlXmlElement, shapeId: string) {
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

function removeAnimationNode(timing: OoxmlXmlElement | undefined, animation: OoxmlXmlElement) {
  const gate = interactiveAnimationGate(timing,animation);
  const main = interactiveAnimationGate(timing,animation,'mainSeq');
  const wrapper = findParent(timing, animation);
  if (!wrapper) throw new Error('PPTX animation parent was not found');
  const parent = wrapper.name?.localName === 'par' && elementChildren(wrapper).length === 1
    ? findParent(timing, wrapper) : undefined;
  removeNode(parent ?? wrapper, parent ? wrapper : animation);
  removeEmptyInteractiveGate(timing,gate);
  removeEmptyInteractiveGate(timing,main);
  const groupId = attribute(animation, 'grpId');
  if (!groupId) return;
  const shapeId = attribute(behaviorTarget(firstDescendant(animation, 'cBhvr')), 'spid');
  if (!shapeId || sharesBuild(timing, animation, shapeId, groupId)) return;
  const buildList = firstChild(timing, 'bldLst');
  for (const build of elementChildren(buildList, 'bldP')) {
    if (attribute(build, 'grpId') === groupId && attribute(build, 'spid') === shapeId) removeNode(buildList, build);
  }
  if (buildList && !elementChildren(buildList).length) removeNode(timing, buildList);
}

function removeEmptyTiming(slideRoot: OoxmlXmlElement, timing: OoxmlXmlElement | undefined) {
  const rootChildren = firstDescendant(timing, 'childTnLst');
  if (elementChildren(rootChildren).length || elementChildren(timing).some(node => node.name.localName !== 'tnLst')) return;
  const timeList = firstChild(timing, 'tnLst');
  const rootGroup = elementChildren(timeList);
  const rootTime = firstChild(rootGroup[0], 'cTn');
  if (rootGroup.length !== 1 || attribute(rootTime, 'nodeType') !== 'tmRoot'
    || !rootChildren || elementChildren(rootTime).some(node => node !== rootChildren)) return;
  removeNode(slideRoot, timing);
}
