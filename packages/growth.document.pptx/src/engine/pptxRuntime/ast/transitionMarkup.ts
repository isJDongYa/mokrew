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
import { optionalField } from '@mokrew/contracts/field-values';
import { compactPptxFields } from './dictionary.js';
import type { PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlPackageRelationship, OoxmlXmlAttribute, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, cloneOoxmlNode, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { editablePptxExtensionTransition, pptx2010TransitionAttributes } from '../presentation/transitionValidation.js';
import { wrappedPptxTransition } from './transitionSource.js';
import { freezePptxTiming } from './timingModel.js';
import { parsePptxUniversalTimeOffset } from './nativeTime.js';

const compatibility = OOXML_NAMESPACE.markupCompatibility;
const morph = OOXML_NAMESPACE.powerpoint2015Morph;
const durationNamespace = OOXML_NAMESPACE.powerpoint2010;
const attrs = { speed: 'spd', advanceOnClick: 'advClick', advanceAfterMs: 'advTm' };
const effectAttrs = { direction: 'dir', orientation: 'orient', throughBlack: 'thruBlk', spokes: 'spokes' };
const modes = new Set(['byObject', 'byWord', 'byChar']);
const extensionTypes: Readonly<Record<string, readonly [string, string, Readonly<Record<string, string>>]>> = {
  morph: ['p159', morph, { morphOption: 'option' }],
  ...Object.fromEntries(Object.entries(pptx2010TransitionAttributes)
    .map(([name, attributes]) => [name, ['p14', durationNamespace, attributes]])),
  prstTrans: ['p15', OOXML_NAMESPACE.powerpoint2012, { preset: 'prst', invX: 'invX', invY: 'invY' }],
};

function named(node: OoxmlXmlElement | undefined, namespace: string, localName: string) {
  return node && childOoxmlElements(node, namespace, localName)[0];
}

function is(node: OoxmlXmlElement | undefined, namespace: string, name: string) {
  return node?.kind === 'element' && node.name.namespaceUri === namespace && node.name.localName === name;
}

function branches(node: OoxmlXmlElement) {
  return childOoxmlElements(node, compatibility).filter(child => ['Choice', 'Fallback'].includes(child.name.localName));
}

type TransitionParent = { readonly children: readonly OoxmlXmlNode[] };

/** Markup carrying a slide-level transition may be wrapped by one or more MCE branches. */
export function pptxTransitionSlots<T extends TransitionParent>(parent: T, namespace: string, fallback = false): { parent: T | OoxmlXmlElement; node: OoxmlXmlElement; fallback: boolean }[] {
  return parent.children.flatMap<{ parent: T | OoxmlXmlElement; node: OoxmlXmlElement; fallback: boolean }>(node => {
    if (node.kind !== 'element') return [];
    if (is(node, namespace, 'transition')) return [{ parent, node, fallback }];
    return is(node, compatibility, 'AlternateContent')
      ? branches(node).flatMap(branch => pptxTransitionSlots(branch, namespace, fallback || branch.name.localName === 'Fallback'))
      : [];
  });
}

function isolatedCarrier(node: OoxmlXmlElement, namespace: string) {
  const container = cloneOoxmlNode(node);
  function retainOnlyTransitions(parent: OoxmlXmlElement) {
    parent.children = parent.children.filter(child => {
      if (child.kind !== 'element' || is(child, namespace, 'transition')) return true;
      if (!is(child, compatibility, 'AlternateContent')) return false;
      for (const branch of branches(child)) retainOnlyTransitions(branch);
      return true;
    });
  }
  if (is(container, compatibility, 'AlternateContent')) for (const branch of branches(container)) retainOnlyTransitions(branch);
  return container;
}

export function capturePptxTransitionMarkup(slideRoot: OoxmlXmlElement, partPath: string, relationships: readonly OoxmlPackageRelationship[]) {
  const rootName = Object.freeze({ ...slideRoot.name });
  const wrapped = wrappedPptxTransition(slideRoot);
  const bindings = new Map<string, OoxmlXmlAttribute>();
  for (const element of [slideRoot, ...wrapped?.ancestors ?? []]) {
    for (const { name, value } of element.attributes) {
      if (name.namespaceUri === OOXML_NAMESPACE.xmlns || name.namespaceUri === compatibility) {
        bindings.set(name.namespaceUri + '/' + name.localName, Object.freeze({ name: Object.freeze({ ...name }), value }));
      }
    }
  }
  const scope = Object.freeze([...bindings.values()]);
  const carriers = wrapped ? [wrapped.node] : childOoxmlElements(slideRoot).filter(node =>
    is(node, rootName.namespaceUri, 'transition') || is(node, compatibility, 'AlternateContent')
      && pptxTransitionSlots({ children: [node] }, rootName.namespaceUri).length > 0);
  const containers = carriers.map(node => freezePptxTiming(isolatedCarrier(node, rootName.namespaceUri)));
  const referenceIds = new Set(pptxTransitionSoundReferences({ children: containers }).map(ref => ref.value));
  return Object.freeze({
    sourcePart: partPath, rootName, scope, containers: Object.freeze(containers),
    occupiedRelationshipIds: Object.freeze(relationships.map(({ id }) => id)),
    relationships: Object.freeze(relationships.filter(({ id, type }) => referenceIds.has(id) && /\/audio$/u.test(type))),
  });
}

export function emptyPptxTransitionMarkup(ast: PresentationSnapshot, slide: PresentationSlide) {
  const namespace = ast.source.conformance === 'strict' ? OOXML_NAMESPACE.strictPresentationml : OOXML_NAMESPACE.presentationml;
  const root = ooxmlElement(ooxmlName('p', 'sld', namespace), [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: namespace },
  ]);
  return capturePptxTransitionMarkup(root, slide.partPath, []);
}

export type TransitionMarkup = ReturnType<typeof capturePptxTransitionMarkup>;

export function copyPptxTransitionMarkup(source: TransitionMarkup, target: TransitionMarkup) {
  const containers = source.containers.map(cloneOoxmlNode);
  const allocated = new Set(target.occupiedRelationshipIds);
  const current = new Map(target.relationships.map(item => [item.id, item]));
  const ids = new Map<string, string>();
  let suffix = 1;
  const relationships = source.relationships.map(relation => {
    let id = relation.id;
    const existing = current.get(id);
    const matches = (candidate: OoxmlPackageRelationship | undefined) => candidate?.type === relation.type && candidate?.targetMode === relation.targetMode
      && (relation.targetMode === 'External' ? candidate.target === relation.target : candidate.resolvedTarget === relation.resolvedTarget);
    if (allocated.has(id) && !matches(existing)) {
      const reusable = target.relationships.find(matches);
      if (reusable) id = reusable.id;
      else do { id = 'rIdMokrewTransition' + suffix++ } while (allocated.has(id));
    }
    allocated.add(id);
    ids.set(relation.id, id);
    return id === relation.id ? relation : Object.freeze({ ...relation, id });
  });
  for (const reference of pptxTransitionSoundReferences({ children: containers })) {
    reference.value = ids.get(reference.value) ?? reference.value;
  }
  return Object.freeze({ ...source, sourcePart: target.sourcePart,
    containers: Object.freeze(containers.map(freezePptxTiming)),
    relationships: Object.freeze(relationships), occupiedRelationshipIds: Object.freeze([...allocated]),
  });
}

export function pptxTransitionSoundReferences(parent: TransitionParent) {
  const references: OoxmlXmlAttribute[] = [];
  visitOoxmlElements(parent, element => {
    if (element.name.localName !== 'snd') return;
    for (const attr of element.attributes) {
      if (attr.name.localName === 'embed'
          && (attr.name.namespaceUri === OOXML_NAMESPACE.relationshipAttributes || attr.name.namespaceUri === OOXML_NAMESPACE.strictRelationshipAttributes)) {
        references.push(attr);
      }
    }
  });
  return references;
}

function parseInteger(value: string | undefined) {
  const n = Number(value);
  return Number.isSafeInteger(n) ? n : undefined;
}

function projectedTransition(node: OoxmlXmlElement | undefined, markup: TransitionMarkup, addResource: (partPath: string) => string) {
  if (!node) return undefined;
  const pml = markup.rootName.namespaceUri;
  const effect = transitionEffect(node, pml);
  const soundAction = named(node, pml, 'sndAc');
  const start = named(soundAction, pml, 'stSnd');
  const snd = named(start, pml, 'snd');
  const relationshipId = snd && pptxTransitionSoundReferences({ children: [snd] })[0]?.value;
  const rule = markup.relationships.find(relation => relation.id === relationshipId);
  const resourceId = rule?.targetMode === 'Internal' && rule.resolvedTarget ? addResource(rule.resolvedTarget) : undefined;
  const soundName = getOoxmlAttribute(snd, '', 'name');
  const optionalBool = (value: string | undefined) => value === undefined ? undefined : ['1', 'true', 'on'].includes(value);
  return Object.freeze(compactPptxFields({
    type: effect?.name.localName ?? 'none',
    pattern: is(effect, durationNamespace, 'glitter') || is(effect, durationNamespace, 'shred')
      ? getOoxmlAttribute(effect, '', 'pattern') : undefined,
    hasBounce: is(effect, durationNamespace, 'flythrough') ? optionalBool(getOoxmlAttribute(effect, '', 'hasBounce')) : undefined,
    isContent: is(effect, durationNamespace, 'prism') ? optionalBool(getOoxmlAttribute(effect, '', 'isContent')) : undefined,
    isInverted: is(effect, durationNamespace, 'prism') ? optionalBool(getOoxmlAttribute(effect, '', 'isInverted')) : undefined,
    preset: is(effect, OOXML_NAMESPACE.powerpoint2012, 'prstTrans') ? getOoxmlAttribute(effect, '', 'prst') : undefined,
    invX: is(effect, OOXML_NAMESPACE.powerpoint2012, 'prstTrans') ? optionalBool(getOoxmlAttribute(effect, '', 'invX')) : undefined,
    invY: is(effect, OOXML_NAMESPACE.powerpoint2012, 'prstTrans') ? optionalBool(getOoxmlAttribute(effect, '', 'invY')) : undefined,
    morphOption: effect?.name.namespaceUri === morph ? getOoxmlAttribute(effect, '', 'option') : undefined,
    direction: getOoxmlAttribute(effect, '', 'dir'),
    orientation: getOoxmlAttribute(effect, '', 'orient'),
    throughBlack: optionalBool(getOoxmlAttribute(effect, '', 'thruBlk')),
    spokes: parseInteger(getOoxmlAttribute(effect, '', 'spokes')),
    advanceAfterMs: parseInteger(getOoxmlAttribute(node, '', 'advTm')),
    advanceOnClick: optionalBool(getOoxmlAttribute(node, '', 'advClick')) ?? true,
    durationMs: parsePptxUniversalTimeOffset(getOoxmlAttribute(node, durationNamespace, 'dur')),
    speed: getOoxmlAttribute(node, '', 'spd') ?? 'fast',
    sound: start ? Object.freeze({ relationshipId, ...(resourceId ? { resourceId }
      : { unavailable: rule?.targetMode === 'External' ? 'external' : 'missing-relationship' }),
      ...(soundName ? { name: soundName } : {}), loop: optionalBool(getOoxmlAttribute(start, '', 'loop')) ?? false }) : undefined,
    stopSound: named(soundAction, pml, 'endSnd') ? true : undefined,
  }));
}

function nativeDocument(markup: TransitionMarkup): OoxmlXmlDocument {
  return { kind: 'document', children: [ooxmlElement(markup.rootName, [...markup.scope], [...markup.containers])] };
}

function activeTransition(markup: TransitionMarkup, supported = SUPPORTED_PPTX_NAMESPACES) {
  const originals = new WeakMap<OoxmlXmlElement, OoxmlXmlElement>();
  const projection = processMarkupCompatibility(nativeDocument(markup), supported, {
    onElement(original, effective) {
      if (is(original, markup.rootName.namespaceUri, 'transition')) originals.set(effective, original);
    },
  });
  const root = childOoxmlElements(projection)[0];
  const node = named(root, markup.rootName.namespaceUri, 'transition');
  return { node, original: node && originals.get(node) };
}

export function effectivePptxSlideTransition(markup: TransitionMarkup | undefined) {
  return markup?.containers.length ? activeTransition(markup).node : undefined;
}

export type ProjectedTransition = NonNullable<ReturnType<typeof projectedTransition>>;

export function projectPptxTransitionMarkup(markup: TransitionMarkup | undefined, addResource = (id: string) => id): {
  transition?: ProjectedTransition;
  transitionFallback?: ProjectedTransition;
} {
  if (!markup) return {};
  const active = effectivePptxSlideTransition(markup);
  const fallback = pptxTransitionSlots({ children: markup.containers }, markup.rootName.namespaceUri).find(slot => slot.fallback)?.node;
  return {
    ...optionalField('transition', projectedTransition(active, markup, addResource)),
    ...(fallback && active ? { ...optionalField('transitionFallback', projectedTransition(fallback, markup, addResource)) } : {}),
  };
}

function transitionEffect(node: OoxmlXmlElement | undefined, namespace: string) {
  return node && childOoxmlElements(node).find(({ name }) =>
    name.namespaceUri !== namespace || !['sndAc', 'extLst'].includes(name.localName));
}

function alteredAttribute(node: OoxmlXmlElement, key: string, value: string | number | boolean | undefined) {
  setOoxmlAttribute(node, ooxmlName('', key, ''), value === undefined
    ? undefined : typeof value === 'boolean' ? value ? '1' : '0' : String(value));
}

function writeDuration(node: OoxmlXmlElement, value: number | undefined) {
  if (value === undefined) {
    setOoxmlAttribute(node, ooxmlName('', 'dur', durationNamespace), undefined);
    return;
  }
  const existing = node.attributes.find(({ name }) => name.namespaceUri === durationNamespace && name.localName === 'dur');
  if (existing) {
    setOoxmlAttribute(node, existing.name, String(value));
    return;
  }
  const prefix = 'mkPptxDuration';
  const mcPrefix = 'mkPptxMc';
  setOoxmlAttribute(node, ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), durationNamespace);
  setOoxmlAttribute(node, ooxmlName('xmlns', mcPrefix, OOXML_NAMESPACE.xmlns), compatibility);
  const prior = node.attributes.find(({ name }) => name.namespaceUri === compatibility && name.localName === 'Ignorable');
  const ignorable = new Set(prior?.value.split(/\s+/u).filter(Boolean));
  ignorable.add(prefix);
  setOoxmlAttribute(node, prior?.name ?? ooxmlName(mcPrefix, 'Ignorable', compatibility), [...ignorable].join(' '));
  setOoxmlAttribute(node, ooxmlName(prefix, 'dur', durationNamespace), String(value));
}

function makeTransition(markup: TransitionMarkup) {
  return ooxmlElement(ooxmlName(markup.rootName.prefix, 'transition', markup.rootName.namespaceUri));
}

function transitionAttribute(transition: Readonly<Record<string, ProjectedTransition[keyof ProjectedTransition]>>, property: string) {
  const value = transition[property];
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value;
  return undefined;
}

function replaceEffect(node: OoxmlXmlElement, type: string, transition: Partial<ProjectedTransition>, namespace: string) {
  const before = transitionEffect(node, namespace);
  if (before) node.children.splice(node.children.indexOf(before), 1);
  if (type === 'none') return;
  const spec = extensionTypes[type];
  const next = ooxmlElement(ooxmlName(spec?.[0] ?? node.name.prefix, type, spec?.[1] ?? namespace));
  for (const [property, key] of Object.entries(spec?.[2] ?? effectAttrs)) {
    alteredAttribute(next, key, property === 'morphOption' ? transition.morphOption ?? 'byObject' : transitionAttribute(transition, property));
  }
  node.children.unshift(next);
}

function addExtensionCarrier(markup: Omit<TransitionMarkup, "containers"> & { containers: OoxmlXmlElement[] }, transition: Partial<ProjectedTransition> & {type: string}, active: OoxmlXmlElement | undefined) {
  const extension = extensionTypes[transition.type];
  if (!extension) throw new TypeError('Unsupported PPTX extension transition');
  const [prefix, ns] = extension;
  const pml = markup.rootName.namespaceUri;
  const node = active ? cloneOoxmlNode(active) : makeTransition(markup);
  // A transition can inherit p14:dur and sound relationship prefixes
  // from mc:Choice. A new sibling choice does not share those bindings.
  if (active) {
    const inherit = (element: OoxmlXmlElement, scope: Map<string, OoxmlXmlAttribute>): boolean => {
      if (element === active) {
        for (const { name, value } of scope.values()) {
          if (!node.attributes.some((a: OoxmlXmlAttribute) => a.name.qualifiedName === name.qualifiedName)) setOoxmlAttribute(node, name, value);
        }
        return true;
      }
      const local = new Map(scope);
      for (const attr of element.attributes) if (attr.name.namespaceUri === OOXML_NAMESPACE.xmlns) {
        local.set(attr.name.qualifiedName, attr);
      }
      return childOoxmlElements(element).some(child => inherit(child, local));
    };
    markup.containers.some(element => inherit(element, new Map<string, OoxmlXmlAttribute>()));
  }
  const fallback = cloneOoxmlNode(node);
  replaceEffect(node, transition.type, transition, pml);
  if (!active || transitionEffect(fallback, pml)?.name.namespaceUri !== pml) replaceEffect(fallback, 'fade', {}, pml);
  const choice = ooxmlElement(ooxmlName('mc', 'Choice', compatibility), [
    { name: ooxmlName('', 'Requires', ''), value: prefix },
  ], [node]);
  const first = markup.containers.find(container => is(container, compatibility, 'AlternateContent'));
  if (first) {
    setOoxmlAttribute(choice, ooxmlName('xmlns', 'mc', OOXML_NAMESPACE.xmlns), compatibility);
    setOoxmlAttribute(choice, ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), ns);
    // Reuse a simple recognized branch when switching effects repeatedly.
    // A branch carrying additional objects must stay intact.
    const owned = branches(first).find(branch => branch.name.localName === 'Choice'
      && childOoxmlElements(branch).length === 1 && childOoxmlElements(branch)[0] === active
      && Object.values(extensionTypes).some(([, uri]) => transitionEffect(active, pml)?.name.namespaceUri === uri));
    if (owned && active) {
      // Keep existing namespace bindings, attributes and non-element content.
      setOoxmlAttribute(owned, ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), ns);
      alteredAttribute(owned, 'Requires', prefix);
      owned.children[owned.children.indexOf(active)] = node;
    } else first.children.unshift(choice);
  } else {
    const last = ooxmlElement(ooxmlName('mc', 'Fallback', compatibility), [], [fallback]);
    markup.containers = [ooxmlElement(ooxmlName('mc', 'AlternateContent', compatibility), [
      { name: ooxmlName('xmlns', 'mc', OOXML_NAMESPACE.xmlns), value: compatibility },
      { name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: ns },
    ], [choice, last])];
  }
  return node;
}

export function editPptxTransitionMarkup(markup: TransitionMarkup, input: Partial<ProjectedTransition> | undefined, changed: Set<string>) {
  if (!markup) return undefined;
  if (!input) return Object.freeze({ ...markup, containers: Object.freeze([]) });
  if (!input.type) throw new TypeError('Missing PPTX transition type');
  const transition = { ...input, type: input.type };
  const working = { ...markup, containers: markup.containers.map(cloneOoxmlNode) };
  const pml = markup.rootName.namespaceUri;
  let active = activeTransition(working).original;
  const spec = editablePptxExtensionTransition(transition) && extensionTypes[transition.type];
  if (spec && !is(transitionEffect(active, pml), spec[1], transition.type)) {
    active = addExtensionCarrier(working, transition, active);
  }
  if (!active && !working.containers.length) {
    active = makeTransition(working);
    working.containers.push(active);
  }
  for (const { node } of pptxTransitionSlots({ children: working.containers }, pml)) {
    for (const [property, key] of Object.entries(attrs)) if (changed.has(property)) alteredAttribute(node, key, transitionAttribute(transition, property));
    if (changed.has('durationMs') && node === active) writeDuration(node, transition.durationMs);
    const effect = transitionEffect(node, pml);
    if (spec) {
      if (effect && node === active && is(effect, spec[1], transition.type)) {
        for (const [property, key] of Object.entries(spec[2])) if (changed.has(property)) {
          alteredAttribute(effect, key, property === 'morphOption' ? transition.morphOption ?? 'byObject' : transitionAttribute(transition, property));
        }
      }
    } else if (changed.has('type') || !effect && transition.type !== 'none' && node === active) {
      replaceEffect(node, transition.type, transition, pml);
    } else if (effect?.name.namespaceUri === pml && effect.name.localName === transition.type) {
      for (const [property, key] of Object.entries(effectAttrs)) if (changed.has(property)) alteredAttribute(effect, key, transitionAttribute(transition, property));
    }
  }
  return Object.freeze({ ...working, containers: Object.freeze(working.containers.map(freezePptxTiming)) });
}

export function validatePptxMorphOption(transition: Partial<ProjectedTransition> | undefined) {
  if (transition?.morphOption !== undefined && (transition.type !== 'morph' || !modes.has(transition.morphOption))) {
    throw new TypeError(`PPTX Morph matching is invalid: ${transition.morphOption}`);
  }
}
