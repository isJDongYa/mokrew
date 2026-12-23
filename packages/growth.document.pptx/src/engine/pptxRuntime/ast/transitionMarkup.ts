import type { PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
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
const extensionTypes = {
  morph: ['p159', morph, { morphOption: 'option' }],
  ...Object.fromEntries(Object.entries(pptx2010TransitionAttributes)
    .map(([name, attributes]) => [name, ['p14', durationNamespace, attributes]])),
  prstTrans: ['p15', OOXML_NAMESPACE.powerpoint2012, { preset: 'prst', invX: 'invX', invY: 'invY' }],
};

function named(node: OoxmlXmlElement | undefined, namespace: string, localName: string) {
  return node && childOoxmlElements(node, namespace, localName)[0];
}

function is(node: OoxmlXmlElement, namespace: string, name: string) {
  return node?.kind === 'element' && node.name.namespaceUri === namespace && node.name.localName === name;
}

function branches(node: OoxmlXmlElement) {
  return childOoxmlElements(node, compatibility).filter(child => ['Choice', 'Fallback'].includes(child.name.localName));
}

/** Markup carrying a slide-level transition may be wrapped by one or more MCE branches. */
export function pptxTransitionSlots(parent: OoxmlXmlElement, namespace: string, fallback = false): { parent: OoxmlXmlElement; node: OoxmlXmlElement; fallback: boolean }[] {
  return parent.children.flatMap(node => {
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

export function capturePptxTransitionMarkup(slideRoot: OoxmlXmlElement, partPath: string, relationships: any[]) {
  const rootName = Object.freeze({ ...slideRoot.name });
  const wrapped = wrappedPptxTransition(slideRoot as Parameters<typeof wrappedPptxTransition>[0]);
  const bindings = new Map();
  for (const element of [slideRoot, ...wrapped?.ancestors ?? []]) {
    for (const { name, value } of (element as OoxmlXmlElement).attributes) {
      if ([OOXML_NAMESPACE.xmlns, compatibility].includes(name.namespaceUri as typeof OOXML_NAMESPACE.xmlns)) {
        bindings.set(name.namespaceUri + '/' + name.localName, Object.freeze({ name: Object.freeze({ ...name }), value }));
      }
    }
  }
  const scope = Object.freeze([...bindings.values()]);
  const carriers = wrapped ? [wrapped.node] : childOoxmlElements(slideRoot).filter(node =>
    is(node, rootName.namespaceUri, 'transition') || is(node, compatibility, 'AlternateContent')
      && pptxTransitionSlots({ children: [node] } as OoxmlXmlElement, rootName.namespaceUri).length > 0);
  const containers = carriers.map(node => freezePptxTiming(isolatedCarrier(node as OoxmlXmlElement, rootName.namespaceUri)));
  const referenceIds = new Set(pptxTransitionSoundReferences({ children: containers as OoxmlXmlNode[] } as OoxmlXmlElement).map(ref => ref.value));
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

export function copyPptxTransitionMarkup(source: Record<string, any>, target: Record<string, any>) {
  const containers = source.containers.map(cloneOoxmlNode);
  const allocated = new Set(target.occupiedRelationshipIds);
  const current = new Map(target.relationships.map((item: Record<string, any>) => [item.id, item]));
  const ids = new Map();
  let suffix = 1;
  const relationships = source.relationships.map((relation: Record<string, any>) => {
    let id = relation.id;
    const existing = current.get(id);
    const matches = (candidate: Record<string, unknown>) => candidate?.type === relation.type && candidate?.targetMode === relation.targetMode
      && (relation.targetMode === 'External' ? candidate.target === relation.target : candidate.resolvedTarget === relation.resolvedTarget);
    if (allocated.has(id) && !matches(existing as Record<string, any>)) {
      const reusable = target.relationships.find(matches);
      if (reusable) id = reusable.id;
      else do { id = 'rIdMokrewTransition' + suffix++ } while (allocated.has(id));
    }
    allocated.add(id);
    ids.set(relation.id, id);
    return id === relation.id ? relation : Object.freeze({ ...relation, id });
  });
  for (const reference of pptxTransitionSoundReferences({ children: containers } as OoxmlXmlElement)) {
    reference.value = ids.get(reference.value) ?? reference.value;
  }
  return Object.freeze({ ...source, sourcePart: target.sourcePart,
    containers: Object.freeze(containers.map(freezePptxTiming)),
    relationships: Object.freeze(relationships), occupiedRelationshipIds: Object.freeze([...allocated]),
  });
}

export function pptxTransitionSoundReferences(parent: OoxmlXmlElement) {
  const references: any[] = [];
  visitOoxmlElements(parent, element => {
    if (element.name.localName !== 'snd') return;
    for (const attr of element.attributes) {
      if (attr.name.localName === 'embed'
          && [OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes].includes(attr.name.namespaceUri as typeof OOXML_NAMESPACE.relationshipAttributes)) {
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

function projectedTransition(node: OoxmlXmlElement, markup: Record<string, any>, addResource: (...args: any[]) => any) {
  if (!node) return undefined;
  const pml = markup.rootName.namespaceUri;
  const effect = transitionEffect(node, pml);
  const soundAction = named(node, pml, 'sndAc');
  const start = named(soundAction, pml, 'stSnd');
  const snd = named(start, pml, 'snd');
  const relationshipId = snd && pptxTransitionSoundReferences({ children: [snd] } as OoxmlXmlElement)[0]?.value;
  const rule = markup.relationships.find((relation: Record<string, any>) => relation.id === relationshipId);
  const resourceId = rule?.targetMode === 'Internal' && rule.resolvedTarget ? addResource(rule.resolvedTarget) : undefined;
  const soundName = getOoxmlAttribute(snd, '', 'name');
  const optionalBool = (value: string | undefined) => value === undefined ? undefined : ['1', 'true', 'on'].includes(value);
  const expose = (object: any) => Object.fromEntries(Object.entries(object).filter(([, value]) => value !== undefined));
  return Object.freeze(expose({
    type: effect?.name.localName ?? 'none',
    pattern: is(effect!, durationNamespace, 'glitter') || is(effect!, durationNamespace, 'shred')
      ? getOoxmlAttribute(effect, '', 'pattern') : undefined,
    hasBounce: is(effect!, durationNamespace, 'flythrough') ? optionalBool(getOoxmlAttribute(effect, '', 'hasBounce')) : undefined,
    isContent: is(effect!, durationNamespace, 'prism') ? optionalBool(getOoxmlAttribute(effect, '', 'isContent')) : undefined,
    isInverted: is(effect!, durationNamespace, 'prism') ? optionalBool(getOoxmlAttribute(effect, '', 'isInverted')) : undefined,
    preset: is(effect!, OOXML_NAMESPACE.powerpoint2012, 'prstTrans') ? getOoxmlAttribute(effect, '', 'prst') : undefined,
    invX: is(effect!, OOXML_NAMESPACE.powerpoint2012, 'prstTrans') ? optionalBool(getOoxmlAttribute(effect, '', 'invX')) : undefined,
    invY: is(effect!, OOXML_NAMESPACE.powerpoint2012, 'prstTrans') ? optionalBool(getOoxmlAttribute(effect, '', 'invY')) : undefined,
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

function nativeDocument(markup: Record<string, any>) {
  return { kind: 'document', children: [ooxmlElement(markup.rootName, markup.scope, markup.containers)] };
}

function activeTransition(markup: Record<string, any>, supported = SUPPORTED_PPTX_NAMESPACES) {
  const originals = new WeakMap();
  const projection = processMarkupCompatibility(nativeDocument(markup) as OoxmlXmlDocument, supported, {
    onElement(original: OoxmlXmlElement, effective: any) {
      if (is(original, markup.rootName.namespaceUri, 'transition')) originals.set(effective, original);
    },
  });
  const root = childOoxmlElements(projection)[0];
  const node = named(root, markup.rootName.namespaceUri, 'transition');
  return { node, original: node && originals.get(node) };
}

export function effectivePptxSlideTransition(markup: Record<string, any>) {
  return markup?.containers.length ? activeTransition(markup).node : undefined;
}

export function projectPptxTransitionMarkup(markup: Record<string, any>, addResource = (id: string) => id) {
  if (!markup) return {};
  const active = effectivePptxSlideTransition(markup);
  const fallback = pptxTransitionSlots({ children: markup.containers } as OoxmlXmlElement, markup.rootName.namespaceUri).find(slot => slot.fallback)?.node;
  return {
    transition: projectedTransition(active!, markup, addResource),
    ...(fallback && active ? { transitionFallback: projectedTransition(fallback, markup, addResource) } : {}),
  };
}

function transitionEffect(node: OoxmlXmlElement, namespace: string) {
  return node && childOoxmlElements(node).find(({ name }) =>
    name.namespaceUri !== namespace || !['sndAc', 'extLst'].includes(name.localName));
}

function alteredAttribute(node: OoxmlXmlElement, key: string, value: boolean) {
  setOoxmlAttribute(node, ooxmlName('', key, ''), value === undefined
    ? undefined : typeof value === 'boolean' ? value ? '1' : '0' : String(value));
}

function writeDuration(node: OoxmlXmlElement, value: string) {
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

function makeTransition(markup: Record<string, any>) {
  return ooxmlElement(ooxmlName(markup.rootName.prefix, 'transition', markup.rootName.namespaceUri));
}

function replaceEffect(node: OoxmlXmlElement, type: string, transition: Record<string, any>, namespace: string) {
  const before = transitionEffect(node, namespace);
  if (before) node.children.splice(node.children.indexOf(before), 1);
  if (type === 'none') return;
  const spec = (extensionTypes as Record<string, any>)[type];
  const next = ooxmlElement(ooxmlName(spec?.[0] ?? node.name.prefix, type, spec?.[1] ?? namespace));
  for (const [property, key] of Object.entries(spec?.[2] ?? effectAttrs)) {
    alteredAttribute(next, key as string, property === 'morphOption' ? transition.morphOption ?? 'byObject' : transition[property]);
  }
  node.children.unshift(next);
}

function addExtensionCarrier(markup: Record<string, any>, transition: Record<string, any>, active: OoxmlXmlElement | undefined) {
  const [prefix, ns] = (extensionTypes as Record<string, any>)[transition.type];
  const pml = markup.rootName.namespaceUri;
  const node = active ? cloneOoxmlNode(active) : makeTransition(markup);
  // A transition can inherit p14:dur and sound relationship prefixes
  // from mc:Choice. A new sibling choice does not share those bindings.
  if (active) {
    const inherit = (element: OoxmlXmlElement, scope: Map<string, OoxmlXmlAttribute>): boolean => {
      if (element === active) {
        for (const { name, value } of scope.values()) {
          if (!(node as Record<string, any>).attributes.some((a: OoxmlXmlAttribute) => a.name.qualifiedName === name.qualifiedName)) setOoxmlAttribute(node, name, value);
        }
        return true;
      }
      const local = new Map(scope);
      for (const attr of element.attributes) if (attr.name.namespaceUri === OOXML_NAMESPACE.xmlns) {
        local.set(attr.name.qualifiedName, attr);
      }
      return childOoxmlElements(element).some(child => inherit(child, local));
    };
    markup.containers.some((element: any) => inherit(element, new Map()));
  }
  const fallback = cloneOoxmlNode(node);
  replaceEffect(node, transition.type, transition, pml);
  if (!active || transitionEffect(fallback, pml)?.name.namespaceUri !== pml) replaceEffect(fallback, 'fade', {}, pml);
  const choice = ooxmlElement(ooxmlName('mc', 'Choice', compatibility), [
    { name: ooxmlName('', 'Requires', ''), value: prefix },
  ], [node]);
  const first = markup.containers.find((container: any) => is(container, compatibility, 'AlternateContent'));
  if (first) {
    setOoxmlAttribute(choice, ooxmlName('xmlns', 'mc', OOXML_NAMESPACE.xmlns), compatibility);
    setOoxmlAttribute(choice, ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), ns);
    // Reuse a simple recognized branch when switching effects repeatedly.
    // A branch carrying additional objects must stay intact.
    const owned = branches(first).find(branch => branch.name.localName === 'Choice'
      && childOoxmlElements(branch).length === 1 && childOoxmlElements(branch)[0] === active
      && Object.values(extensionTypes).some(([, uri]) => transitionEffect(active!, pml)?.name.namespaceUri === uri));
    if (owned) {
      // Keep existing namespace bindings, attributes and non-element content.
      setOoxmlAttribute(owned, ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), ns);
      alteredAttribute(owned, 'Requires', prefix);
      owned.children[owned.children.indexOf(active!)] = node as OoxmlXmlNode;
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

export function editPptxTransitionMarkup(markup: Record<string, any>, transition: Record<string, any>, changed: Set<string>) {
  if (!markup) return undefined;
  if (!transition) return Object.freeze({ ...markup, containers: Object.freeze([]) });
  const working = { ...markup, containers: markup.containers.map(cloneOoxmlNode) };
  const pml = markup.rootName.namespaceUri;
  let active = activeTransition(working).original;
  const spec = editablePptxExtensionTransition(transition) && (extensionTypes as Record<string, any>)[transition.type];
  if (spec && !is(transitionEffect(active, pml)!, spec[1], transition.type)) {
    active = addExtensionCarrier(working, transition, active);
  }
  if (!active && !working.containers.length) {
    active = makeTransition(working);
    working.containers.push(active);
  }
  for (const { node } of pptxTransitionSlots({ children: working.containers } as OoxmlXmlElement, pml)) {
    for (const [property, key] of Object.entries(attrs)) if (changed.has(property)) alteredAttribute(node, key, transition[property]);
    if (changed.has('durationMs') && node === active) writeDuration(node, transition.durationMs);
    const effect = transitionEffect(node, pml);
    if (spec) {
      if (node === active && is(effect!, spec[1], transition.type)) {
        for (const [property, key] of Object.entries(spec[2])) if (changed.has(property)) {
          alteredAttribute(effect!, key as string, property === 'morphOption' ? transition.morphOption ?? 'byObject' : transition[property]);
        }
      }
    } else if (changed.has('type') || !effect && transition.type !== 'none' && node === active) {
      replaceEffect(node, transition.type, transition, pml);
    } else if (effect?.name.namespaceUri === pml && effect!.name.localName === transition.type) {
      for (const [property, key] of Object.entries(effectAttrs)) if (changed.has(property)) alteredAttribute(effect!, key, transition[property]);
    }
  }
  return Object.freeze({ ...working, containers: Object.freeze(working.containers.map(freezePptxTiming)) });
}

export function validatePptxMorphOption(transition: Record<string, any>) {
  if (transition?.morphOption !== undefined && (transition.type !== 'morph' || !modes.has(transition.morphOption))) {
    throw new TypeError(`PPTX Morph matching is invalid: ${transition.morphOption}`);
  }
}
