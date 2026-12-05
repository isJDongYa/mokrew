// @ts-nocheck
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, cloneOoxmlNode, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { freezePptxTiming } from './timingModel.js';

const compatibility = OOXML_NAMESPACE.markupCompatibility;
const morph = OOXML_NAMESPACE.powerpoint2015Morph;
const durationNamespace = OOXML_NAMESPACE.powerpoint2010;
const attrs = { speed: 'spd', advanceOnClick: 'advClick', advanceAfterMs: 'advTm' };
const effectAttrs = { direction: 'dir', orientation: 'orient', throughBlack: 'thruBlk', spokes: 'spokes' };
const modes = new Set(['byObject', 'byWord', 'byChar']);
const milliseconds = { h: 3_600_000, min: 60_000, s: 1_000, ms: 1, 'µs': .001, ns: .000001 };

function named(node, namespace, localName) {
  return node && childOoxmlElements(node, namespace, localName)[0];
}

function is(node, namespace, name) {
  return node.kind === 'element' && node.name.namespaceUri === namespace && node.name.localName === name;
}

function branches(node) {
  return childOoxmlElements(node, compatibility).filter(child => ['Choice', 'Fallback'].includes(child.name.localName));
}

/** Markup carrying a slide-level transition may be wrapped by one or more MCE branches. */
export function pptxTransitionSlots(parent, namespace, fallback = false) {
  return parent.children.flatMap(node => {
    if (is(node, namespace, 'transition')) return [{ parent, node, fallback }];
    return is(node, compatibility, 'AlternateContent')
      ? branches(node).flatMap(branch => pptxTransitionSlots(branch, namespace, fallback || branch.name.localName === 'Fallback'))
      : [];
  });
}

function isolatedCarrier(node, namespace) {
  const container = cloneOoxmlNode(node);
  function retainOnlyTransitions(parent) {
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

export function capturePptxTransitionMarkup(slideRoot, partPath, relationships) {
  const rootName = Object.freeze({ ...slideRoot.name });
  const scope = Object.freeze(slideRoot.attributes.filter(({ name }) =>
    [OOXML_NAMESPACE.xmlns, compatibility].includes(name.namespaceUri))
    .map(({ name, value }) => Object.freeze({ name: Object.freeze({ ...name }), value })));
  const containers = childOoxmlElements(slideRoot).filter(node => is(node, rootName.namespaceUri, 'transition')
    || is(node, compatibility, 'AlternateContent') && pptxTransitionSlots({ children: [node] }, rootName.namespaceUri).length > 0)
    .map(node => freezePptxTiming(isolatedCarrier(node, rootName.namespaceUri)));
  const referenceIds = new Set(pptxTransitionSoundReferences({ children: containers }).map(ref => ref.value));
  return Object.freeze({
    sourcePart: partPath, rootName, scope, containers: Object.freeze(containers),
    occupiedRelationshipIds: Object.freeze(relationships.map(({ id }) => id)),
    relationships: Object.freeze(relationships.filter(({ id, type }) => referenceIds.has(id) && /\/audio$/u.test(type))),
  });
}

export function emptyPptxTransitionMarkup(ast, slide) {
  const namespace = ast.source.conformance === 'strict' ? OOXML_NAMESPACE.strictPresentationml : OOXML_NAMESPACE.presentationml;
  const root = ooxmlElement(ooxmlName('p', 'sld', namespace), [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: namespace },
  ]);
  return capturePptxTransitionMarkup(root, slide.partPath, []);
}

export function copyPptxTransitionMarkup(source, target) {
  const containers = source.containers.map(cloneOoxmlNode);
  const allocated = new Set(target.occupiedRelationshipIds);
  const current = new Map(target.relationships.map(item => [item.id, item]));
  const ids = new Map();
  let suffix = 1;
  const relationships = source.relationships.map(relation => {
    let id = relation.id;
    const existing = current.get(id);
    const matches = candidate => candidate?.type === relation.type && candidate?.targetMode === relation.targetMode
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

export function pptxTransitionSoundReferences(parent) {
  const references = [];
  visitOoxmlElements(parent, element => {
    if (element.name.localName !== 'snd') return;
    for (const attr of element.attributes) {
      if (attr.name.localName === 'embed'
          && [OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes].includes(attr.name.namespaceUri)) {
        references.push(attr);
      }
    }
  });
  return references;
}

export function pptxTransitionDuration(value) {
  const match = typeof value === 'string' && /^(\d+(?:\.\d+)?)(h|min|s|ms|µs|ns)?$/u.exec(value);
  if (!match) return undefined;
  const measured = Number(match[1]) * milliseconds[match[2] ?? 'ms'];
  return measured <= Number.MAX_SAFE_INTEGER ? measured : undefined;
}

function parseInteger(value) {
  const n = Number(value);
  return Number.isSafeInteger(n) ? n : undefined;
}

function projectedTransition(node, markup, addResource) {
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
  const optionalBool = value => value === undefined ? undefined : ['1', 'true', 'on'].includes(value);
  const expose = (object) => Object.fromEntries(Object.entries(object).filter(([, value]) => value !== undefined));
  return Object.freeze(expose({
    type: effect?.name.localName ?? 'none',
    morphOption: effect?.name.namespaceUri === morph ? getOoxmlAttribute(effect, '', 'option') : undefined,
    direction: getOoxmlAttribute(effect, '', 'dir'),
    orientation: getOoxmlAttribute(effect, '', 'orient'),
    throughBlack: optionalBool(getOoxmlAttribute(effect, '', 'thruBlk')),
    spokes: parseInteger(getOoxmlAttribute(effect, '', 'spokes')),
    advanceAfterMs: parseInteger(getOoxmlAttribute(node, '', 'advTm')),
    advanceOnClick: optionalBool(getOoxmlAttribute(node, '', 'advClick')) ?? true,
    durationMs: pptxTransitionDuration(getOoxmlAttribute(node, durationNamespace, 'dur')),
    speed: getOoxmlAttribute(node, '', 'spd') ?? 'fast',
    sound: start ? Object.freeze({ relationshipId, ...(resourceId ? { resourceId } : {}),
      ...(soundName ? { name: soundName } : {}), loop: optionalBool(getOoxmlAttribute(start, '', 'loop')) ?? false }) : undefined,
    stopSound: named(soundAction, pml, 'endSnd') ? true : undefined,
  }));
}

function nativeDocument(markup) {
  return { kind: 'document', children: [ooxmlElement(markup.rootName, markup.scope, markup.containers)] };
}

function activeTransition(markup, supported = SUPPORTED_PPTX_NAMESPACES) {
  const originals = new WeakMap();
  const projection = processMarkupCompatibility(nativeDocument(markup), supported, {
    onElement(original, effective) {
      if (is(original, markup.rootName.namespaceUri, 'transition')) originals.set(effective, original);
    },
  });
  const root = childOoxmlElements(projection)[0];
  const node = named(root, markup.rootName.namespaceUri, 'transition');
  return { node, original: node && originals.get(node) };
}

export function effectivePptxSlideTransition(markup) {
  return markup?.containers.length ? activeTransition(markup).node : undefined;
}

export function projectPptxTransitionMarkup(markup, addResource = id => id) {
  if (!markup) return {};
  const active = effectivePptxSlideTransition(markup);
  const fallback = pptxTransitionSlots({ children: markup.containers }, markup.rootName.namespaceUri).find(slot => slot.fallback)?.node;
  return {
    transition: projectedTransition(active, markup, addResource),
    ...(fallback && active ? { transitionFallback: projectedTransition(fallback, markup, addResource) } : {}),
  };
}

function transitionEffect(node, namespace) {
  return node && childOoxmlElements(node).find(({ name }) =>
    name.namespaceUri !== namespace || !['sndAc', 'extLst'].includes(name.localName));
}

function alteredAttribute(node, key, value) {
  setOoxmlAttribute(node, ooxmlName('', key, ''), value === undefined
    ? undefined : typeof value === 'boolean' ? value ? '1' : '0' : String(value));
}

function writeDuration(node, value) {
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

function makeTransition(markup) {
  return ooxmlElement(ooxmlName(markup.rootName.prefix, 'transition', markup.rootName.namespaceUri));
}

function replaceEffect(node, type, transition, namespace) {
  const before = transitionEffect(node, namespace);
  if (before) node.children.splice(node.children.indexOf(before), 1);
  if (type === 'none') return;
  const next = type === 'morph' ? ooxmlElement(ooxmlName('p159', type, morph))
    : ooxmlElement(ooxmlName(node.name.prefix, type, namespace));
  if (type === 'morph') alteredAttribute(next, 'option', transition.morphOption ?? 'byObject');
  else for (const [property, key] of Object.entries(effectAttrs)) alteredAttribute(next, key, transition[property]);
  node.children.unshift(next);
}

function addMorphCarrier(markup, transition, active) {
  const pml = markup.rootName.namespaceUri;
  const node = active ? cloneOoxmlNode(active) : makeTransition(markup);
  const fallback = active ? cloneOoxmlNode(active) : makeTransition(markup);
  replaceEffect(node, 'morph', transition, pml);
  if (!active || transitionEffect(fallback, pml)?.name.namespaceUri !== pml) replaceEffect(fallback, 'fade', {}, pml);
  const choice = ooxmlElement(ooxmlName('mc', 'Choice', compatibility), [
    { name: ooxmlName('', 'Requires', ''), value: 'p159' },
  ], [node]);
  const first = markup.containers.find(container => is(container, compatibility, 'AlternateContent'));
  if (first) {
    setOoxmlAttribute(choice, ooxmlName('xmlns', 'mc', OOXML_NAMESPACE.xmlns), compatibility);
    setOoxmlAttribute(choice, ooxmlName('xmlns', 'p159', OOXML_NAMESPACE.xmlns), morph);
    first.children.unshift(choice);
  } else {
    const last = ooxmlElement(ooxmlName('mc', 'Fallback', compatibility), [], [fallback]);
    markup.containers = [ooxmlElement(ooxmlName('mc', 'AlternateContent', compatibility), [
      { name: ooxmlName('xmlns', 'mc', OOXML_NAMESPACE.xmlns), value: compatibility },
      { name: ooxmlName('xmlns', 'p159', OOXML_NAMESPACE.xmlns), value: morph },
    ], [choice, last])];
  }
  return node;
}

export function editPptxTransitionMarkup(markup, transition, changed) {
  if (!markup) return undefined;
  if (!transition) return Object.freeze({ ...markup, containers: Object.freeze([]) });
  const working = { ...markup, containers: markup.containers.map(cloneOoxmlNode) };
  const pml = markup.rootName.namespaceUri;
  let active = activeTransition(working).original;
  if (transition.type === 'morph' && transitionEffect(active, pml)?.name.namespaceUri !== morph) {
    active = addMorphCarrier(working, transition, active);
  }
  if (!active && !working.containers.length) {
    active = makeTransition(working);
    working.containers.push(active);
  }
  for (const { node } of pptxTransitionSlots({ children: working.containers }, pml)) {
    for (const [property, key] of Object.entries(attrs)) if (changed.has(property)) alteredAttribute(node, key, transition[property]);
    if (changed.has('durationMs') && node === active) writeDuration(node, transition.durationMs);
    const effect = transitionEffect(node, pml);
    if (transition.type === 'morph') {
      if (node === active && effect?.name.namespaceUri === morph && changed.has('morphOption')) {
        alteredAttribute(effect, 'option', transition.morphOption ?? 'byObject');
      }
    } else if (changed.has('type') || !effect && transition.type !== 'none' && node === active) {
      replaceEffect(node, transition.type, transition, pml);
    } else if (effect?.name.namespaceUri === pml && effect.name.localName === transition.type) {
      for (const [property, key] of Object.entries(effectAttrs)) if (changed.has(property)) alteredAttribute(effect, key, transition[property]);
    }
  }
  return Object.freeze({ ...working, containers: Object.freeze(working.containers.map(freezePptxTiming)) });
}

export function validatePptxMorphOption(transition) {
  if (transition?.morphOption !== undefined && (transition.type !== 'morph' || !modes.has(transition.morphOption))) {
    throw new TypeError(`PPTX Morph matching is invalid: ${transition.morphOption}`);
  }
}
