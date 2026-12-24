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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allDescendants, attribute, descendants, elementChildren, findParent, firstChild, firstDescendant, insertBeforeNamedChildren, removeNode,
} from '../presentation/editorXmlSupport.js';

const timeLists = new Set(['childTnLst', 'subTnLst']);
const plainName = (name: string) => ooxmlName('', name, '');
const shapeReference = (node: OoxmlXmlElement) => node.attributes.find(({ name }) => name.localName === 'spid' && !name.namespaceUri);

function timeline(timing: OoxmlXmlElement | undefined) {
  const root = descendants(timing, 'cTn').find(node => attribute(node, 'nodeType') === 'tmRoot');
  return root ? { root, children: firstChild(root, 'childTnLst') } : undefined;
}

function pruneTimeBranch(node: OoxmlXmlElement, shapes: Pick<ReadonlySet<string>, 'has'>) {
  let refersToSelection = false;
  let hasForeignShape = false;
  let authoredChildTime = false;
  let retainedChildTime = false;
  const prune = (current: OoxmlXmlElement) => {
    const ref = shapeReference(current);
    if (ref) {
      if (shapes.has(ref.value)) refersToSelection = true;
      else hasForeignShape = true;
    }
    for (const child of elementChildren(current)) {
      if (child.name.namespaceUri === node.name.namespaceUri && timeLists.has(child.name.localName)) {
        authoredChildTime ||= elementChildren(child).length > 0;
        child.children = child.children.filter(entry => entry.kind !== 'element' || pruneTimeBranch(entry, shapes));
        // CT_TimeNodeList is optional, but requires a node whenever present.
        if (elementChildren(child).length) retainedChildTime = true;
        else removeNode(current, child);
      } else prune(child);
    }
  };
  prune(node);
  return !hasForeignShape && (retainedChildTime || !authoredChildTime && refersToSelection);
}

export function captureSelectedTiming(sourceTiming: OoxmlXmlElement | undefined, shapes: Pick<ReadonlySet<string>, 'has'>) {
  if (!sourceTiming) return undefined;
  const timing = cloneOoxmlNode(sourceTiming);
  const root = timeline(timing);
  if (!root?.children) return undefined;
  root.children.children = elementChildren(root.children).filter(node => pruneTimeBranch(node, shapes));
  const builds = firstChild(timing, 'bldLst');
  if (builds) {
    builds.children = elementChildren(builds).filter(node => shapes.has(shapeReference(node)?.value ?? ''));
    if (!builds.children.length) removeNode(timing, builds);
  }
  if (!root.children.children.length && !builds?.children.length) return undefined;
  return timing;
}

function mainSequence(children: OoxmlXmlElement | undefined) {
  return elementChildren(children).flatMap(node => descendants(node, 'cTn'))
    .find(node => attribute(node, 'nodeType') === 'mainSeq');
}

export function replacePaintedTiming(slideRoot: OoxmlXmlElement, shapeId: string) {
  const timing = firstChild(slideRoot, 'timing');
  const positions = new Map<OoxmlXmlElement, number>();
  const effects = descendants(timing, 'cTn').filter(node => attribute(node, 'presetID')
    && attribute(firstDescendant(firstDescendant(node, 'cBhvr'), 'spTgt'), 'spid') === shapeId);
  const removed = new Set(effects.flatMap(node => [node, ...descendants(node, 'cTn')]).map(node => attribute(node, 'id')));
  for (const effect of effects) {
    const parent = findParent(timing, effect);
    if (!parent) continue;
    const sole = parent.name.localName === 'par' && elementChildren(parent).length === 1;
    const owner = sole ? findParent(timing, parent) : parent;
    const node = sole ? parent : effect;
    if (!owner) continue;
    const index = owner.children.indexOf(node);
    positions.set(owner, Math.min(index, positions.get(owner) ?? index));
    removeNode(owner, node);
  }
  if (descendants(timing, 'tn').some(node => removed.has(attribute(node, 'val')))) {
    throw new Error('PPTX cannot replace an effect with an explicitly dependent animation');
  }
  const builds = firstChild(timing, 'bldLst');
  if (builds) for (const build of elementChildren(builds)) {
    if (shapeReference(build)?.value === shapeId) removeNode(builds, build);
  }
  return positions;
}

export function mergeSelectedTiming(source: OoxmlXmlElement, targetRoot: OoxmlXmlElement, shapeIds: ReadonlyMap<string, string>, copyNamespaces: (copy: OoxmlXmlElement, ancestors: OoxmlXmlElement[]) => void, positions = new Map<OoxmlXmlElement, number>()) {
  if (!source) return;
  for (const node of allDescendants(source)) {
    const ref = shapeReference(node);
    if (!ref) continue;
    const id = shapeIds.get(ref.value);
    if (!id) throw new Error('PPTX copied timing refers to a shape outside the clipboard');
    setOoxmlAttribute(node, ref.name, id);
  }
  const original = timeline(source);
  if (!original?.children) return;
  const target = firstChild(targetRoot, 'timing');
  const current = timeline(target);
  const remap = new Map<string, string>();
  const originalRootId = attribute(original.root, 'id');
  const currentRootId = attribute(current?.root, 'id');
  if (originalRootId && currentRootId) remap.set(originalRootId, currentRootId);
  const used = new Set(descendants(target, 'cTn').map(node => attribute(node, 'id')));
  const srcMain = mainSequence(original.children);
  const destMain = mainSequence(current?.children);
  const srcMainChildren = firstChild(srcMain, 'childTnLst');
  const destMainChildren = firstChild(destMain, 'childTnLst');
  const sourceId = attribute(srcMain, 'id'), targetId = attribute(destMain, 'id');
  if (srcMainChildren && destMainChildren && sourceId && targetId) remap.set(sourceId, targetId);
  let next = Math.max(0, ...[...used].map(Number).filter(Number.isSafeInteger));
  for (const node of descendants(source, 'cTn')) {
    const previous = attribute(node, 'id');
    if (!previous) throw new Error('PPTX timing node has no identity');
    if (!remap.has(previous)) {
      do { next = next === 4_294_967_295 ? 1 : next + 1 } while (used.has(String(next)));
      used.add(String(next));
      remap.set(previous, String(next));
    }
    const nextId = remap.get(previous);
    if (!nextId) throw new Error('PPTX timing identity could not be mapped');
    setOoxmlAttribute(node, plainName('id'), nextId);
  }
  for (const reference of descendants(source, 'tn')) {
    if (reference.name.namespaceUri !== source.name.namespaceUri) continue;
    const nextId = remap.get(attribute(reference, 'val') ?? '');
    if (nextId) setOoxmlAttribute(reference, plainName('val'), nextId);
    else {
      const parent = findParent(source, reference);
      const condition = parent?.name.localName === 'cond' ? parent : undefined;
      if (!condition) throw new Error('PPTX copied timing refers to an unavailable time node');
      const list = findParent(source, condition);
      removeNode(list, condition);
      // A copied branch may lose the only trigger on an unselected time
      // node. None of the optional CT_TLTimeConditionList hosts allow zero.
      if (!elementChildren(list).length) removeNode(findParent(source, list), list);
    }
  }
  if (!target) {
    insertBeforeNamedChildren(targetRoot, source, ['extLst']);
    return;
  }
  if (!current?.children) throw new Error('PPTX destination timing tree has no root child list');
  const moveFrom = (parent: OoxmlXmlElement) => elementChildren(parent).map(node => {
    const ancestors: OoxmlXmlElement[] = [];
    for (let ancestor: OoxmlXmlElement | undefined = parent; ancestor; ancestor = findParent(source, ancestor)) {
      ancestors.push(ancestor);
      if (ancestor === source) break;
    }
    copyNamespaces(node, ancestors);
    return node;
  });
  const insert = (from: OoxmlXmlElement, into: OoxmlXmlElement) => into.children.splice(positions.get(into) ?? into.children.length, 0, ...moveFrom(from));
  if (srcMainChildren && destMainChildren) {
    insert(srcMainChildren, destMainChildren);
    const sequenceBranch = srcMain && elementChildren(original.children).find(branch => descendants(branch, 'cTn').includes(srcMain));
    if (sequenceBranch) removeNode(original.children, sequenceBranch);
  }
  insert(original.children, current.children);
  const srcBuilds = firstChild(source, 'bldLst');
  if (srcBuilds) {
    let builds = firstChild(target, 'bldLst');
    if (!builds) {
      builds = ooxmlElement(srcBuilds.name, srcBuilds.attributes);
      insertBeforeNamedChildren(target, builds, ['extLst']);
    }
    builds.children.push(...moveFrom(srcBuilds));
  }
}
