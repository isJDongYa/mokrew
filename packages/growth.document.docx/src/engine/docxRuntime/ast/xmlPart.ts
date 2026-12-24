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
import { isList, isObject } from '@mokrew/contracts/field-values';
import type { OoxmlXmlNode, OoxmlXmlParent } from '@mokrew/document/opc/ooxml/index';
import type { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

type XmlTree = ReturnType<typeof parseOoxmlXml>;
type SourceSpan = { start: number; end: number };

export type DocxXmlPart = Readonly<{
  path: string;
  tree: XmlTree;
  modified: boolean;
}>;

const locationsByTree = new WeakMap<XmlTree, WeakMap<object, SourceSpan>>();
const originalBytesByTree = new WeakMap<XmlTree, Uint8Array>();
// Pin only the immutable import, never an intermediate edit or an archive
// handle. Its element extents can be used by the incremental XML compiler.
const sources = new WeakMap<XmlTree, DocxXmlPart>();
function inheritSource(part:DocxXmlPart,tree:XmlTree) {
  const source=sources.get(part.tree)??part;
  if(originalBytesByTree.has(source.tree))sources.set(tree,source);
}
export function docxXmlPartSource(part:DocxXmlPart) {
  const source=sources.get(part.tree);
  if (source?.path===part.path) return source;
  return undefined;
}

export type DocxArchiveReader = Pick<ReadonlyMap<string, Uint8Array>, 'get' | 'has' | 'keys' | 'size'> & {
  peekXmlTree?: (path: string) => XmlTree | undefined;
};

export function parsedDocxXmlPart(path: string, tree: XmlTree, locations: WeakMap<object, SourceSpan>,
  bytes?: Uint8Array): DocxXmlPart {
  locationsByTree.set(tree, locations);
  if (bytes !== undefined) originalBytesByTree.set(tree, bytes);
  return snapshot(path, tree, false);
}

export function originalDocxXmlPartBytes(part: DocxXmlPart) {
  return originalBytesByTree.get(part.tree);
}

export function forkDocxXmlPart(part: DocxXmlPart, path: string): DocxXmlPart {
  return Object.freeze({ ...part, path });
}

export function docxXmlPartLocations(part: Pick<DocxXmlPart,'tree'>) {
  return locationsByTree.get(part.tree);
}

/** Copy just the requested subtree and its ancestors. The location map is append-only:
 * new nodes have fresh identities and old nodes keep their immutable source spans. */
export function editDocxSubtree(part: DocxXmlPart, path: readonly number[], edit: (draft: OoxmlXmlNode) => void) {
  const locations = locationsByTree.get(part.tree);
  function remember<T extends object>(source: object, copy: T): T {
    const span = locations?.get(source);
    if (span && locations) locations.set(copy, span);
    return copy;
  }
  function clone(node: OoxmlXmlNode): OoxmlXmlNode {
    if (node.kind === 'text') return remember(node, { ...node });
    const copy = structuredClone(node);
    function map(source: OoxmlXmlNode, target: OoxmlXmlNode) {
      remember(source, target);
      if (source.kind === 'element' && target.kind === 'element') {
        source.children.forEach((child, i) => {
          const copied = target.children[i];
          if (copied) map(child, copied);
        });
      }
    }
    map(node, copy);
    return copy;
  }
  function descend<T extends OoxmlXmlParent>(node: T, depth: number): T {
    const i = path[depth];
    const child = i === undefined ? undefined : node.children[i];
    if (i === undefined || !child) throw new Error('Invalid DOCX subtree path');
    // The XML child lists are dense frozen arrays. The array iterator
    // avoids the generic per-index slice path on frozen V8 arrays.
    const children = [...node.children];
    if (depth + 1 === path.length) {
      const draft = clone(child);
      edit(draft);
      freezeXml(draft);
      children[i] = draft;
    } else {
      if (child.kind !== 'element') throw new Error('Invalid DOCX subtree path');
      children[i] = descend(child, depth + 1);
    }
    // All siblings and the parent's attributes belong to the frozen input snapshot.
    // Walking the entire body again here makes each keystroke visit every paragraph.
    Object.freeze(children);
    const copy = { ...node, children };
    Object.freeze(copy);
    return remember(node, copy);
  }
  const tree = descend(part.tree, 0);
  inheritSource(part,tree);
  if (locations) locationsByTree.set(tree, locations);
  return changedDocxXmlPart(part.path, tree);
}

export function createDocxXmlPartDraft(part: DocxXmlPart) {
  const tree = structuredClone(part.tree);
  inheritSource(part,tree);
  const original = locationsByTree.get(part.tree);
  if (original) {
    const copied = new WeakMap<object, SourceSpan>();
    const retainLocation = (source: { children?: object[] }, target: { children?: object[] }) => {
      const span = original.get(source);
      if (span) copied.set(target, span);
      source.children?.forEach((child, index) => {
        const copy = target.children?.[index];
        if (copy) retainLocation(child, copy);
      });
    };
    retainLocation(part.tree, tree);
    locationsByTree.set(tree, copied);
  }
  return {
    tree,
    commit: () => changedDocxXmlPart(part.path, tree),
  };
}

export function changedDocxXmlPart(path: string, tree: XmlTree): DocxXmlPart {
  return snapshot(path, tree, true);
}

function snapshot(path: string, tree: XmlTree, modified: boolean): DocxXmlPart {
  freezeXml(tree);
  return Object.freeze({ path, tree, modified });
}

function freezeXml(value: object) {
  if (Object.isFrozen(value)) return;
  const children = isList(value) ? value : isObject(value) ? Object.values(value) : [];
  for (const child of children) {
    if (child && typeof child === 'object') freezeXml(child);
  }
  Object.freeze(value);
}
