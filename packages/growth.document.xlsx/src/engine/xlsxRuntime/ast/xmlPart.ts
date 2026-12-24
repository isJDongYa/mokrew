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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

export type XlsxXmlTree = ReturnType<typeof parseOoxmlXml>;
export type XlsxSourceSpan = Readonly<{ start: number; end: number }>;

export type XlsxXmlPart = Readonly<{
  path: string;
  tree: XlsxXmlTree;
  modified: boolean;
}>;

const sources = new WeakMap<XlsxXmlTree, { bytes?: Uint8Array; locations: WeakMap<object, XlsxSourceSpan> }>();

export function parsedXlsxXmlPart(path: string, tree: XlsxXmlTree, bytes: Uint8Array, locations: WeakMap<object, XlsxSourceSpan>) {
  sources.set(tree, { bytes, locations });
  return snapshot(path, tree, false);
}

export function originalXlsxXmlPartBytes({ tree }: XlsxXmlPart) {
  return sources.get(tree)?.bytes;
}

export function xlsxXmlPartLocations({ tree }: XlsxXmlPart) {
  return sources.get(tree)?.locations;
}

export function createXlsxXmlPartDraft(part: XlsxXmlPart) {
  const tree = structuredClone(part.tree);
  const source = sources.get(part.tree);
  if (source) {
    const locations = new WeakMap<object, XlsxSourceSpan>();
    copyLocations(part.tree, tree, source.locations, locations);
    sources.set(tree, { ...optionalField('bytes', source.bytes), locations });
  }
  return { tree, commit: () => changedXlsxXmlPart(part.path, tree) };
}

export function changedXlsxXmlPart(path: string, tree: XlsxXmlTree) {
  return snapshot(path, tree, true);
}

function snapshot(path: string, tree: XlsxXmlTree, modified: boolean): XlsxXmlPart {
  freezeXml(tree);
  return Object.freeze({ path, tree, modified });
}

function freezeXml<T extends object>(value: T) {
  for (const key in value) {
    if (!Object.hasOwn(value,key)) continue;
    const child=value[key];
    if (child && typeof child === 'object' && !Object.isFrozen(child)) freezeXml(child);
  }
  Object.freeze(value);
}

type XmlNode = { kind?: string; children?: XmlNode[] };
function copyLocations(before: XmlNode, after: XmlNode, source: WeakMap<object, XlsxSourceSpan>,
  destination: WeakMap<object, XlsxSourceSpan>) {
  const location = source.get(before);
  if (location) destination.set(after, location);
  const children=after.children;
  if (children) before.children?.forEach((child,index)=>copyLocations(child,itemAt(children,index),source,destination));
}

export function readonlyXlsxXmlParts(parts: ReadonlyMap<string, XlsxXmlPart>): ReadonlyMap<string, XlsxXmlPart> {
  const view: ReadonlyMap<string, XlsxXmlPart> = Object.freeze({
    size: parts.size,
    get: parts.get.bind(parts),
    has: parts.has.bind(parts),
    keys: parts.keys.bind(parts),
    entries: parts.entries.bind(parts),
    values: parts.values.bind(parts),
    [Symbol.iterator]: parts[Symbol.iterator].bind(parts),
    forEach(visit: (part: XlsxXmlPart, path: string, map: ReadonlyMap<string, XlsxXmlPart>) => void, receiver?: unknown) {
      for (const [path, part] of parts) visit.call(receiver, part, path, view);
    },
  });
  return view;
}
