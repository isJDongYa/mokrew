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
import { isDeepStrictEqual } from 'node:util';
import { writeArchiveText, cloneOoxmlResources, sharesDeferredOoxmlResource } from '@mokrew/document/opc/opc/package';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { decodeOoxmlXmlSource, parseOoxmlXml, type OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseOoxmlPackageModel, ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { serializeXlsxXmlText } from './xmlPartBytes.js';
import type { XlsxXmlPart, XlsxXmlTree } from '../ast/xmlPart.js';

export const xlsxXmlPartDrafts = Symbol('xlsx.xmlPartDrafts');
export const xlsxXmlPartReader = Symbol('xlsx.xmlPartReader');

type PartState = ReadonlyMap<string, Uint8Array | XlsxXmlPart>;
export type XlsxPartDrafts = Omit<OoxmlPartDrafts, 'write'> & {
  write(path: string, tree: XlsxXmlTree): boolean;
  delete(path: string): boolean;
  copy(source: string, target: string): void;
  allocateObjectIdentity?: () => string;
  snapshot(): PartState;
};

export type PartArchive = Pick<ReadonlyMap<string, Uint8Array>, 'get'> & {
  [xlsxXmlPartDrafts]?: XlsxPartDrafts;
  [xlsxXmlPartReader]?(path: string): XlsxXmlTree | undefined;
};
type WritableXmlTree = Omit<XlsxXmlTree, 'kind' | 'children'> & { kind?: string; children: unknown[] };

export function xlsxPartDrafts(entries: PartArchive): XlsxPartDrafts | undefined {
  return entries[xlsxXmlPartDrafts];
}

// XML bindings are determined by package roles, not filename extensions.
// A UTF-16 part may be named *.data, as in the estuary custom XML fixture.
function readPartSource(entries:PartArchive,path:string):string {
  const normalized=normalizePartPath(path);
  const bytes=normalized?entries.get(normalized):undefined;
  if(!bytes)throw new Error('OOXML part is missing: '+path);
  return decodeOoxmlXmlSource(bytes);
}

export function readXlsxPartTree(entries: PartArchive, path: string): XlsxXmlTree {
  const drafts = xlsxPartDrafts(entries);
  const normalized = normalizePartPath(path);
  if (drafts && normalized) return drafts.read(normalized);
  const current = normalized && entries[xlsxXmlPartReader]?.(normalized);
  if (current) return structuredClone(current);
  return parseOoxmlXml(readPartSource(entries, path), path);
}

export function inspectXlsxPartTree(entries: PartArchive, path: string): XlsxXmlTree {
  const normalized = normalizePartPath(path);
  const current = normalized && entries[xlsxXmlPartReader]?.(normalized);
  if (current) return current;
  return parseOoxmlXml(readPartSource(entries, path), path);
}

export function readXlsxPackageGraph(entries: PartArchive & Pick<ReadonlyMap<string, Uint8Array>, 'has' | 'keys'>) {
  return parseOoxmlPackageModel(entries as Parameters<typeof parseOoxmlPackageModel>[0], { readXmlPart: (path: string) => inspectXlsxPartTree(entries, path) });
}

// A read-only view for both parser and print projections. Keep the lazy
// content-type map tied to the exact source view, including staged edits.
export function xlsxPreviewSource(entries: ReadonlyMap<string, Uint8Array>,
    readXmlPart: (path: string) => XlsxXmlTree = path => inspectXlsxPartTree(entries, path)) {
  let graph: ReturnType<typeof readXlsxPackageGraph> | undefined;
  return {
    readXmlPart,
    contentType(path: string) {
      graph ??= readXlsxPackageGraph(entries);
      return ooxmlContentTypeForPart(graph.contentTypes, path);
    },
  };
}

export function copyXlsxPackagePart(
  entries: PartArchive & Pick<Map<string, Uint8Array>, 'set'>,
  source: string,
  target: string,
): void {
  const drafts = xlsxPartDrafts(entries);
  if (drafts) {
    drafts.copy(source, target);
    return;
  }
  const bytes = entries.get(source);
  if (!bytes) throw new Error('XLSX copied part is missing: ' + source);
  entries.set(target, new Uint8Array(bytes));
}

export function writeXlsxPartTree(
  entries: PartArchive & Pick<Map<string, Uint8Array>, 'has' | 'set'>,
  path: string,
  tree: WritableXmlTree,
): boolean {
  const normalized = normalizePartPath(path);
  if (!normalized) throw new Error('Invalid OOXML part path: ' + path);
  const drafts = xlsxPartDrafts(entries);
  if (drafts) {
    const document = tree.kind === 'document' ? tree : { ...tree, kind: 'document' };
    return drafts.write(normalized, document as XlsxXmlTree);
  }
  const serialized = serializeXlsxXmlText(tree as XlsxXmlTree);
  if (entries.has(normalized) && serialized === readPartSource(entries, normalized)) return false;
  writeArchiveText(entries, normalized, serialized);
  return true;
}

export function writeXlsxTemplatePart(
  entries: PartArchive & Pick<Map<string, Uint8Array>, 'has' | 'set'>,
  path: string,
  xml: string,
): boolean {
  if (xlsxPartDrafts(entries)) return writeXlsxPartTree(entries, path, parseOoxmlXml(xml, path));
  if (entries.has(path) && readPartSource(entries, path) === xml) return false;
  writeArchiveText(entries, path, xml);
  return true;
}

export function snapshotXlsxPartState(entries: ReadonlyMap<string, Uint8Array> & PartArchive): PartState {
  return xlsxPartDrafts(entries)?.snapshot() ?? cloneOoxmlResources(entries);
}

export function snapshotXlsxAuthoredParts(
  xmlParts: ReadonlyMap<string, XlsxXmlPart>,
  resources: ReadonlyMap<string, Uint8Array>,
): PartState {
  const snapshot:Map<string, Uint8Array | XlsxXmlPart> = cloneOoxmlResources(resources);
  for (const [path, part] of xmlParts) {
    if (part.modified || !snapshot.has(path)) snapshot.set(path, part);
  }
  return snapshot;
}

export function diffXlsxPartState(
  before: PartState,
  entries: ReadonlyMap<string, Uint8Array> & PartArchive,
): string[] {
  return compareXlsxPartStates(before, xlsxPartDrafts(entries)?.snapshot() ?? entries);
}

export function compareXlsxPartStates(before: PartState, after: PartState): string[] {
  const paths = new Set([...before.keys(), ...after.keys()]);
  return [...paths].filter(path => !sharesDeferredOoxmlResource(before,after,path) && !samePart(before.get(path), after.get(path))).sort();
}

function samePart(left: XlsxXmlPart | Uint8Array | undefined, right: XlsxXmlPart | Uint8Array | undefined) {
  if (left === right) return true;
  if (!left || !right) return false;
  if (left instanceof Uint8Array && right instanceof Uint8Array) return Buffer.from(left.buffer,left.byteOffset,left.byteLength).equals(right);
  if (left instanceof Uint8Array || right instanceof Uint8Array) return false;
  return isDeepStrictEqual(left.tree, right.tree);
}
