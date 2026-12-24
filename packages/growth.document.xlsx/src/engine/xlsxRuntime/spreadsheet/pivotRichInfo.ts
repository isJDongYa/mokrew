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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { attr, children, flag, guid, validGuid, text, xmlRoot, type Archive, type Graph, type Issue, type Element } from './linkedExtension.js';
import { cacheProperties } from './cacheTableExtensions.js';

export const pivotRichNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData';
type Cache = {partPath: string; relationshipId: string; cacheId?: number};
type Profile = {spreadsheetml: string; relationshipAttributes: string; documentRelationships: string};
type RichInfo = Cache & {
  pivotCacheGuid: string; pivotIgnoreInvalidCache: boolean;
  recordsId?: string; recordsPart?: string; extensionCacheId?: number;
  binding: 'unresolved-id-types' | 'missing-cache-id';
  revisionUidComparison?: 'same' | 'different' | 'invalid';
};
export type PivotRichInfo = {items: RichInfo[]; issues: Issue[]};

function declaration(root: Element, main: string) {
  let found: {node: Element; index: number} | undefined;
  const isInfo = (e: Element) => e.name.namespaceUri === pivotRichNamespace && e.name.localName === 'richInfo';
  const fail = (): never => {throw new Error('unexpected richInfo host')};
  // Only a direct child of an extension of the cache definition belongs
  // to this cache. Provider-specific containers must remain opaque.
  const pending = [root];
  while (pending.length) {
    const owner = pending.pop();
    if (!owner) break;
    for (const part of children(owner)) {
      if (isInfo(part)) fail();
      if (part.name.namespaceUri !== main) continue;
      if (part.name.localName !== 'extLst') {
        if (part.name.localName !== 'sharedItems' && part.children.length) pending.push(part);
        continue;
      }
      for (const [index, ext] of children(part).entries()) {
        if (isInfo(ext)) fail();
        const content = children(ext);
        if (!content.some(isInfo)) continue;
        if (found || owner !== root || ext.name.namespaceUri !== main ||
            ext.name.localName !== 'ext' || content.length !== 1 || text(ext).trim()) fail();
        found = {node: itemAt(content, 0), index};
      }
    }
  }
  return found;
}

function readInfo(entries: Archive, graph: Graph, profile: Profile, cache: Cache): RichInfo | undefined {
  const root = xmlRoot(entries, cache.partPath, profile.spreadsheetml, 'pivotCacheDefinition', pivotRichNamespace);
  const match = declaration(root, profile.spreadsheetml);
  if (!match) return;
  const {node, index} = match;
  const rel = profile.relationshipAttributes;
  if (children(node).length || text(node).trim() || node.attributes.some(({name: key}) =>
      key.namespaceUri !== ns.xmlns && !(key.namespaceUri === rel && key.localName === 'id') &&
      (key.namespaceUri || !['pivotCacheGuid','pivotIgnoreInvalidCache'].includes(key.localName)))) {
    throw new Error('invalid richInfo content');
  }
  const pivotCacheGuid = guid(node, 'pivotCacheGuid');
  const pivotIgnoreInvalidCache = flag(node, 'pivotIgnoreInvalidCache');
  const recordsId = attr(node, 'id', rel);
  let recordsPart: string | undefined;
  if (recordsId !== undefined) {
    const links = graph.relationshipSets.find(set => set.sourcePart === cache.partPath)?.relationships;
    const link = links?.find((item: {id: string}) => item.id === recordsId);
    if (!link || link.targetMode !== 'Internal' || !entries.has(link.resolvedTarget))
      throw new Error('missing or external richInfo target');
    if (link.type === profile.documentRelationships + '/pivotCacheRecords')
      throw new Error('richInfo cannot use the ordinary pivotCacheRecords relation');
    recordsPart = link.resolvedTarget;
  }
  // [MS-XLSX] v20261118 §2.6.258 asks for a GUID equal to the preceding
  // x14 unsignedInt (§2.6.33). Preserve both identifiers without coercion.
  // Revision UIDs share a lexical type with richInfo. Compare them for
  // diagnostics only. A match cannot authorize rewriting private records.
  const revisionUid = attr(root, 'uid', ns.spreadsheetRevision2014)?.trim();
  const prior = cacheProperties(root);
  const extensionCacheId = prior && prior.index < index ? prior.properties.extensionCacheId : undefined;
  return {partPath:cache.partPath, relationshipId:cache.relationshipId, ...optionalField('cacheId', cache.cacheId), pivotCacheGuid,
    pivotIgnoreInvalidCache, ...(recordsId !== undefined && {recordsId, ...optionalField('recordsPart', recordsPart)}), ...optionalField('extensionCacheId', extensionCacheId),
    ...(revisionUid !== undefined && {revisionUidComparison: !validGuid(revisionUid)
      ? 'invalid' : pivotCacheGuid === revisionUid ? 'same' : 'different'}),
    binding: extensionCacheId === undefined ? 'missing-cache-id' : 'unresolved-id-types'};
}

export function inspectPivotRichInfo(entries: Archive, graph: Graph, profile: Profile,
    caches: readonly Cache[], namespaces: ReadonlySet<string>): PivotRichInfo | undefined {
  if (!namespaces.has(pivotRichNamespace)) return;
  const items: RichInfo[] = [], issues: Issue[] = [];
  const identifiers = new Set<string>();
  for (const cache of caches) {
    const {partPath, relationshipId} = cache;
    try {
      const info = readInfo(entries, graph, profile, cache);
      if (!info) continue;
      if (identifiers.has(info.pivotCacheGuid)) throw new Error('duplicate pivotCacheGuid');
      identifiers.add(info.pivotCacheGuid);
      items.push(info);
      issues.push({partPath, relationshipId, severity:'ignored', reason: info.binding === 'missing-cache-id'
        ? 'No preceding x14 pivotCacheId. Preserving the richInfo declaration only.'
        : 'ST_Guid and unsignedInt have incompatible value spaces. Preserving the richInfo declaration only.'});
    } catch (error) {
      issues.push({partPath, relationshipId, severity:'error', reason:error instanceof Error ? error.message : 'invalid richInfo'});
    }
  }
  return items.length || issues.length ? {items, issues} : undefined;
}
