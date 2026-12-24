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
import { pptxDictionary } from '../ast/dictionary.js';
import { posix } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import type { PartMove } from '../ast/conventionalPaths.js';

export function useConventionalPaths(entries: Map<string, Uint8Array>, plan: readonly PartMove[]) {
  if (!plan.length) return;
  const model = parseOoxmlPackageModel(entries, { allowUnnamedCustomProperties:true, packIri:true });
  // Other requested cleanup may already have removed a hidden slide or image.
  const moved = new Map(plan.filter(item => entries.has(item.from)).map(item => [item.from,item.to]));
  const address = (path:string) => moved.get(path) ?? path;
  for (const set of model.relationshipSets) {
    const owner = address(set.sourcePart);
    if (owner !== set.sourcePart) {
      moved.set(set.relationshipPart, posix.join(posix.dirname(owner), '_rels', posix.basename(owner) + '.rels'));
    }
  }
  const existing = new Set(Array.from(entries.keys(), name => name.toLowerCase()));
  const overrides: Record<string,string | null> = pptxDictionary();
  const current = model.contentTypes.overrides as Record<string, string>;
  const names = new Map(Object.keys(current).map(part => [part.toLowerCase(), part]));
  for (const [from,to] of moved) {
    const bytes = entries.get(from);
    if (!bytes || existing.has(to.toLowerCase())) throw new Error('不能移动交付副本部件 ' + from + ' → ' + to);
    existing.add(to.toLowerCase());
    entries.set(to, bytes);
    entries.delete(from);
    const override = names.get('/' + from.toLowerCase());
    if (override) {
      overrides[override] = null;
      const type = current[override];
      if (type !== undefined) overrides[to] = type;
    }
  }
  if (Object.keys(overrides).length) updateOoxmlContentTypes(entries, {overrides});
  for (const set of model.relationshipSets) {
    const owner = address(set.sourcePart);
    const upsert: { id:string; type:string; target:string; targetMode:'Internal' }[] = [];
    for (const relation of set.relationships) {
      if (relation.targetMode === 'External') {
        if (posix.dirname(owner) !== posix.dirname(set.sourcePart) && !/^[a-z][a-z0-9+.\-]*:/iu.test(relation.target)) {
          throw new Error('不能更改相对外链的基准路径 ' + set.sourcePart);
        }
        continue;
      }
      const old = relation.resolvedTarget.replace(/[?#].*$/u, '');
      if (owner === set.sourcePart && !moved.has(old)) continue;
      const target = posix.relative(posix.dirname('/' + owner), '/' + address(old)) + relation.resolvedTarget.slice(old.length);
      if (target !== relation.target) upsert.push({id:relation.id, type:relation.type, target, targetMode:'Internal'});
    }
    if (upsert.length) updateOoxmlRelationships(entries, owner, {upsert,relationshipIdSyntax:'ncname'});
  }
}
