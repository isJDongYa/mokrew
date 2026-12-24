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
import { itemAt } from '@mokrew/contracts/field-values';
import type { WorkbookPackagePart, WorkbookPackageRelationship, WorkbookSignature, WorkbookUnreferencedPart } from '@mokrew/contracts/spreadsheet-package';

type Report = { parts: readonly WorkbookPackagePart[]; relationships: readonly WorkbookPackageRelationship[]; signatures: readonly WorkbookSignature[];
  relationshipSets: readonly { sourcePart: string; relationshipPart: string }[] };

export function previewUnreferencedWorkbookParts(report: Report, signal?: AbortSignal): WorkbookUnreferencedPart[] {
  const internal = new Map<string, string[]>();
  const relationshipParts = new Set<string>();
  for (const set of report.relationshipSets) {
    internal.set(set.sourcePart, [set.relationshipPart]);
    relationshipParts.add(set.relationshipPart);
  }
  for (const relation of report.relationships) {
    signal?.throwIfAborted();
    if (relation.mode === 'Internal' && !relation.issue) internal.get(relation.source)?.push(itemAt(relation.resolved.split(/[?#]/u, 1), 0));
  }
  const protectedParts = report.signatures.flatMap(signature => (signature.coverage ?? []).flatMap(reference => reference.part ?? []));
  const pending = ['', '[Content_Types].xml', '_rels/.rels', ...protectedParts];
  const reachable = new Set<string>();
  while (pending.length) {
    signal?.throwIfAborted();
    const path = pending.pop();
    if (path===undefined) break;
    if (reachable.has(path)) continue;
    reachable.add(path);
    for (const child of internal.get(path) ?? []) pending.push(child);
  }
  return report.parts.filter(part => !reachable.has(part.path)).map(part => ({
    ...part, reason: relationshipParts.has(part.path) ? 'relationship-part' : part.incoming ? 'unreachable' : 'unlinked',
  }));
}
