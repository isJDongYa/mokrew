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
import { sharesDeferredOoxmlResource } from '@mokrew/document/opc/opc/package';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { retainedOoxmlReferences } from '@mokrew/document/opc/ooxml/relationships';
import { readXlsxPackageGraph } from './partTrees.js';

type Archive = ReadonlyMap<string, Uint8Array>;
type Graph = ReturnType<typeof readXlsxPackageGraph>;
type Issue = { kind: string; cycle?: readonly string[] };

// A private package attachment may refer back to itself. It is safe to
// carry through only if isolated from the entire workbook, including links
// *into* the attachment. Package-level roots do not connect sibling parts.
function attachment(model: Graph, workbook: string, seeds: ReadonlySet<string>) {
  const neighbors = new Map<string, Set<string>>();
  const connect = (a: string, b: string) => {
    if (!neighbors.has(a)) neighbors.set(a, new Set<string>());
    neighbors.get(a)?.add(b);
  };
  const roots = new Map<string, string>();
  for (const { sourcePart, relationships } of model.relationshipSets) {
    for (const edge of relationships) {
      if (edge.targetMode !== 'Internal') continue;
      const target = edge.resolvedTarget.split(/[?#]/u, 1)[0]??'';
      if (!sourcePart) roots.set(edge.id, target);
      else {
        connect(sourcePart, target);
        connect(target, sourcePart);
      }
    }
  }
  const parts = new Set(seeds);
  for (const part of parts) {
    if (part === workbook) return;
    for (const next of neighbors.get(part) ?? []) parts.add(next);
  }
  const ids = new Set<string>();
  for (const [id, target] of roots) if (parts.has(target)) ids.add(id);
  const contentType = (path: string) => ooxmlContentTypeForPart(model.contentTypes, path);
  const retained = retainedOoxmlReferences(model.relationshipSets, '', ids, contentType);
  const covered = new Set(retained.targets);
  for (const name of parts) if (!covered.has(name)) return;
  return { ...retained, types: retained.targets.map(contentType) };
}

// No exception for conversions, broken edges, new cycles, or changes to
// bytes, content types, incoming bindings or nested relationships.
export function retainedAttachmentCycles(source: Archive | undefined, output: Archive,
  graph: Graph, workbook: string, issues: readonly Issue[]) {
  if (!source || !issues.length) return false;
  const seeds = new Set<string>();
  for (const issue of issues) {
    if (issue.kind !== 'cycle' || !issue.cycle?.length) return false;
    for (const part of issue.cycle) seeds.add(part);
  }
  const after = attachment(graph, workbook, seeds);
  if (!after || !isDeepStrictEqual(after, attachment(readXlsxPackageGraph(source), workbook, seeds))) return false;
  return after.targets.every(path => {
    if (!source.has(path) || !output.has(path)) return false;
    if (sharesDeferredOoxmlResource(source, output, path)) return true;
    const a = source.get(path), b = output.get(path);
    if (!a || !b) return false;
    return a === b || Buffer.compare(a,b) === 0;
  });
}
