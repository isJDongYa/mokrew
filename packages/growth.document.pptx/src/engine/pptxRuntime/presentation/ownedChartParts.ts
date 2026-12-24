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
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { allocateSiblingPart, relationshipPart, relativeTarget } from './editorXmlSupport.js';
import { pptxRelationshipsFor } from './package.js';

type PackageEntries = Map<string, Uint8Array>;
type PackageModel = Parameters<typeof pptxRelationshipsFor>[0];
type PartRelationship = {
  id: string;
  type: string;
  targetMode: string;
  resolvedTarget?: string;
};

export function isPptxChartRelationship(type: string): boolean {
  return type.endsWith('/chart') || type === 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
}

/** A chart owns its native data. Its appearance, image and external relationships keep their original targets. */
export function clonePptxOwnedChartPart(
  entries: PackageEntries, model: PackageModel, sourceChartPart: string,
) {
  const chartPart = copyPart(entries, model, sourceChartPart, 'mokrew-chart-copy-');
  const workbooks = new Map<string, string>();
  for (const relation of pptxRelationshipsFor(model, sourceChartPart) as readonly PartRelationship[]) {
    const target = relation.resolvedTarget;
    if (relation.targetMode !== 'Internal' || !relation.type.endsWith('/package') || !target || !entries.has(target)) continue;
    const owned = workbooks.get(target) ?? copyPart(entries, model, target, 'mokrew-chart-data-copy-');
    workbooks.set(target, owned);
    updateOoxmlRelationships(entries, chartPart, {
      upsert: [{ id: relation.id, type: relation.type, target: relativeTarget(chartPart, owned), targetMode: 'Internal' }],
    });
  }
  return { partPath: chartPart, workbooks };
}

export function isolatePptxChartWorkbook(
  entries: PackageEntries, model: PackageModel, chartPart: string, workbookPart: string,
): string {
  const shared = model.relationshipSets.some(({ sourcePart, relationships }: {
    sourcePart: string; relationships: readonly PartRelationship[];
  }) => sourcePart !== chartPart && relationships.some(relation =>
    relation.targetMode === 'Internal' && relation.resolvedTarget === workbookPart));
  if (!shared) return workbookPart;

  const owned = copyPart(entries, model, workbookPart, 'mokrew-chart-data-copy-');
  const relations = (pptxRelationshipsFor(model, chartPart) as readonly PartRelationship[]).filter(relation =>
    relation.targetMode === 'Internal' && relation.type.endsWith('/package') && relation.resolvedTarget === workbookPart);
  updateOoxmlRelationships(entries, chartPart, {
    upsert: relations.map(relation => ({
      id: relation.id, type: relation.type, target: relativeTarget(chartPart, owned), targetMode: 'Internal',
    })),
  });
  return owned;
}

export function detachedPptxChartWorkbooks(
  model: PackageModel, removedCharts: readonly string[], removedOwners: ReadonlySet<string>,
): string[] {
  const targets = new Set<string>();
  for (const chart of removedCharts) {
    for (const relation of pptxRelationshipsFor(model, chart) as readonly PartRelationship[]) {
      if (relation.targetMode === 'Internal' && relation.type.endsWith('/package') && relation.resolvedTarget) {
        targets.add(relation.resolvedTarget);
      }
    }
  }
  if (!targets.size) return [];
  for (const { sourcePart, relationships } of model.relationshipSets) {
    if (removedOwners.has(sourcePart)) continue;
    for (const relation of relationships as readonly PartRelationship[]) {
      if (relation.targetMode === 'Internal' && relation.resolvedTarget) targets.delete(relation.resolvedTarget);
    }
  }
  return [...targets];
}

function copyPart(entries: PackageEntries, model: PackageModel, sourcePart: string, stem: string): string {
  const part = allocateSiblingPart(entries, sourcePart, stem) as string;
  const bytes = entries.get(sourcePart);
  if (!bytes) throw new Error('PPTX chart dependency is missing: ' + sourcePart);
  entries.set(part, bytes);
  const authoredRelationships = entries.get(relationshipPart(sourcePart));
  if (authoredRelationships) entries.set(relationshipPart(part), authoredRelationships);
  const contentType = ooxmlContentTypeForPart(model.contentTypes, sourcePart);
  if (contentType && ooxmlContentTypeForPart(model.contentTypes, part) !== contentType) {
    updateOoxmlContentTypes(entries, { overrides: { [part]: contentType } });
  }
  return part;
}
