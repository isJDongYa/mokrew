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
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { CHART_WORKBOOK_TYPE } from '@mokrew/document/drawing/chart-creation';
import type { PptxChartInsertion } from '../ast/chartInsertion.js';
import { createPptxChart } from '../presentation/chartCreation.js';
import { CHART_CONTENT_TYPE } from '../presentation/editorConstants.js';
import { firstDescendant, relationshipPart, relativeTarget, slideEditContext } from '../presentation/editorXmlSupport.js';
import { writePptxContentDrawing } from './placeholderContent.js';

export function writePptxChartInsertion(entries: Map<string, Uint8Array>, insertion: PptxChartInsertion): void {
  const { slideId, shapeId, name, bounds, chartPart, workbookPart, relationshipId, workbookRelationshipId, seed } = insertion;
  const context = slideEditContext(entries, slideId);
  const tree = firstDescendant(context.slideRoot, 'spTree');
  if (!tree) throw new Error('PPTX slide shape tree is missing: ' + context.slide.partPath);
  if (context.slide.relationships.some((relation: { id: string }) => relation.id === relationshipId)) {
    throw new Error('PPTX chart relationship already exists: ' + relationshipId);
  }
  const existing = new Set([...entries.keys()].map(part => part.toLowerCase()));
  for (const part of [chartPart, relationshipPart(chartPart), workbookPart]) {
    if (existing.has(part.toLowerCase())) throw new Error('PPTX chart part already exists: ' + part);
  }
  const { profile } = context.inspection;
  const created = createPptxChart({ profile, shapeId, name, bounds, relationshipId, workbookRelationshipId, ...seed });
  writeArchiveText(entries, chartPart, created.chartXml);
  entries.set(workbookPart, created.workbook);
  updateOoxmlContentTypes(entries, { overrides: { [chartPart]: CHART_CONTENT_TYPE, [workbookPart]: CHART_WORKBOOK_TYPE } });
  updateOoxmlRelationships(entries, chartPart, { upsert: [{
    id: workbookRelationshipId, type: profile.documentRelationships + '/package',
    target: relativeTarget(chartPart, workbookPart), targetMode: 'Internal',
  }] });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id: relationshipId, type: profile.documentRelationships + '/chart',
    target: relativeTarget(context.slide.partPath, chartPart), targetMode: 'Internal',
  }] });
  writePptxContentDrawing(tree, created.frame, insertion.placeholder);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
