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
import type { PresentationNamespaces } from '../presentationTypes.js';
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { compilePptxChartPlot } from '../compiler/chartPlot.js';

const XMLNS = 'http://www.w3.org/2000/xmlns/';

export function createPptxChart({ profile, shapeId, name, bounds, relationshipId, workbookRelationshipId, ...content }:
  Pick<import('../ast/chartInsertion.js').PptxChartInsertion, 'shapeId' | 'name' | 'bounds' | 'relationshipId' | 'workbookRelationshipId'> &
  import('../ast/chartSpecification.js').PptxNewChart & { profile: PresentationNamespaces }) {
  return Object.freeze({
    ...compilePptxChartPlot(profile, content, workbookRelationshipId),
    frame: graphicFrame(profile, shapeId, name, bounds, relationshipId),
  });
}

function unqualified(name: string, value: unknown) {
  return { name: ooxmlName('', name, ''), value: String(value) };
}

function graphicFrame(profile: PresentationNamespaces, shapeId: string, name: string, bounds: import('../ast/chartInsertion.js').PptxChartInsertion['bounds'], relationshipId: string) {
  const p = profile.presentationml;
  const a = profile.drawingml;
  const c = profile.chart;
  return ooxmlElement(ooxmlName('p', 'graphicFrame', p), [
    { name: ooxmlName('xmlns', 'p', XMLNS), value: p },
    { name: ooxmlName('xmlns', 'a', XMLNS), value: a },
    { name: ooxmlName('xmlns', 'r', XMLNS), value: profile.relationshipAttributes },
  ], [
    ooxmlElement(ooxmlName('p', 'nvGraphicFramePr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [unqualified('id', shapeId), unqualified('name', name)]),
      ooxmlElement(ooxmlName('p', 'cNvGraphicFramePr', p)),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    ooxmlElement(ooxmlName('p', 'xfrm', p), [], [
      ooxmlElement(ooxmlName('a', 'off', a), [unqualified('x', bounds.x), unqualified('y', bounds.y)]),
      ooxmlElement(ooxmlName('a', 'ext', a), [unqualified('cx', bounds.width), unqualified('cy', bounds.height)]),
    ]),
    ooxmlElement(ooxmlName('a', 'graphic', a), [], [
      ooxmlElement(ooxmlName('a', 'graphicData', a), [unqualified('uri', c)], [
        ooxmlElement(ooxmlName('c', 'chart', c), [
          { name: ooxmlName('xmlns', 'c', XMLNS), value: c },
          { name: ooxmlName('r', 'id', profile.relationshipAttributes), value: relationshipId },
        ]),
      ]),
    ]),
  ]);
}
