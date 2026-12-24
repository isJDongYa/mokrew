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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';

export function createPptxTableGraphicFrame(profile: PresentationNamespaces, table: ReturnType<typeof import('../ast/tableCreation.js').createPptxTableShape>) {
  const { id, name, bounds, rows, columns, graphicUri, styleId } = table;
  const p = profile.presentationml;
  const a = profile.drawingml;

  return ooxmlElement(ooxmlName('p', 'graphicFrame', p), [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: p },
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: a },
  ], [
    ooxmlElement(ooxmlName('p', 'nvGraphicFramePr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [
        { name: ooxmlName('', 'id', ''), value: id },
        { name: ooxmlName('', 'name', ''), value: name },
      ]),
      ooxmlElement(ooxmlName('p', 'cNvGraphicFramePr', p)),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    ooxmlElement(ooxmlName('p', 'xfrm', p), [], [
      ooxmlElement(ooxmlName('a', 'off', a), [
        { name: ooxmlName('', 'x', ''), value: String(bounds.x) },
        { name: ooxmlName('', 'y', ''), value: String(bounds.y) },
      ]),
      ooxmlElement(ooxmlName('a', 'ext', a), [
        { name: ooxmlName('', 'cx', ''), value: String(bounds.width) },
        { name: ooxmlName('', 'cy', ''), value: String(bounds.height) },
      ]),
    ]),
    ooxmlElement(ooxmlName('a', 'graphic', a), [], [
      ooxmlElement(ooxmlName('a', 'graphicData', a), [
        { name: ooxmlName('', 'uri', ''), value: graphicUri },
      ], [
        ooxmlElement(ooxmlName('a', 'tbl', a), [], [
          ooxmlElement(ooxmlName('a', 'tblPr', a), [
            { name: ooxmlName('', 'firstRow', ''), value: '1' },
            { name: ooxmlName('', 'bandRow', ''), value: '1' },
          ], [ooxmlElement(ooxmlName('a', 'tableStyleId', a), [], [{ kind: 'text', value: styleId }])]),
          ooxmlElement(ooxmlName('a', 'tblGrid', a), [], columns.map(({ width }) => (
            ooxmlElement(ooxmlName('a', 'gridCol', a), [
              { name: ooxmlName('', 'w', ''), value: String(width) },
            ])
          ))),
          ...rows.map(({ height, cells }) => ooxmlElement(ooxmlName('a', 'tr', a), [
            { name: ooxmlName('', 'h', ''), value: String(height) },
          ], cells.map(({ text, fill }) => tableCell(text, profile, fill)))),
        ]),
      ]),
    ]),
  ]);
}
function tableCell(value: string, profile: PresentationNamespaces, fill?: {scheme:string}) {
  const a = profile.drawingml;
  return ooxmlElement(ooxmlName('a', 'tc', a), [], [
    ooxmlElement(ooxmlName('a', 'txBody', a), [], [
      ooxmlElement(ooxmlName('a', 'bodyPr', a)),
      ooxmlElement(ooxmlName('a', 'lstStyle', a)),
      ooxmlElement(ooxmlName('a', 'p', a), [], [
        ...(value === '' ? [] : [ooxmlElement(ooxmlName('a', 'r', a), [], [textElement(value, profile)])]),
        ooxmlElement(ooxmlName('a', 'endParaRPr', a)),
      ]),
    ]),
    ooxmlElement(ooxmlName('a', 'tcPr', a), [], fill?.scheme ? [
      ooxmlElement(ooxmlName('a', 'solidFill', a), [], [
        ooxmlElement(ooxmlName('a','schemeClr',a),[{name:ooxmlName('','val',''),value:fill.scheme}]),
      ]),
    ] : []),
  ]);
}

function textElement(value: string, profile: PresentationNamespaces) {
  return ooxmlElement(ooxmlName('a', 't', profile.drawingml), [], [{ kind: 'text', value }]);
}
