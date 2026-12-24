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
import { isList } from '@mokrew/contracts/field-values';
import type { PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { INKML_NAMESPACE } from '@mokrew/document/opc/ooxml/ink-ml';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { firstChild } from '../presentation/editorXmlSupport.js';
import { freezePptxTextMarkup } from './textBody.js';

export const PPTX_INK_MIME = 'application/inkml+xml';
const ns = (prefix: string, value: string) => ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value });
const attr = (localName: string, value: string | number) => ({ name: ooxmlName('', localName, ''), value: String(value) });
const xmlId = (value: string) => ({ name: ooxmlName('xml', 'id', OOXML_NAMESPACE.xml), value });

export function createPptxInkSyntax(input: import('../presentationTypes.js').PresentationEdit['points'], color: string | undefined, width: number | undefined, bounds: import('../presentationTypes.js').PresentationDrawing['bounds'], highlighter = false, transparency = 62) {
  if (!Number.isInteger(transparency) || transparency < 0 || transparency > 100) {
    throw new TypeError('PPTX ink transparency must be a percentage between 0 and 100');
  }
  if (!isList(input)) throw new TypeError('PPTX ink requires 2 to 8192 normalized pen points');
  const points: NonNullable<import('../presentationTypes.js').PresentationEdit['points']> = input;
  if (points.length < 2 || points.length > 8192 || points.some(point =>
    !point || !Number.isFinite(point.x) || !Number.isFinite(point.y) || point.x < 0 || point.x > 1 || point.y < 0 || point.y > 1
    || point.pressure !== undefined && (!Number.isFinite(point.pressure) || point.pressure < 0 || point.pressure > 1))) {
    throw new TypeError('PPTX ink requires 2 to 8192 normalized pen points');
  }
  if (typeof color !== 'string' || !/^#[0-9a-f]{6}$/iu.test(color) || typeof width !== 'number' || !Number.isFinite(width) || width < .1 || width > 100) {
    throw new TypeError('PPTX ink requires an RGB brush and a positive width in points');
  }
  const ink = (tag: string, attrs: OoxmlXmlAttribute[], children?: OoxmlXmlNode[]) => ooxmlElement(ooxmlName('', tag, INKML_NAMESPACE), attrs, children);
  const traceWidth = Math.max(1, bounds.width / 360);
  const traceHeight = Math.max(1, bounds.height / 360);
  const withPressure = !highlighter && points.some(point => point.pressure !== undefined);
  const trace = points.map(({ x, y, pressure }) => {
    const position = `${Math.round(x * traceWidth)} ${Math.round(y * traceHeight)}`;
    return withPressure ? position + ' ' + Math.round((pressure ?? 1) * 100) : position;
  }).join(',');
  const brushSize = (width * 2.54 / 72).toFixed(6);
  const channel = (name: string, maximum: number) => ink('channel', [
    attr('name', name), attr('type', 'integer'), attr('units', 'cm'), attr('max', Math.ceil(maximum)),
  ]);
  const resolution = (name: string) => ink('channelProperty', [
    attr('channel', name), attr('name', 'resolution'), attr('value', 1000), attr('units', '1/cm'),
  ]);
  const brushDimension = (name: string) => ink('brushProperty', [attr('name', name), attr('value', brushSize), attr('units', 'cm')]);
  return freezePptxTextMarkup(ink('ink', [{ name: ooxmlName('', 'xmlns', OOXML_NAMESPACE.xmlns), value: INKML_NAMESPACE }], [
    ink('definitions', [], [
      ink('context', [xmlId('penContext')], [ink('inkSource', [], [
        ink('traceFormat', [], [channel('X', traceWidth), channel('Y', traceHeight),
          ...(withPressure ? [ink('channel', [attr('name', 'F'), attr('type', 'integer'), attr('units', '%'), attr('min', 0), attr('max', 100)])] : []),
        ]),
        ink('channelProperties', [], [resolution('X'), resolution('Y')]),
      ])]),
      ink('brush', [xmlId('penBrush')], [
        ink('brushProperty', [attr('name', 'color'), attr('value', color.toUpperCase())]),
        brushDimension('width'), brushDimension('height'),
        ...(highlighter ? [
          ink('brushProperty', [attr('name', 'rasterOp'), attr('value', 'maskPen')]),
          ink('brushProperty', [attr('name', 'transparency'), attr('value', transparency), attr('units', '%')]),
          ink('brushProperty', [attr('name', 'ignorePressure'), attr('value', 'true')]),
        ] : []),
      ]),
    ]),
    ink('trace', [xmlId('penTrace'), attr('contextRef', '#penContext'), attr('brushRef', '#penBrush')], [{ kind: 'text', value: trace }]),
  ]));
}

export function createPptxInkDrawing(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, id: string, sourceId: string, fallback: OoxmlXmlElement) {
  const { presentationml: p, drawingml: a, relationshipAttributes: r } = profile;
  const mc = OOXML_NAMESPACE.markupCompatibility;
  const p14 = OOXML_NAMESPACE.powerpoint2010;
  const modern = (name: string, attrs?: OoxmlXmlAttribute[], children?: OoxmlXmlNode[]) => ooxmlElement(ooxmlName('p14', name, p14), attrs, children);
  const transform = firstChild(firstChild(fallback, 'spPr'), 'xfrm');
  if (!transform) throw new Error('PPTX ink fallback geometry is unavailable');
  const native = ooxmlElement(ooxmlName('p', 'contentPart', p), [
    { name: ooxmlName('p14', 'bwMode', p14), value: 'auto' }, { name: ooxmlName('r', 'id', r), value: sourceId },
  ], [modern('nvContentPartPr', [], [
    modern('cNvPr', [attr('id', id), attr('name', 'Ink'), attr('descr', 'Ink stroke')]),
    modern('cNvContentPartPr'), modern('nvPr'),
  ]), modern('xfrm', [], transform.children.map(cloneOoxmlNode))]);
  return ooxmlElement(ooxmlName('mc', 'AlternateContent', mc), Object.entries({ mc, p, a, r, p14 })
    .map(([prefix, uri]) => ns(prefix, uri)), [
    ooxmlElement(ooxmlName('mc', 'Choice', mc), [attr('Requires', 'p14')], [native]),
    ooxmlElement(ooxmlName('mc', 'Fallback', mc), [], [fallback]),
  ]);
}
