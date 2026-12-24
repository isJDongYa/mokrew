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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { childOoxmlElements, getOoxmlAttribute } from '../opc/ooxml/xmlAst.js';
import { OOXML_NAMESPACE } from '../opc/ooxml/namespaces.js';
import { resolveDrawingShapeGeometry } from './shape-geometry-core.js';
import type { GeometryDefinition, Guide } from './shape-geometry-core.js';
export * from './shape-geometry-core.js';

type Xml = { name: { localName: string; namespaceUri?: string } };
const namespaces = new Set<string>([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
const elements = (node?: Xml): Xml[] => node ? childOoxmlElements(node, undefined, undefined).filter(
  (element: Xml) => namespaces.has(element.name.namespaceUri ?? '')) : [];
const child = (node: Xml | undefined, name: string) => elements(node).find(item => item.name.localName === name);
const attr = (node: Xml | undefined, name: string): string | undefined => getOoxmlAttribute(node, undefined, name);
const value = (node: Xml | undefined, name: string) => attr(node,name) ?? '';
const point = (node: Xml | undefined) => ({ x: value(node,'x'), y: value(node,'y') });
function guides(list?: Xml): Guide[] {
  return elements(list).filter(node => node.name.localName === 'gd').map(node => ({
    name: value(node, 'name'), formula: value(node,'fmla'),
  })).filter(guide => guide.name && guide.formula);
}
function customGeometry(node: Xml): GeometryDefinition {
  const textRectangle = child(node, 'rect');
  return {
    adjustments: guides(child(node,'avLst')),
    guides: guides(child(node,'gdLst')),
    handles: elements(child(node,'ahLst')).flatMap(handle => {
      const name = handle.name.localName;
      if (name !== 'ahXY' && name !== 'ahPolar') return [];
      const fields = name === 'ahXY' ? ['gdRefX','gdRefY','minX','maxX','minY','maxY'] :
        ['gdRefR','gdRefAng','minR','maxR','minAng','maxAng'];
      return [{ kind: name === 'ahXY' ? 'xy' : 'polar', position: point(child(handle,'pos')),
        limits: Object.fromEntries(fields.flatMap(field => {
          const raw = attr(handle,field);
          return raw === undefined ? [] : [[field,raw]];
        })) }];
    }),
    connections: elements(child(node, 'cxnLst')).filter(site => site.name.localName === 'cxn').map(site => ({
      angle: value(site, 'ang'), position: point(child(site, 'pos')),
    })),
    ...(textRectangle ? { textRectangle: {
      l: value(textRectangle, 'l'), t: value(textRectangle, 't'),
      r: value(textRectangle, 'r'), b: value(textRectangle, 'b'),
    } } : {}),
    paths: elements(child(node,'pathLst')).filter(path => path.name.localName === 'path').map(path => ({
      ...omitUndefined({ width: attr(path,'w'), height: attr(path,'h'), fill: attr(path,'fill'), stroke: attr(path,'stroke') }),
      commands: elements(path).map(command => ({
        kind: command.name.localName,
        points: elements(command).filter(item => item.name.localName === 'pt').map(point),
        ...(command.name.localName === 'arcTo' ? { arc: {
          wR: value(command,'wR'), hR: value(command,'hR'), stAng: value(command,'stAng'), swAng: value(command,'swAng'),
        } } : {}),
      })),
    })),
  };
}

export function readDrawingShapeGeometry(properties: Xml | undefined, width: number, height: number, defaultPreset?: string) {
  const custom = child(properties,'custGeom');
  const preset = child(properties,'prstGeom');
  if (!custom && !preset && !defaultPreset) return;
  const name = custom ? undefined : attr(preset, 'prst') ?? defaultPreset;
  const overrides = guides(child(preset,'avLst'));
  return resolveDrawingShapeGeometry(omitUndefined({
    kind: custom ? 'custom' : 'preset', preset: name,
    source: custom ? customGeometry(custom) : undefined, adjustments: overrides,
  }), width, height);
}


export function readDrawingTextWarpProperties(properties: Xml | undefined) {
  const warp = child(properties, 'prstTxWarp');
  const preset = attr(warp, 'prst');
  if (preset) return Object.freeze({ preset, adjustments: Object.freeze(guides(child(warp, 'avLst'))) });
  return undefined;
}
