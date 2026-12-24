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
import type { PresentationDrawing, PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry-core';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { INSERTABLE_CONNECTOR_PRESETS, INSERTABLE_PRESET_SHAPES } from '../presentation/editorConstants.js';
import {
  createTextBody, firstChild, nonemptyString, requiredBoolean, setLine, setSolidFill, transformElement,
  validateBounds, validateParagraphs,
} from '../presentation/editorXmlSupport.js';
import { setPptxTextWarp } from '../presentation/textWarp.js';

export function pptxDrawingMarkupProfile(conformance: string) {
  return conformance === 'strict' ? {
    drawingml: OOXML_NAMESPACE.strictDrawingml, presentationml: OOXML_NAMESPACE.strictPresentationml,
    relationshipAttributes: OOXML_NAMESPACE.strictRelationshipAttributes,
  } : {
    drawingml: OOXML_NAMESPACE.drawingml, presentationml: OOXML_NAMESPACE.presentationml,
    relationshipAttributes: OOXML_NAMESPACE.relationshipAttributes,
  };
}

export function drawingNamespaces(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml'>) {
  return [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: profile.presentationml },
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml },
  ];
}

export function createPptxTextShapeMarkup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, shapeId: string, command: PresentationEdit) {
  const body = createTextBody(validateParagraphs(command.paragraphs ?? [{ runs: [{ text: command.text ?? '' }] }]), profile);
  if (command.vertical !== undefined) {
    if(command.vertical!=='east-asian-vertical')throw new TypeError('Invalid vertical text box orientation');
    const properties = firstChild(body, 'bodyPr');
    if (properties) setOoxmlAttribute(properties, plain('vert'), 'eaVert');
  }
  if (command.textWarp !== undefined) {
    const layout = firstChild(body, 'bodyPr');
    if (!layout) throw new Error('PPTX WordArt requires text layout properties');
    for (const [name, value] of [['fromWordArt', '1'], ['wrap', 'none'], ['lIns', '0'], ['rIns', '0'], ['tIns', '0'], ['bIns', '0']] as const) {
      setOoxmlAttribute(layout, plain(name), value);
    }
    setPptxTextWarp(layout, command.textWarp, profile);
  }
  const properties = drawingProperties(profile, validateBounds(command.bounds), 'rect');
  setSolidFill(properties, { kind: 'none' }, profile);
  return shapeMarkup(profile, shapeId, command.name ?? `TextBox ${shapeId}`, properties, body, true);
}

export function createPptxSlidePlaceholderMarkup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, shapeId: string, { name, placeholder }: import('../presentationTypes.js').PresentationEdit) {
  if (!placeholder || !('type' in placeholder)) throw new Error('Missing PPTX placeholder');
  const p = profile.presentationml;
  const shape = shapeMarkup(profile, shapeId, name ?? '', ooxmlElement(ooxmlName('p', 'spPr', p)),
    createTextBody([{ runs: [] }], profile), false);
  if (placeholder.orientation === 'vert' && ['obj', 'body'].includes(placeholder.type)) {
    const properties = firstChild(firstChild(shape, 'txBody'), 'bodyPr');
    if (properties) setOoxmlAttribute(properties, plain('vert'), 'eaVert');
  }
  const values = { type: placeholder.type === 'obj' ? undefined : placeholder.type, idx: placeholder.index,
    sz: placeholder.size, orient: placeholder.orientation };
  const ph = ooxmlElement(ooxmlName('p', 'ph', p), Object.entries(values).flatMap(([key, value]) =>
    value === undefined ? [] : [{ name: plain(key), value: String(value) }]));
  firstChild(firstChild(shape, 'nvSpPr'), 'nvPr')?.children.push(ph);
  return shape;
}

export function createPptxPresetShapeMarkup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, shapeId: string, command: PresentationEdit) {
  const bounds = validateBounds(command.bounds);
  if (command.path !== undefined) return createPptxFreeformMarkup(profile, shapeId, bounds, command);
  const preset = nonemptyString(command.preset, 'preset');
  if (!INSERTABLE_PRESET_SHAPES.has(preset)) throw new TypeError(`PPTX insertable preset shape is unsupported: ${preset}`);
  const properties = drawingProperties(profile, bounds, preset);
  // Open paths and the unfilled details of compound shapes need a visible outline.
  const geometry = resolveDrawingShapeGeometry({ kind: 'preset', preset, adjustments: [] }, bounds.width, bounds.height);
  if (!geometry || !('paths' in geometry)) throw new TypeError('Missing PPTX preset geometry: ' + preset);
  const { paths } = geometry;
  const open = paths.every((path) => path.fill === 'none' || !path.d.includes('Z'));
  setSolidFill(properties, command.fill ?? (open ? { kind: 'none' } : { color: '#4472C4' }), profile);
  if (command.line !== undefined) setLine(properties, command.line, profile);
  else if (open || paths.some((path) => path.stroke && path.fill === 'none')) {
    setLine(properties, { color: '#203864', width: 1.5 }, profile);
  }
  const body = createTextBody([{ runs: [{ text: command.text ?? '' }] }], profile);
  return shapeMarkup(profile, shapeId, command.name ?? `${preset} ${shapeId}`, properties, body, false);
}

function createPptxFreeformMarkup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, shapeId: string, bounds: PresentationDrawing['bounds'], command: PresentationEdit) {
  const { commands, closed } = command.path ?? {};
  if (!isList(commands) || commands.length < (closed ? 3 : 2) || commands.length > 2048 || typeof closed !== 'boolean')
    throw new TypeError('Specify a valid freeform path');
  const a = (name: string, pairs: [string, string | number][] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml),
    pairs.map(([key, value]) => ({ name: plain(key), value: String(value) })), children);
  const sizes = { moveTo: 1, lnTo: 1, quadBezTo: 2, cubicBezTo: 3 };
  const endpoints = new Set<string>();
  const path = commands.map((part, index) => {
    const kind = part?.kind;
    if ((index === 0) !== (kind === 'moveTo') || !Object.hasOwn(sizes, kind) || !isList(part.points)
      || part.points.length !== sizes[kind]) throw new TypeError('Invalid freeform path segment');
    const points = part.points.map(point => {
      if (!point || !Number.isSafeInteger(point.x) || !Number.isSafeInteger(point.y)
        || point.x < 0 || point.y < 0 || point.x > bounds.width || point.y > bounds.height)
        throw new RangeError('Freeform path coordinate is outside its drawing bounds');
      return a('pt', [['x', point.x], ['y', point.y]]);
    });
    const end = part.points.at(-1);
    if (!end) throw new TypeError('PPTX drawing path has no endpoint');
    endpoints.add(end.x + ':' + end.y);
    return a(kind, [], points);
  });
  if (endpoints.size < (closed ? 3 : 2)) throw new TypeError('The freeform path has too few distinct points');
  if (closed) path.push(a('close'));
  const properties = drawingProperties(profile, bounds as Parameters<typeof drawingProperties>[1], 'rect');
  properties.children.splice(1, 1, a('custGeom', [], [
    a('avLst'), a('gdLst'), a('ahLst'), a('cxnLst'),
    a('rect', [['l', 'l'], ['t', 't'], ['r', 'r'], ['b', 'b']]),
    a('pathLst', [], [a('path', [['w', bounds.width], ['h', bounds.height]], path)]),
  ]));
  const fill = closed ? command.fill ?? { kind: 'solid', color: '#4472C4' } : { kind: 'none' };
  setSolidFill(properties, fill, profile);
  setLine(properties, command.line ?? { color: '#203864', width: 1.5 }, profile);
  return shapeMarkup(profile, shapeId, command.name ?? `Freeform ${shapeId}`, properties,
    createTextBody([{ runs: [{ text: command.text ?? '' }] }], profile), false);
}

export function createPptxConnectorMarkup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, shapeId: string, command: PresentationEdit, start?: {shapeId: string; index: number} | null, end?: {shapeId: string; index: number} | null) {
  const preset = nonemptyString(command.preset, 'preset');
  const bounds = validateBounds(command.bounds, preset === 'straightConnector1');
  if (!INSERTABLE_CONNECTOR_PRESETS.has(preset)) throw new TypeError(`PPTX connector preset is unsupported: ${preset}`);
  const p = profile.presentationml;
  const properties = drawingProperties(profile, bounds, preset);
  const transform = firstChild(properties, 'xfrm');
  for (const [field, name] of [['flipHorizontal', 'flipH'], ['flipVertical', 'flipV']] as const) {
    if (transform && command[field] !== undefined && requiredBoolean(command[field], field)) {
      setOoxmlAttribute(transform, plain(name), '1');
    }
  }
  setLine(properties, command.line ?? { color: '#203864', width: 1.5 }, profile);
  return ooxmlElement(ooxmlName('p', 'cxnSp', p), drawingNamespaces(profile), [
    ooxmlElement(ooxmlName('p', 'nvCxnSpPr', p), [], [
      identity(p, shapeId, command.name ?? `Connector ${shapeId}`),
      ooxmlElement(ooxmlName('p', 'cNvCxnSpPr', p), [], [
        ...(start ? [connectorConnectionElement('stCxn', start, profile)] : []),
        ...(end ? [connectorConnectionElement('endCxn', end, profile)] : []),
      ]),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    properties,
  ]);
}

export function connectorConnectionElement(localName: string, connection: {shapeId: string; index: number}, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  return ooxmlElement(ooxmlName('a', localName, profile.drawingml), [
    { name: plain('id'), value: connection.shapeId },
    { name: plain('idx'), value: String(connection.index) },
  ]);
}

function drawingProperties(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, bounds: { x: number; y: number; width: number; height: number }, preset: string) {
  const a = profile.drawingml;
  return ooxmlElement(ooxmlName('p', 'spPr', profile.presentationml), [], [
    transformElement(bounds, profile),
    ooxmlElement(ooxmlName('a', 'prstGeom', a), [{ name: plain('prst'), value: preset }], [ooxmlElement(ooxmlName('a', 'avLst', a))]),
  ]);
}

function shapeMarkup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, shapeId: string, name: string, properties: OoxmlXmlElement, body: OoxmlXmlElement, textBox: boolean) {
  const p = profile.presentationml;
  return ooxmlElement(ooxmlName('p', 'sp', p), drawingNamespaces(profile), [
    ooxmlElement(ooxmlName('p', 'nvSpPr', p), [], [
      identity(p, shapeId, name),
      ooxmlElement(ooxmlName('p', 'cNvSpPr', p), textBox ? [{ name: plain('txBox'), value: '1' }] : []),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    properties,
    body,
  ]);
}

function identity(namespace: string, id: string, name: string) {
  return ooxmlElement(ooxmlName('p', 'cNvPr', namespace), [
    { name: plain('id'), value: id }, { name: plain('name'), value: name },
  ]);
}

const plain = (name: string) => ooxmlName('', name, '');
