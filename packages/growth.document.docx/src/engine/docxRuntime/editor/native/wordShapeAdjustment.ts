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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlQualifiedName, OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { wordShapeTextNode } from '../../ast/shapeLabel.js';
import { drawingShapeHandleAxes, readDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { descendantElementsByLocalName, findParent, removeNode } from './wordDocumentEditor.part09.js';

type ShapeContext = { root: OoxmlXmlElement };
type ConnectorEndpoint = { end: 'start' | 'end' } & (
  | { targetId: string; index: number }
  | { targetId: null; index?: never }
);
type PathPointEdit = {
  path: number;
  step: number;
  point: number;
  x?: number;
  y?: number;
  connection?: ConnectorEndpoint;
};
type ShapeAdjustment = { handle: number; values: Record<string, number> };

const drawingNamespaces = new Set<string>([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
const attr = (node: OoxmlXmlElement | undefined, name: string) => getOoxmlAttribute(node, undefined, name);
const editableSteps = new Set(['moveTo', 'lnTo', 'quadBezTo', 'cubicBezTo']);

export function setWordShapeFill(shape: OoxmlXmlElement | undefined, color: string){
  const properties=shape&&childOoxmlElements(shape,undefined,'spPr')[0];
  const geometry=properties&&childOoxmlElements(properties).find(el=>drawingNamespaces.has(el.name.namespaceUri)
    && ['prstGeom','custGeom'].includes(el.name.localName));
  if(!geometry||typeof color!=='string'||!/^#[0-9a-f]{6}$/iu.test(color))
    throw new TypeError('请选择具有原生几何的单个图形和有效的填充颜色');
  const {namespaceUri:ns,prefix}=geometry.name;
  const solid=ooxmlElement(ooxmlName(prefix,'solidFill',ns),[],[
    ooxmlElement(ooxmlName(prefix,'srgbClr',ns),[{name:ooxmlName('','val',''),value:color.slice(1).toUpperCase()}]),
  ]);
  properties.children=properties.children.filter(c=>c.kind!=='element'||c.name.namespaceUri!==ns||
    !['solidFill','noFill','gradFill','pattFill','grpFill','blipFill'].includes(c.name.localName));
  properties.children.splice(properties.children.indexOf(geometry)+1,0,solid);
}

export function setWordShapeOutline(shape: OoxmlXmlElement | undefined, line: { width?: number; color?: string }) {
  const properties=shape && childOoxmlElements(shape,undefined,'spPr')[0];
  const geom=properties && childOoxmlElements(properties).find(item=>drawingNamespaces.has(item.name.namespaceUri));
  if (!geom || !line || (line.width===undefined && line.color===undefined))
    throw new Error('请选择具有原生轮廓的单个图形');
  const ns=geom.name.namespaceUri;
  const node=(name: string, attrs: OoxmlXmlAttribute[] = [], children: OoxmlXmlNode[] = [])=>ooxmlElement(ooxmlName(geom.name.prefix,name,ns),attrs,children);
  let edge=childOoxmlElements(properties,ns,'ln')[0];
  if(!edge){
    edge=node('ln');
    const index=properties.children.findIndex(child=>child.kind==='element' && ['effectLst','effectDag','scene3d','sp3d','extLst'].includes(child.name.localName));
    properties.children.splice(index<0?properties.children.length:index,0,edge);
  }
  if(line.width!==undefined){
    if(!Number.isFinite(line.width)||line.width<=0||line.width>1584)throw new RangeError('Invalid shape outline width');
    setOoxmlAttribute(edge,ooxmlName('','w',''),String(Math.round(line.width*12700)));
  }
  if(line.color!==undefined){
    if(typeof line.color!=='string'||!/^#[0-9a-f]{6}$/iu.test(line.color))throw new TypeError('Invalid shape outline color');
    edge.children=edge.children.filter(c=>c.kind!=='element'||c.name.namespaceUri!==ns||
      !['solidFill','noFill','gradFill','pattFill'].includes(c.name.localName));
    edge.children.unshift(node('solidFill',[],[node('srgbClr',[{name:ooxmlName('','val',''),value:line.color.slice(1).toUpperCase()}])]));
  }
}

export function setWordShapePathPoint(context: ShapeContext, drawing: OoxmlXmlElement, edit: PathPointEdit) {
  const { path, step, point, x, y } = edit ?? {};
  if (![path, step, point].every(index => Number.isSafeInteger(index) && index >= 0)
    || x === undefined && y === undefined
    || [x, y].some(value => value !== undefined && (!Number.isSafeInteger(value) || Math.abs(value) > 27273042316900))) {
    throw new TypeError('Invalid DOCX path point');
  }
  const shape = descendantElementsByLocalName(drawing, 'wsp')[0];
  if (!shape || (descendantElementsByLocalName(shape, 'txbxContent').length && !wordShapeTextNode(shape))
    || descendantElementsByLocalName(shape, 'spLocks').some(lock => ['1', 'true'].includes(attr(lock, 'noEditPoints') ?? ''))) {
    throw new Error('The DOCX shape does not allow editing path points');
  }
  const properties = childOoxmlElements(shape, undefined, 'spPr')[0];
  const geometry = properties && childOoxmlElements(properties).find(node => drawingNamespaces.has(node.name.namespaceUri)
    && node.name.localName === 'custGeom');
  const namespace = geometry?.name.namespaceUri;
  const paths = geometry && childOoxmlElements(geometry, namespace, 'pathLst')[0];
  const source = paths && childOoxmlElements(paths, namespace, 'path')[path];
  const command = source && childOoxmlElements(source, namespace)[step];
  const vertex = command && editableSteps.has(command.name.localName) && childOoxmlElements(command, namespace, 'pt')[point];
  if (!vertex) throw new Error('The DOCX custom path point was not found');
  if (edit.connection !== undefined) {
    const steps = childOoxmlElements(source, namespace);
    const end = edit.connection?.end;
    const valid = end === 'start' ? step === 0 && command.name.localName === 'moveTo' && point === 0
      : end === 'end' && step === steps.findLastIndex(node => editableSteps.has(node.name.localName))
        && point === childOoxmlElements(command, namespace, 'pt').length - 1;
    if (path !== 0 || !valid) throw new TypeError('The DOCX attachment must be at a connector endpoint');
    patchWordConnectorAttachment(context, drawing, shape, geometry.name, edit.connection);
  }
  for (const [key, value] of [['x', x], ['y', y]] as const) {
    if (value !== undefined) setOoxmlAttribute(vertex, ooxmlName('', key, ''), String(value));
  }
}

function patchWordConnectorAttachment(context: ShapeContext, drawing: OoxmlXmlElement, shape: OoxmlXmlElement,
    geometryName: OoxmlQualifiedName, { end, targetId, index }: ConnectorEndpoint) {
  const props = childOoxmlElements(shape, OOXML_NAMESPACE.wordprocessingShape, 'cNvCnPr')[0];
  if (!props) throw new Error('The DOCX shape does not contain connector properties');
  const namespace = geometryName.namespaceUri;
  const name = end === 'start' ? 'stCxn' : 'endCxn';
  const prior = childOoxmlElements(props, namespace, name)[0];
  if (targetId === null) {
    if (prior) removeNode(props, prior);
    return;
  }
  const matches = descendantElementsByLocalName(context.root, 'docPr').filter(node => attr(node, 'id') === targetId);
  const target = matches.length === 1 && findParent(context.root, itemAt(matches, 0));
  const other = target && target !== drawing && descendantElementsByLocalName(target, 'wsp')[0];
  const otherProps = other && childOoxmlElements(other, OOXML_NAMESPACE.wordprocessingShape, 'spPr')[0];
  const extent = target && childOoxmlElements(target, target.name.namespaceUri, 'extent')[0];
  const width = Number(attr(extent as OoxmlXmlElement, 'cx')), height = Number(attr(extent as OoxmlXmlElement, 'cy'));
  const model = (otherProps && width > 0 && height > 0 && readDrawingShapeGeometry(otherProps, width, height)) as { connections?: readonly unknown[] } | undefined;
  if (typeof targetId !== 'string' || !/^\d+$/u.test(targetId) || !Number.isSafeInteger(index) || index < 0 || !model?.connections?.[index]) {
    throw new Error('The DOCX connector attachment site is unavailable');
  }
  const endpoint = prior ?? ooxmlElement(ooxmlName(geometryName.prefix, name, namespace));
  setOoxmlAttribute(endpoint, ooxmlName('', 'id', ''), targetId);
  setOoxmlAttribute(endpoint, ooxmlName('', 'idx', ''), String(index));
  if (!prior) {
    const following = props.children.findIndex(node => node.kind === 'element'
      && (node.name.localName === 'extLst' || end === 'start' && node.name.localName === 'endCxn'));
    props.children.splice(following === -1 ? props.children.length : following, 0, endpoint);
  }
}

export function setWordShapeAdjustment(drawing: OoxmlXmlElement, adjustment: ShapeAdjustment) {
  const { handle, values } = adjustment ?? {};
  if (!Number.isSafeInteger(handle) || handle < 0 || !values || typeof values !== 'object' || isList(values)) {
    throw new TypeError('Invalid DOCX shape adjustment');
  }
  const shape = descendantElementsByLocalName(drawing, 'wsp')[0];
  if (!shape || (descendantElementsByLocalName(shape, 'txbxContent').length && !wordShapeTextNode(shape))
    || descendantElementsByLocalName(shape, 'spLocks').some(node => ['1', 'true'].includes(attr(node, 'noAdjustHandles') ?? ''))) {
    throw new Error('The DOCX shape does not allow editing adjustment handles');
  }
  const properties = childOoxmlElements(shape, undefined, 'spPr')[0];
  const extent = childOoxmlElements(drawing, drawing.name.namespaceUri, 'extent')[0];
  const width = Number(attr(extent, 'cx')), height = Number(attr(extent, 'cy'));
  const model = properties && width > 0 && height > 0 ? readDrawingShapeGeometry(properties, width, height) : undefined;
  const choices = Object.entries(values);
  const axes = model && drawingShapeHandleAxes(model, width, height, handle);
  if (!properties || !model || !axes?.length || choices.some(([name, value]) => !Number.isSafeInteger(value) || !axes.some(axis => axis.name === name))) {
    throw new TypeError('The DOCX shape adjustment is unavailable');
  }
  const guides = choices.map(([name, value]) => ({ name, formula: 'val ' + value }));
  const constrained = drawingShapeHandleAxes({ ...model, adjustments: [...model.adjustments, ...guides] }, width, height, handle);
  for (const [name, value] of choices) {
    const axis = constrained.find(item => item.name === name);
    if (!axis || value < axis.min || value > axis.max) throw new RangeError('DOCX shape adjustment is outside its author-defined bounds');
  }
  const changes = guides.filter(guide => axes.find(axis => axis.name === guide.name)?.current !== values[guide.name]);
  if (!changes.length) return;
  const geometry = childOoxmlElements(properties).find(node => ['custGeom','prstGeom'].includes(node.name.localName)
    && drawingNamespaces.has(node.name.namespaceUri));
  if (!geometry) throw new Error('The DOCX shape geometry was not found');
  const name = (local: string) => ooxmlName(geometry.name.prefix, local, geometry.name.namespaceUri);
  let adjustments = childOoxmlElements(geometry, geometry.name.namespaceUri, 'avLst')[0];
  if (!adjustments) {
    adjustments = ooxmlElement(name('avLst'), [], []);
    geometry.children.unshift(adjustments);
  }
  for (const guide of changes) {
    let node = childOoxmlElements(adjustments, geometry.name.namespaceUri, 'gd').find(item => attr(item, 'name') === guide.name);
    if (!node) {
      node = ooxmlElement(name('gd'), [{ name: ooxmlName('', 'name', ''), value: guide.name }], []);
      adjustments.children.push(node);
    }
    setOoxmlAttribute(node, ooxmlName('', 'fmla', ''), guide.formula);
  }
}
