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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { cloneOoxmlNode } from '@mokrew/document/opc/ooxml/xmlAst';
import { elementChildren, firstChild, insertBeforeNamedChildren, removeNode } from '../presentation/editorXmlSupport.js';

const styleSlots = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln',
  'effectLst', 'effectDag', 'scene3d', 'sp3d']);

export function pptxDrawingFormatProperties(shape: OoxmlXmlElement | undefined) {
  return firstChild(shape, 'spPr') ?? firstChild(shape, 'grpSpPr');
}

export function capturePptxShapeFormat(source: OoxmlXmlElement | undefined, profile: Pick<PresentationNamespaces, 'presentationml' | 'drawingml' | 'relationshipAttributes'>, group: boolean, inheritNamespaces: (copy: OoxmlXmlElement, ancestors: OoxmlXmlElement[]) => void) {
  const sourceProperties = pptxDrawingFormatProperties(source);
  if (!source || !sourceProperties) throw new Error('PPTX format painting requires drawing objects with native shape properties');
  const properties = elementChildren(sourceProperties).filter(node => isStyle(node, profile)
    && (!group || !['ln', 'sp3d'].includes(node.name.localName))).map(cloneOoxmlNode);
  const reference = group ? undefined : firstChild(source, 'style');
  const style = reference && cloneOoxmlNode(reference);
  for (const item of properties) inheritNamespaces(item, [sourceProperties, source]);
  if (style) inheritNamespaces(style, [source]);
  return { properties, style };
}

export function applyPptxShapeFormat(target: OoxmlXmlElement, format: { properties: readonly OoxmlXmlElement[]; style?: OoxmlXmlElement }, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const properties = pptxDrawingFormatProperties(target);
  if (!properties) throw new Error('PPTX format painting requires drawing objects with native shape properties');
  properties.children = properties.children.filter(node => node.kind !== 'element' || !isStyle(node, profile));
  for (const node of format.properties) insertBeforeNamedChildren(properties, cloneOoxmlNode(node), ['extLst']);
  const previous = firstChild(target, 'style');
  if (previous) removeNode(target, previous);
  if (format.style) insertBeforeNamedChildren(target, cloneOoxmlNode(format.style), ['txBody', 'extLst']);
}

function isStyle({ name }: Pick<OoxmlXmlElement, 'name'>, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  return name.namespaceUri === profile.drawingml && styleSlots.has(name.localName);
}
