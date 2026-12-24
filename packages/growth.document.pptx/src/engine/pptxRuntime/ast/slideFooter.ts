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
import type { PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { randomUUID } from 'node:crypto';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { firstOoxmlElement, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { insertBeforeNamedChildren, textElement, transformElement } from '../presentation/editorXmlSupport.js';
import { drawingNamespaces } from './drawingCreation.js';

const tokens = new Set(['r', 'br', 'fld']);
type AttributeValue = string | number | boolean | undefined;
const attrs = (values: Record<string, AttributeValue>) => Object.entries(values).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) }));
const shapeElement = (profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, name: string, values: Record<string, AttributeValue> = {}, children: OoxmlXmlElement[] = []) =>
  ooxmlElement(ooxmlName('p', name, profile.presentationml), attrs(values), children);
const textNode = (profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, name: string, values: Record<string, AttributeValue> = {}, children: OoxmlXmlElement[] = []) =>
  ooxmlElement(ooxmlName('a', name, profile.drawingml), attrs(values), children);

export function createPptxSlideFooterMarkup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, id: string, command: PresentationEdit) {
  const { field, value, bounds, placeholderIndex, dateAutomatic } = command;
  if (typeof field !== 'string') throw new TypeError('PPTX slide footer field is required');
  if (typeof value !== 'string') throw new TypeError('PPTX slide footer value must be a string');
  if (!bounds) throw new TypeError('PPTX slide footer bounds are required');
  const numbered = field === 'sldNum';
  const placeholder = { type: field, ...(placeholderIndex === undefined ? {} : { idx: placeholderIndex }) };
  const properties = textNode(profile, 'pPr', { algn: numbered ? 'r' : 'l' }, [textNode(profile, 'defRPr', { sz: 1200 })]);
  const body = shapeElement(profile, 'txBody', {}, [textNode(profile, 'bodyPr', { anchor: 'ctr' }), textNode(profile, 'lstStyle'),
    textNode(profile, 'p', {}, [properties])]);
  setPptxSlideFooterText(body, profile, field, value, dateAutomatic);
  const shape = shapeElement(profile, 'sp', {}, [shapeElement(profile, 'nvSpPr', {}, [
    shapeElement(profile, 'cNvPr', { id, name: numbered ? 'Slide Number' : field === 'dt' ? 'Date and Time' : 'Footer' }),
    shapeElement(profile, 'cNvSpPr'), shapeElement(profile, 'nvPr', {}, [shapeElement(profile, 'ph', placeholder)]),
  ]), shapeElement(profile, 'spPr', {}, [transformElement(bounds, profile)]), body]);
  shape.attributes.push(...drawingNamespaces(profile));
  return shape;
}

export function setPptxSlideFooterText(body: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, field: string, value: string, dateAutomatic: boolean | undefined) {
  const drawing = profile.drawingml;
  let paragraph = firstOoxmlElement(body, drawing, 'p');
  if (!paragraph) {
    paragraph = textNode(profile, 'p');
    body.children.push(paragraph);
  }
  setOoxmlAttribute(paragraph, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), drawing);
  body.children = body.children.filter(node => node === paragraph || node.kind !== 'element' || node.name.namespaceUri !== drawing || node.name.localName !== 'p');
  const oldField = firstOoxmlElement(paragraph, drawing, 'fld');
  const oldRun = firstOoxmlElement(paragraph, drawing, 'r') ?? oldField;
  const style = (oldRun && firstOoxmlElement(oldRun, drawing, 'rPr')) ?? textNode(profile, 'rPr', { sz: 1_200 });
  paragraph.children = paragraph.children.filter(node => node.kind !== 'element' || node.name.namespaceUri !== drawing || !tokens.has(node.name.localName));
  const text = textElement(value, profile);
  const type = field === 'sldNum' ? 'slidenum' : field === 'dt' && dateAutomatic ? 'datetime1' : undefined;
  const previousId = oldField?.attributes.find(attr => attr.name.qualifiedName === 'id')?.value;
  const run = type
    ? textNode(profile, 'fld', { id: previousId ?? '{' + randomUUID().toUpperCase() + '}', type },
      type === 'slidenum' ? [text] : [style, text])
    : textNode(profile, 'r', {}, [style, text]);
  insertBeforeNamedChildren(paragraph, run, ['endParaRPr', 'extLst']);
}
