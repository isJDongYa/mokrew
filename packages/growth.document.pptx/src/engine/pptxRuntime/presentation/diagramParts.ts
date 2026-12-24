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
import type { OoxmlXmlElement, OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxRelationshipsFor } from './package.js';
import { attribute, elementChildrenInNamespace, firstChild, firstChildInNamespace, root } from './editorXmlSupport.js';

export type DiagramContext = Pick<import('./drawingModel.js').DrawingContext, 'entries' | 'packageModel' | 'relationshipMap' | 'diagrams'>;
export const drawingNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
export const isDiagram = (node: OoxmlXmlElement | undefined) => /\/drawingml\/(?:2006\/)?diagram$/u.test(node?.name?.namespaceUri ?? '');
export const relationshipAttribute = (node: OoxmlXmlElement | undefined, name: string | undefined) => node?.attributes.find(attribute => attribute.name.localName === name
  && /\/relationships$/u.test(attribute.name.namespaceUri))?.value;
export const partDefinition = {
  data: ['dm', 'diagramData', 'dataModel'],
  layout: ['lo', 'diagramLayout', 'layoutDef'],
  quickStyle: ['qs', 'diagramQuickStyle', 'styleDef'],
  colors: ['cs', 'diagramColors', 'colorsDef'],
} as const;

function readPart(context: DiagramContext, records: ReadonlyMap<string, OoxmlPackageRelationship>, id: string | undefined, kind: string | undefined, rootName: string | undefined) {
  const relation = id && records.get(id);
  if (!relation || !relation.type.endsWith('/' + kind) || relation.targetMode !== 'Internal'
    || !context.entries.has(relation.resolvedTarget)) return undefined;
  const partPath = relation.resolvedTarget;
  if (kind === 'diagramDrawing' && (relation.type !== 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing'
    || ooxmlContentTypeForPart(context.packageModel.contentTypes, partPath) !== 'application/vnd.ms-office.drawingml.diagramDrawing+xml')) return undefined;
  // Only the presentation parser supplies this per-open cache. The compiler
  // obtains a private document for every write. The relationship and role
  // belong to the individual reference, even when its source markup is shared.
  let syntax = context.diagrams?.get(partPath);
  if (!syntax) {
    const document = parseOoxmlXml(readArchiveText(context.entries, partPath), partPath);
    syntax = { document, element: root(processMarkupCompatibility(document, SUPPORTED_PPTX_NAMESPACES)) };
    context.diagrams?.set(partPath, syntax);
  }
  const { document, element } = syntax;
  if (element?.name.localName !== rootName || (kind === 'diagramDrawing' ? element.name.namespaceUri !== drawingNamespace : !isDiagram(element))) return undefined;
  return { partPath, relation, document, element };
}

export function diagramDrawingExtension(data: OoxmlXmlElement) {
  if (!isDiagram(data)) return undefined;
  const namespace = data.name.namespaceUri;
  const list = firstChildInNamespace(data, 'extLst', namespace);
  const extensions = elementChildrenInNamespace(list, 'ext', namespace.replace(/diagram$/u, 'main'))
    .filter(node => attribute(node, 'uri') === drawingNamespace)
    .flatMap(node => elementChildrenInNamespace(node, 'dataModelExt', drawingNamespace));
  return extensions.length === 1 ? extensions[0] : undefined;
}

type DiagramPart = NonNullable<ReturnType<typeof readPart>> & { ownerSlot?: 'data' | 'slide' };
export type DiagramParts = Record<string, DiagramPart | undefined> & { data: DiagramPart };
export function diagramSource(graphic: OoxmlXmlElement | undefined, context: DiagramContext): DiagramParts | undefined {
  const related = firstChild(graphic, 'relIds');
  if (!isDiagram(related)) return undefined;
  const parts = Object.fromEntries(Object.entries(partDefinition).map(([slot, [name, kind, rootName]]) => [
    slot, readPart(context, context.relationshipMap, relationshipAttribute(related, name), kind, rootName),
  ]));
  const data = parts.data;
  if (!data) return undefined;
  const extension = diagramDrawingExtension(data.element);
  const id = attribute(extension, 'relId');
  const internal = new Map(pptxRelationshipsFor(context.packageModel, data.partPath).map(relation => [relation.id, relation]));
  const slideDrawing = readPart(context, context.relationshipMap, id, 'diagramDrawing', 'drawing');
  const internalDrawing = slideDrawing ? undefined : readPart(context, internal, id, 'diagramDrawing', 'drawing');
  const drawing = slideDrawing ?? internalDrawing;
  return { ...parts, data, ...(drawing ? { drawing: { ...drawing, ownerSlot: internalDrawing ? 'data' : 'slide' } } : {}) };
}
