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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import type { WorkbookEmbeddedImage, WorkbookEmbeddedObject, WorkbookPackageRelationship } from '@mokrew/contracts/spreadsheet-package';
import { xlsxVmlVisibility } from './legacyDrawingValidation.js';
import { contentDrawingNamespace } from './drawingContent.js';
import { xlsxImageIssue } from './mediaResources.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, decodeOoxmlXmlSource, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { EXCEL_VML_NAMESPACE, getXlsxVmlShapeId, OFFICE_VML_NAMESPACE, VML_NAMESPACE } from './comments.js';
import { formatXlsxCellReference } from './cellReference.js';

type Entries = ReadonlyMap<string, Uint8Array>;
type Relationship = WorkbookPackageRelationship;
type Profile = { spreadsheetml: string; relationshipAttributes: string; documentRelationships: string; drawingml: string };
type Layout = { workbook: string; sheets: readonly { name: string; partPath: string }[] };
import type { OoxmlXmlNode as XmlNode, OoxmlXmlElement as XmlElement } from '@mokrew/document/opc/ooxml/index';
const activeXNamespace = 'http://schemas.microsoft.com/office/2006/activeX';
const activeXRelationship = 'http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary';
const diagramNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const strictDiagramNamespace = 'http://purl.oclc.org/ooxml/drawingml/diagram';
const drawingNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const strictDrawingNamespace = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';
const inkNamespace = 'http://www.w3.org/2003/InkML';
const savedDiagramRelationship = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';
const activeContentTags = new Set(['control', 'oleObject', 'legacyDrawing', 'legacyDrawingHF', 'drawing']);

const xmlElement = (value: XmlNode): value is XmlElement => value.kind === 'element';
const attribute = (element: XmlElement, localName: string, namespaceUri?: string): string | undefined =>
  getOoxmlAttribute(element, namespaceUri, localName);
const contentOf = (element: XmlElement): string => element.children.map(child => xmlElement(child) ? contentOf(child) : child.value ?? '').join('');
function child(parent: XmlElement, name: string, namespace?: string): XmlElement | undefined {
  return childOoxmlElements(parent, namespace, name)[0];
}
function* descendants(parent: XmlElement): Generator<XmlElement, void, void> {
  yield parent;
  for (const node of parent.children) if (xmlElement(node)) yield* descendants(node);
}
function named(element: XmlElement, ns: string, local: string) {
  return element.name.namespaceUri === ns && element.name.localName === local;
}

function rasterMime(bytes: Uint8Array): WorkbookEmbeddedImage['mediaType'] | undefined {
  if (bytes.length < 12 || bytes.length > 8 * 1024 * 1024) return;
  const header = Buffer.from(bytes.buffer, bytes.byteOffset, 12);
  if (header.subarray(0, 8).equals(Buffer.from('89504e470d0a1a0a', 'hex'))) return 'image/png';
  if (header[0] === 0xFF && header[1] === 0xD8 && header[2] === 0xFF) return 'image/jpeg';
  if (/^GIF8[79]a/u.test(header.toString('ascii'))) return 'image/gif';
  if (header.toString('ascii', 0, 4) === 'RIFF' && header.toString('ascii', 8, 12) === 'WEBP') return 'image/webp';
  return undefined;
}

export function workbookObjectImage(entries: Entries, objects: readonly WorkbookEmbeddedObject[], path: unknown): WorkbookEmbeddedImage {
  if (typeof path !== 'string' || !objects.some(row => row.fallback === path)) throw new Error('未找到工作簿对象的后备图');
  const bytes = entries.get(path);
  const mime = bytes && rasterMime(bytes);
  if (!bytes || !mime) throw new Error('无法预览工作簿对象的后备图');
  return { section: 'object-image', mediaType: mime, base64: Buffer.from(bytes).toString('base64') };
}

export function inspectWorkbookEmbeddedObjects(entries: Entries, relationships: readonly Relationship[],
  layout: Layout, profile: Profile, contentTypes:ReadonlyMap<string,string|undefined>, signal?: AbortSignal): WorkbookEmbeddedObject[] {
  const rows: WorkbookEmbeddedObject[] = [];
  const byPart = new Map<string, Relationship[]>();
  const roots = new Map<string, XmlElement | undefined>();
  for (const relationship of relationships) {
    const part = byPart.get(relationship.source);
    if (part) part.push(relationship);
    else byPart.set(relationship.source, [relationship]);
  }
  const outgoing = (part: string) => byPart.get(part) ?? [];
  const byId = (part: string, id?: string) => id ? outgoing(part).find(relation => relation.id === id) : undefined;
  const root = (path: string) => {
    if (roots.has(path)) return roots.get(path);
    signal?.throwIfAborted();
    const bytes = entries.get(path);
    const parsed = bytes ? parseOoxmlXml(decodeOoxmlXmlSource(bytes), path).children.find(node => node.kind==='element') : undefined;
    roots.set(path, parsed);
    return parsed;
  };
  const internal = (relation?: Relationship) => relation?.mode === 'Internal' && entries.has(relation.resolved) ? relation.resolved : undefined;
  const type = (relation: Relationship | undefined, role: string) => relation?.type === profile.documentRelationships + '/' + role;
  const fallback = (rels: readonly Relationship[]) => {
    for (const relationship of rels) {
      const path = internal(relationship);
      if (!path || !type(relationship,'image'))continue;
      const bytes=entries.get(path);
      if (!bytes) continue;
      const mime=contentTypes.get(path)?.toLowerCase();
      if (mime&&rasterMime(bytes)===mime&&!xlsxImageIssue(bytes,mime))return path;
    }
    return undefined;
  };
  const relationIds = (element: XmlElement) => element.attributes.filter(a => a.name.namespaceUri === profile.relationshipAttributes)
    .map(a => a.value);
  const matching = (part: string, ids: readonly string[]) => [...new Set(ids)].flatMap(id => byId(part,id) ?? []);
  const relationshipsOf = (element: XmlElement, part: string) => matching(part,[...descendants(element)].flatMap(relationIds));

  function inspectVml(sheet: string, rel: Relationship, known: Map<string, WorkbookEmbeddedObject>) {
    const part = internal(rel);
    const document = part ? root(part) : undefined;
    if (!part || !document) return;
    for (const shape of descendants(document)) {
      if (!named(shape, VML_NAMESPACE, 'shape')) continue;
      const client = child(shape, 'ClientData', EXCEL_VML_NAMESPACE) ?? child(shape, 'ClientData', OOXML_NAMESPACE.excel2006Main);
      if (!client) continue;
      const objectType = attribute(client, 'ObjectType');
      if (!objectType) continue;
      const shapeId: string | undefined = getXlsxVmlShapeId(shape);
      const serialId = shapeId?.replace(/^_x0000_s/u, '');
      const style = attribute(shape, 'style');
      const value = (name: string) => {
        const element = child(client, name, client.name.namespaceUri);
        return element ? contentOf(element).trim() : undefined;
      };
      const row = value('Row'), column = value('Column');
      const cell = row !== undefined && column !== undefined && /^\d+$/u.test(row) && /^\d+$/u.test(column)
        && Number(row) < 1_048_576 && Number(column) < 16_384
        ? formatXlsxCellReference({ row: Number(row) + 1, column: Number(column) + 1 }) : undefined;
      const linkedCell = value('FmlaLink');
      const anchor = value('Anchor');
      const visibility = xlsxVmlVisibility(style,value('Visible'));
      const img = child(shape, 'imagedata', VML_NAMESPACE);
      const imageRel = img && byId(part, attribute(img, 'relid', OFFICE_VML_NAMESPACE) ?? attribute(img, 'id', profile.relationshipAttributes));
      const used = [rel, ...imageRel ? [imageRel] : []];
      const appearance = { style, visibility, linkedCell, cell, anchor, fallback: fallback(used) };
      const existing = serialId ? known.get(serialId) : undefined;
      if (existing) {
        Object.assign(existing, { ...appearance, controlType: objectType, fallback: existing.fallback ?? appearance.fallback });
        existing.relationships.push(...used);
      } else {
        rows.push({ id: shapeId ?? objectType + ':' + rows.length, kind: objectType === 'Note' ? 'note' : 'control',
          sheet, part, ...optionalField('shape', shapeId), controlType: objectType, relationships: used, ...omitUndefined(appearance) });
      }
    }
  }

  function inspectDrawing(sheet: string, relationship: Relationship, known: Map<string, WorkbookEmbeddedObject>) {
    const part = internal(relationship);
    const drawing = part ? root(part) : undefined;
    if (!part || !drawing) return;
    for (const anchor of drawing.children.filter(xmlElement)) {
      const imageRelationships = relationshipsOf(anchor, part).filter(item => type(item, 'image'));
      const xdr = drawing.name.namespaceUri;
      const picture = child(anchor, 'pic', xdr);
      const nonVisual = picture && child(picture, 'nvPicPr', xdr);
      const info = nonVisual && child(nonVisual, 'cNvPr', xdr);
      const object = info && known.get(attribute(info,'id')??'');
      if (object?.kind==='ole' && !object.fallback) {
        const image = fallback(imageRelationships);
        if (image) {
          object.fallback = image;
          object.relationships.push(relationship,...imageRelationships.filter(edge=>edge.resolved===image));
        }
      }
      for (const node of descendants(anchor)) {
        if ((node.name.namespaceUri === diagramNamespace || node.name.namespaceUri === strictDiagramNamespace)
          && node.name.localName === 'relIds') {
          const linked = relationshipsOf(node, part);
          const targets = linked.flatMap(item => internal(item) ?? []);
          const nested = targets.flatMap(outgoing).filter(item => item.type === savedDiagramRelationship || type(item, 'image'));
          const companions = nested.flatMap(item => internal(item) ?? []).flatMap(outgoing).filter(item => type(item, 'image'));
          const image = fallback([...nested, ...companions, ...imageRelationships]);
          const fallbackLink = imageRelationships.find(item => item.resolved === image);
          const id = linked.find(item => type(item, 'diagramData'))?.id ?? linked[0]?.id;
          if (id) rows.push({ id, kind: 'diagram', part, sheet,
            relationships: [relationship, ...linked, ...nested, ...companions, ...fallbackLink ? [fallbackLink] : []], ...optionalField('fallback', image) });
        }
        if (node.name.localName !== 'contentPart' || ![drawingNamespace, strictDrawingNamespace, contentDrawingNamespace].includes(node.name.namespaceUri)) continue;
        // Only the explicit r:id identifies the XML content. Descendants
        // can have unrelated hyperlink or extension relationships.
        const id = getOoxmlAttribute(node, node.name.namespaceUri===contentDrawingNamespace
          ? OOXML_NAMESPACE.relationshipAttributes : profile.relationshipAttributes, 'id');
        for (const asset of id ? matching(part,[id]) : []) {
          const target = internal(asset);
          if (!target || !type(asset, 'customXml')) continue;
          const partRoot = root(target);
          if (!partRoot || !named(partRoot, inkNamespace, 'ink')) continue;
          const image = fallback(imageRelationships);
          const fallbackLink = imageRelationships.find(item => item.resolved === image);
          rows.push({ id: asset.id, kind: 'ink', part: target, sheet,
            relationships: [relationship, asset, ...fallbackLink ? [fallbackLink] : []], ...optionalField('fallback', image) });
        }
      }
    }
  }

  for (const sheet of layout.sheets) {
    signal?.throwIfAborted();
    const part = sheet.partPath;
    if (!outgoing(part).some(relation => ['vmlDrawing', 'drawing', 'control', 'oleObject', 'package'].some(role => type(relation, role)))) continue;
    const worksheet = root(part);
    if (!worksheet) continue;
    const known = new Map<string, WorkbookEmbeddedObject>();
    const deferred: (() => void)[] = [];
    for (const e of descendants(worksheet)) {
      if (e.name.namespaceUri !== profile.spreadsheetml || !activeContentTags.has(e.name.localName)) continue;
      const relation = byId(part, attribute(e, 'id', profile.relationshipAttributes));
      if (e.name.localName === 'drawing') {
        if (relation && type(relation, 'drawing')) deferred.push(() => inspectDrawing(sheet.name, relation, known));
        continue;
      }
      if (e.name.localName.startsWith('legacyDrawing')) {
        if (relation && type(relation, 'vmlDrawing')) {
          rows.push({ id: relation.id, kind: 'legacy-drawing', name: e.name.localName, sheet: sheet.name,
            part: internal(relation) ?? part, relationships: [relation] });
          deferred.push(() => inspectVml(sheet.name, relation, known));
        }
        continue;
      }
      const control = e.name.localName === 'control';
      const shape = attribute(e, 'shapeId');
      const source = internal(relation);
      const shapeRelationships = relationshipsOf(e, part);
      const record: WorkbookEmbeddedObject = { id: (relation?.id ?? shape) || sheet.name + ':' + rows.length, kind: control ? 'control' : 'ole',
        sheet: sheet.name, part: source ?? part, ...omitUndefined({shape, name: attribute(e, 'name'), progId: attribute(e, 'progId'),
        fallback: fallback(shapeRelationships)}), relationships: shapeRelationships };
      if (source && control && type(relation, 'control')) {
        const controlRoot = root(source);
        if (controlRoot && named(controlRoot, activeXNamespace, 'ocx')) {
          const classId = attribute(controlRoot, 'classid', activeXNamespace);
          const persistence = attribute(controlRoot, 'persistence', activeXNamespace);
            if (classId !== undefined) record.classId = classId;
          if (persistence !== undefined) record.persistence = persistence;
          const binaries = relationshipsOf(controlRoot, source).filter(item => item.type === activeXRelationship);
          record.relationships.push(...binaries);
          const binary = internal(binaries[0]);
          const buffer = binary ? entries.get(binary) : undefined;
          if (buffer) record.binaryBytes = buffer.length;
        }
      } else if (source && !control) {
        const buffer = entries.get(source);
        if (buffer) record.binaryBytes = buffer.length;
        const properties = child(e, 'objectPr', profile.spreadsheetml);
        const name = (properties && attribute(properties,'altText')) || source.split('/').at(-1);
        if (name !== undefined) record.name ??= name;
      }
      rows.push(record);
      if (shape) known.set(shape, record);
    }
    for (const inspect of deferred) inspect();
  }

  for (const relation of outgoing(layout.workbook)) {
    if (!type(relation, 'connections')) continue;
    const part = internal(relation);
    const connections = part ? root(part) : undefined;
    if (!part || !connections) continue;
    for (const connection of childOoxmlElements(connections, profile.spreadsheetml, 'connection')) {
      const description = attribute(connection, 'description');
      if (description === undefined) continue;
      rows.push({ id: attribute(connection, 'id') ?? relation.id, kind: 'connection', part, ...optionalField('name', attribute(connection, 'name')),
        description, relationships: [relation] });
    }
  }
  return rows;
}
