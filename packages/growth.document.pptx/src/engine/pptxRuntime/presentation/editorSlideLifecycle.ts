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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PresentationEdit } from '../presentationTypes.js';
import type { OoxmlPackageModel, OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { PPTX_MODERN_COMMENTS_CONTENT_TYPE, PPTX_MODERN_COMMENTS_RELATIONSHIP } from './modernComments.js';
import { writePptxSlideCreationId } from './slideCreationId.js';
import { slideDesignTagUri } from '../ast/designMetadata.js';
import { copyPptxModernCommentPart } from './modernCommentCopies.js';
import { clonePptxOwnedChartPart, detachedPptxChartWorkbooks, isPptxChartRelationship } from './ownedChartParts.js';
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  cloneOoxmlNode,
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import './shapeGrouping.js';
import './tableCreation.js';
import './chartCreation.js';
import './shapeArrangement.js';
import './transitionValidation.js';
import {
  SLIDE_CONTENT_TYPE, NOTES_CONTENT_TYPE, COMMENTS_CONTENT_TYPE, IMAGE_FORMATS, VIDEO_FORMATS,
  AUDIO_FORMATS,
} from './editorConstants.js';
import {
  slideEditContext, requiredSlide, allocateSlideId, allocateRelationshipId, allocateSiblingPart,
  allocatePart, relationshipPart, relativeTarget, deletePart, insertionPosition, existingPosition,
  insertElementAt, ensureChild, removeNode, root, elementChildren, firstChildInNamespace, firstChild,
  attribute, nonemptyString, requiredBoolean,
} from './editorXmlSupport.js';
function slideDeclaration(list: OoxmlXmlElement, relationshipNamespace: string, slideId: string, relationshipId: string) {
  const prefix = list.name.prefix === 'r' ? 'rel' : 'r';
  return ooxmlElement(ooxmlName(list.name.prefix, 'sldId', list.name.namespaceUri), [
    { name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: relationshipNamespace },
    { name: ooxmlName('', 'id', ''), value: slideId },
    { name: ooxmlName(prefix, 'id', relationshipNamespace), value: relationshipId },
  ]);
}

function duplicateSlide(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const inspection = inspectPptxPackage(entries);
  const source = requiredSlide(inspection, command.slideId);
  const position = insertionPosition(command.position, inspection.parts.slides.length);
  const partPath = allocateSiblingPart(entries, source.partPath, 'slide');
  const slideId = allocateSlideId(inspection.parts.slides, inspection.retiredSlideIds, command.allocatedSlideId);
  const sourceDocument = parseOoxmlXml(readArchiveText(entries, source.partPath), source.partPath);
  const copyDocument = cloneOoxmlNode(sourceDocument);
  const copyRoot = root(copyDocument);
  const commonSlide = firstChild(copyRoot, 'cSld');
  if (!commonSlide) throw new Error('The PPTX source slide is missing common slide data');
  const sourceName = attribute(firstChild(root(sourceDocument), 'cSld'), 'name')
    ?? `Slide ${inspection.parts.slides.findIndex(({ id }: { id: string }) => id === source.id) + 1}`;
  setOoxmlAttribute(commonSlide, ooxmlName('', 'name', ''), command.name ?? `${sourceName} (Copy)`);
  if (command.creationId !== undefined) writePptxSlideCreationId(commonSlide, command.creationId);
  writeArchiveText(entries, partPath, serializeOoxmlXml(copyDocument));

  const sourceRelationshipPart = relationshipPart(source.partPath);
  const copyRelationshipPart = relationshipPart(partPath);
  const sourceLinks = entries.get(sourceRelationshipPart);
  if (sourceLinks) entries.set(copyRelationshipPart, new Uint8Array(sourceLinks));

  const contentType = ooxmlContentTypeForPart(inspection.packageModel.contentTypes, source.partPath) ?? SLIDE_CONTENT_TYPE;
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: contentType } });

  const relationshipId = allocateRelationshipId(pptxRelationshipsFor(inspection.packageModel, inspection.parts.presentation));
  updateOoxmlRelationships(entries, inspection.parts.presentation, {
    upsert: [{
      id: relationshipId,
      type: `${inspection.profile.documentRelationships}/slide`,
      target: relativeTarget(inspection.parts.presentation, partPath),
      targetMode: 'Internal',
    }],
  });
  cloneOwnedSlideParts(entries, inspection, source, partPath, slideId, command.creationId);

  const main = parseOoxmlXml(readArchiveText(entries, inspection.parts.presentation), inspection.parts.presentation);
  const mainRoot = root(main);
  const slideList = firstChild(mainRoot, 'sldIdLst') ?? ensureChild(mainRoot, 'sldIdLst', mainRoot.name.prefix, inspection.profile.presentationml);
  const declaration = slideDeclaration(slideList, inspection.profile.relationshipAttributes, slideId, relationshipId);
  const prior=elementChildren(slideList,'sldId').find(el=>attribute(el,'id')===source.id);
  const priorList=firstChild(prior,'extLst');
  if(prior && priorList) {
    const tags=cloneOoxmlNode(priorList);
    tags.children=elementChildren(tags,'ext').filter((el: OoxmlXmlElement)=>el.name.namespaceUri===slideList.name.namespaceUri &&
      attribute(el,'uri')?.toUpperCase()===slideDesignTagUri);
    if(tags.children.length) {
      for (const decl of prior.attributes) if(decl.name.namespaceUri===OOXML_NAMESPACE.xmlns &&
        !tags.attributes.some(a=>a.name.namespaceUri===OOXML_NAMESPACE.xmlns && a.name.localName===decl.name.localName))
        tags.attributes.push({...decl});
      declaration.children.push(tags);
    }
  }
  insertElementAt(slideList, 'sldId', position, declaration);
  writeArchiveText(entries, inspection.parts.presentation, serializeOoxmlXml(main));
}

function cloneOwnedSlideParts(entries: Map<string, Uint8Array>, inspection: ReturnType<typeof inspectPptxPackage>, source: ReturnType<typeof requiredSlide>, newSlidePart: string, newSlideId: string, creationId: number | undefined) {
  const charts = new Map<string, string>();
  for (const relationship of source.relationships) {
    if (isPptxChartRelationship(relationship.type) && relationship.targetMode === 'Internal'
      && entries.has(relationship.resolvedTarget)) {
      const sourceChart = relationship.resolvedTarget;
      const chart = charts.get(sourceChart) ?? clonePptxOwnedChartPart(entries, inspection.packageModel, sourceChart).partPath;
      charts.set(sourceChart, chart);
      updateOoxmlRelationships(entries, newSlidePart, {
        upsert: [{ id: relationship.id, type: relationship.type, target: relativeTarget(newSlidePart, chart), targetMode: 'Internal' }],
      });
      continue;
    }
    const modern = relationship.type === PPTX_MODERN_COMMENTS_RELATIONSHIP;
    const documentRelationships = inspection.profile.documentRelationships;
    const notes = relationship.type === documentRelationships + '/notesSlide';
    const legacy = relationship.type === documentRelationships + '/comments';
    if ((!notes && !legacy && !modern) || relationship.targetMode !== 'Internal') continue;
    const sourceBytes = entries.get(relationship.resolvedTarget);
    if (!sourceBytes) continue;
    const clonedPart = allocateSiblingPart(entries, relationship.resolvedTarget, notes ? 'notesSlide' : 'comments');
    if (modern) copyPptxModernCommentPart(entries, relationship.resolvedTarget, clonedPart, source.id, newSlideId, creationId);
    else entries.set(clonedPart, new Uint8Array(sourceBytes));
    const sourceRels = relationshipPart(relationship.resolvedTarget);
    const clonedRels = relationshipPart(clonedPart);
    const links = entries.get(sourceRels);
    if (links) entries.set(clonedRels, new Uint8Array(links));
    const fallbackContentType = notes ? NOTES_CONTENT_TYPE : modern ? PPTX_MODERN_COMMENTS_CONTENT_TYPE : COMMENTS_CONTENT_TYPE;
    updateOoxmlContentTypes(entries, {
      overrides: { [clonedPart]: ooxmlContentTypeForPart(inspection.packageModel.contentTypes, relationship.resolvedTarget) ?? fallbackContentType },
    });
    updateOoxmlRelationships(entries, newSlidePart, {
      upsert: [{
        id: relationship.id,
        type: relationship.type,
        target: relativeTarget(newSlidePart, clonedPart),
        targetMode: 'Internal',
      }],
    });
    if (notes && entries.has(clonedRels)) {
      const notesRelationships = pptxRelationshipsFor(inspection.packageModel, relationship.resolvedTarget);
      const backReference = notesRelationships.find(({ type }) => type === `${inspection.profile.documentRelationships}/slide`);
      if (backReference) updateOoxmlRelationships(entries, clonedPart, {
        upsert: [{
          id: backReference.id,
          type: backReference.type,
          target: relativeTarget(clonedPart, newSlidePart),
          targetMode: 'Internal',
        }],
      });
    }
  }
}

function moveSlide(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const inspection = inspectPptxPackage(entries);
  const source = requiredSlide(inspection, command.slideId);
  const position = existingPosition(command.position, inspection.parts.slides.length);
  const current = inspection.parts.slides.findIndex(({ id }: { id: string }) => id === source.id);
  if (current === position) return;
  const document = parseOoxmlXml(readArchiveText(entries, inspection.parts.presentation), inspection.parts.presentation);
  const list = firstChild(root(document), 'sldIdLst');
  const declarations = elementChildren(list, 'sldId');
  const target = declarations.find((element) => attribute(element, 'id') === source.id);
  if (!list || !target) throw new Error('PPTX slide declaration is missing');
  removeNode(list, target);
  insertElementAt(list, 'sldId', position, target);
  writeArchiveText(entries, inspection.parts.presentation, serializeOoxmlXml(document));
}

export function writePptxSlideOrder(entries: Map<string, Uint8Array>, presentationPart: string, slideIds: string[]) {
  const document = parseOoxmlXml(readArchiveText(entries, presentationPart), presentationPart);
  const list = firstChild(root(document), 'sldIdLst');
  const declarations = elementChildren(list, 'sldId');
  const byId = new Map(declarations.map(node => [attribute(node, 'id'), node]));
  const ordered = slideIds.map((id: string) => byId.get(id));
  if (ordered.length !== declarations.length || !ordered.every(node => node !== undefined) || new Set(ordered).size !== ordered.length) {
    throw new Error('PPTX slide order does not match the presentation declarations');
  }
  if (!list || ordered.every((node, index: number) => node === declarations[index])) return;
  const replacing = new Set(declarations);
  let index = 0;
  list.children = list.children.map(child => child.kind === 'element' && replacing.has(child) ? itemAt(ordered, index++) : child);
  writeArchiveText(entries, presentationPart, serializeOoxmlXml(document));
}

function deleteSlide(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const inspection = inspectPptxPackage(entries);
  if (inspection.parts.slides.length <= 1) throw new Error('PPTX presentation must retain at least one slide');
  const slide = requiredSlide(inspection, command.slideId);
  const document = parseOoxmlXml(readArchiveText(entries, inspection.parts.presentation), inspection.parts.presentation);
  const list = firstChild(root(document), 'sldIdLst');
  const declaration = elementChildren(list, 'sldId').find((element) => attribute(element, 'id') === slide.id);
  removeNode(list, declaration);
  removeDescendantsWhere(root(document), (element: OoxmlXmlElement) =>
    (element.name.localName === 'sldId' && attribute(element, 'id') === slide.id)
    || (element.name.localName === 'sld' && relationshipAttributeValue(element, 'id') === slide.relationshipId));
  writeArchiveText(entries, inspection.parts.presentation, serializeOoxmlXml(document));
  updateOoxmlRelationships(entries, inspection.parts.presentation, { removeIds: [slide.relationshipId] });
  const owned = slide.relationships
    .filter((relationship) => relationship.targetMode === 'Internal'
      && (isPptxChartRelationship(relationship.type) || /\/(comments|notesSlide)$/u.test(relationship.type))
      && isExclusivelyReferencedBy(inspection.packageModel, relationship.resolvedTarget, slide.partPath));
  const detachedCharts = owned.filter((rel) => isPptxChartRelationship(rel.type)).map((rel) => rel.resolvedTarget);
  const ownedParts = [...new Set(owned.map((rel) => rel.resolvedTarget))];
  ownedParts.push(...detachedPptxChartWorkbooks(inspection.packageModel, detachedCharts, new Set([slide.partPath, ...ownedParts])));
  const retiring = new Set([slide.partPath,...ownedParts]);
  for (const data of command.retiredCustomXml ?? []) {
    if (inspection.packageModel.relationshipSets.some(set => !retiring.has(set.sourcePart)
      && set.relationships.some(rel => rel.targetMode === 'Internal' && rel.resolvedTarget === data.partPath))) {
      throw new Error('PPTX custom data still has a live owner');
    }
    ownedParts.push(data.partPath);
    if (data.propertiesPart) {
      if (!isExclusivelyReferencedBy(inspection.packageModel,data.propertiesPart,data.partPath)) {
        throw new Error('PPTX custom data properties still have a live owner');
      }
      ownedParts.push(data.propertiesPart);
    }
  }
  for (const partPath of ownedParts) deletePart(entries, partPath as string);
  deletePart(entries, slide.partPath);
  updateOoxmlContentTypes(entries, {
    overrides: Object.fromEntries([slide.partPath, ...ownedParts].map((partPath) => [partPath, null])),
    cleanupOrphans: true,
  });
}

function isExclusivelyReferencedBy(packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, targetPart: unknown, ownerPart: unknown) {
  const references = packageModel.relationshipSets.flatMap(({ sourcePart, relationships }) => relationships
    .filter(({ resolvedTarget, targetMode }) => targetMode === 'Internal' && resolvedTarget === targetPart)
    .map(() => sourcePart));
  return references.length > 0 && references.every((sourcePart: string) => sourcePart === ownerPart);
}

function ownedShapeRelationship(relationship: { type: string }) {
  const kind = relationship.type.slice(relationship.type.lastIndexOf('/') + 1);
  return isPptxChartRelationship(relationship.type)
    || ['audio', 'diagramData', 'diagramDrawing', 'image', 'media', 'oleObject', 'package', 'video'].includes(kind);
}

function relationshipReferences(node: OoxmlXmlElement | undefined) {
  const output: string[] = [];
  const visit = (element: OoxmlXmlElement | undefined) => {
    if (!element || element.kind !== 'element') return;
    for (const item of element.attributes) {
      if (item.name.namespaceUri.includes('/relationships') && item.value) output.push(item.value);
    }
    for (const child of element.children) visit(child as OoxmlXmlElement);
  };
  visit(node);
  return [...new Set(output)];
}

function relationshipAttributeValue(node: OoxmlXmlElement | undefined, localName: string) {
  return node?.attributes.find(({ name }) => name.localName === localName && name.namespaceUri.includes('/relationships'))?.value;
}

function removeDescendantsWhere(parent: OoxmlXmlElement | undefined, predicate: (element: OoxmlXmlElement) => boolean) {
  if (!parent?.children) return;
  parent.children = parent.children.filter((child) => child.kind !== 'element' || !predicate(child));
  for (const child of parent.children) {
    if (child.kind === 'element') removeDescendantsWhere(child, predicate);
  }
}

function imageBytes(command: {mimeType?: unknown; dataBase64?: unknown}) {
  if (typeof command.mimeType !== 'string' || !Object.hasOwn(IMAGE_FORMATS, command.mimeType)) throw new TypeError(`PPTX image MIME type is unsupported: ${command.mimeType}`);
  if (typeof command.dataBase64 !== 'string' || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(command.dataBase64)) {
    throw new TypeError('PPTX image dataBase64 is invalid');
  }
  const bytes = new Uint8Array(Buffer.from(command.dataBase64, 'base64'));
  if (bytes.byteLength < 1 || bytes.byteLength > 50 * 1024 * 1024) throw new RangeError('PPTX image must contain 1 byte to 50 MiB');
  return bytes;
}

function videoBytes(command: PresentationEdit) {
  if (typeof command.mimeType !== 'string' || !Object.hasOwn(VIDEO_FORMATS, command.mimeType)) throw new TypeError(`PPTX video MIME type is unsupported: ${command.mimeType}`);
  if (typeof command.dataBase64 !== 'string' || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(command.dataBase64)) {
    throw new TypeError('PPTX video dataBase64 is invalid');
  }
  const bytes = new Uint8Array(Buffer.from(command.dataBase64, 'base64'));
  if (bytes.byteLength < 1 || bytes.byteLength > 500 * 1024 * 1024) throw new RangeError('PPTX video must contain 1 byte to 500 MiB');
  if (command.mimeType === 'video/mp4' && !containsByteSequence(bytes.subarray(0, 64), [0x66, 0x74, 0x79, 0x70], 4)) {
    throw new TypeError('PPTX MP4 video must contain an ISO base media ftyp signature');
  }
  if (command.mimeType === 'video/webm' && !startsWithBytes(bytes, [0x1A, 0x45, 0xDF, 0xA3])) {
    throw new TypeError('PPTX WebM video must contain an EBML container signature');
  }
  if (command.mimeType === 'video/ogg' && !startsWithBytes(bytes, [0x4F, 0x67, 0x67, 0x53])) {
    throw new TypeError('PPTX Ogg video must contain an Ogg container signature');
  }
  return bytes;
}

function audioBytes(command: PresentationEdit) {
  if (typeof command.mimeType !== 'string' || !Object.hasOwn(AUDIO_FORMATS, command.mimeType)) throw new TypeError(`PPTX audio MIME type is unsupported: ${command.mimeType}`);
  if (typeof command.dataBase64 !== 'string' || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(command.dataBase64)) {
    throw new TypeError('PPTX audio dataBase64 is invalid');
  }
  const bytes = new Uint8Array(Buffer.from(command.dataBase64, 'base64'));
  if (bytes.byteLength < 1 || bytes.byteLength > 200 * 1024 * 1024) throw new RangeError('PPTX audio must contain 1 byte to 200 MiB');
  if (command.mimeType === 'audio/mpeg'
    && !startsWithBytes(bytes, [0x49, 0x44, 0x33])
    && !(bytes.byteLength >= 2 && bytes[0] === 0xFF && (itemAt(bytes, 1) & 0xE0) === 0xE0)) {
    throw new TypeError('PPTX MP3 audio must contain an ID3 or MPEG frame signature');
  }
  if (command.mimeType === 'audio/mp4' && !containsByteSequence(bytes.subarray(0, 64), [0x66, 0x74, 0x79, 0x70], 4)) {
    throw new TypeError('PPTX M4A audio must contain an ISO base media ftyp signature');
  }
  if (command.mimeType === 'audio/wav'
    && (!startsWithBytes(bytes, [0x52, 0x49, 0x46, 0x46]) || !startsWithBytes(bytes.subarray(8), [0x57, 0x41, 0x56, 0x45]))) {
    throw new TypeError('PPTX WAV audio must contain RIFF and WAVE signatures');
  }
  if (command.mimeType === 'audio/ogg' && !startsWithBytes(bytes, [0x4F, 0x67, 0x67, 0x53])) {
    throw new TypeError('PPTX Ogg audio must contain an Ogg container signature');
  }
  return bytes;
}

function startsWithBytes(bytes: Uint8Array<ArrayBuffer>, signature: number[]) {
  return bytes.byteLength >= signature.length && signature.every((value, index: number) => bytes[index] === value);
}

function containsByteSequence(bytes: Uint8Array<ArrayBuffer>, signature: number[], minimumIndex = 0) {
  for (let offset = minimumIndex; offset <= bytes.byteLength - signature.length; offset += 1) {
    if (signature.every((value, index: number) => bytes[offset + index] === value)) return true;
  }
  return false;
}

function addSlide(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const inspection = inspectPptxPackage(entries);
  const position = insertionPosition(command.position, inspection.parts.slides.length);
  const layout = command.layoutPartPath
    ? inspection.parts.slideLayouts.find(({ partPath }) => partPath === command.layoutPartPath)
    : inspection.parts.slideLayouts[0];
  if (!layout) throw new Error('PPTX cannot add a slide without an available slide layout');
  const sourceDirectory = path.posix.join(path.posix.dirname(inspection.parts.presentation), 'slides');
  const partPath = allocatePart(entries, sourceDirectory, 'slide', '.xml');
  const relationshipId = allocateRelationshipId(pptxRelationshipsFor(inspection.packageModel, inspection.parts.presentation));
  const slideId = allocateSlideId(inspection.parts.slides, inspection.retiredSlideIds, command.allocatedSlideId);
  const p = inspection.profile.presentationml;
  const a = inspection.profile.drawingml;
  const document = {
    kind: 'document', declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' }, children: [
      ooxmlElement(ooxmlName('p', 'sld', p), [
        { name: ooxmlName('xmlns', 'p', 'http://www.w3.org/2000/xmlns/'), value: p },
        { name: ooxmlName('xmlns', 'a', 'http://www.w3.org/2000/xmlns/'), value: a },
        { name: ooxmlName('xmlns', 'r', 'http://www.w3.org/2000/xmlns/'), value: inspection.profile.relationshipAttributes },
      ], [
        ooxmlElement(ooxmlName('p', 'cSld', p), [{ name: ooxmlName('', 'name', ''), value: command.name ?? `Slide ${inspection.parts.slides.length + 1}` }], [
          ooxmlElement(ooxmlName('p', 'spTree', p), [], [
            ooxmlElement(ooxmlName('p', 'nvGrpSpPr', p), [], [
              ooxmlElement(ooxmlName('p', 'cNvPr', p), [{ name: ooxmlName('', 'id', ''), value: '1' }, { name: ooxmlName('', 'name', ''), value: '' }]),
              ooxmlElement(ooxmlName('p', 'cNvGrpSpPr', p)), ooxmlElement(ooxmlName('p', 'nvPr', p)),
            ]),
            ooxmlElement(ooxmlName('p', 'grpSpPr', p)),
          ]),
        ]),
        ooxmlElement(ooxmlName('p', 'clrMapOvr', p), [], [ooxmlElement(ooxmlName('a', 'masterClrMapping', a))]),
      ]),
    ],
  };
  writeArchiveText(entries, partPath, serializeOoxmlXml(document as OoxmlXmlDocument));
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: SLIDE_CONTENT_TYPE } });
  updateOoxmlRelationships(entries, partPath, { upsert: [{
    id: 'rId1', type: `${inspection.profile.documentRelationships}/slideLayout`,
    target: relativeTarget(partPath, layout.partPath), targetMode: 'Internal',
  }] });
  updateOoxmlRelationships(entries, inspection.parts.presentation, { upsert: [{
    id: relationshipId, type: `${inspection.profile.documentRelationships}/slide`,
    target: relativeTarget(inspection.parts.presentation, partPath), targetMode: 'Internal',
  }] });
  const main = parseOoxmlXml(readArchiveText(entries, inspection.parts.presentation), inspection.parts.presentation);
  const mainRoot = root(main);
  const list = firstChild(mainRoot, 'sldIdLst') ?? ensureChild(mainRoot, 'sldIdLst', mainRoot.name.prefix, p);
  insertElementAt(list, 'sldId', position, slideDeclaration(list, inspection.profile.relationshipAttributes, slideId, relationshipId));
  writeArchiveText(entries, inspection.parts.presentation, serializeOoxmlXml(main));
}

function setSlideHidden(entries: Map<string, Uint8Array>, command: PresentationEdit, bound: ReturnType<typeof import('./editorXmlSupport.js').boundSlideContext>) {
  const context = bound ?? slideEditContext(entries, command.slideId);
  if (command.kind === 'presentation.setSlideMasterShapes') {
    const visible = requiredBoolean(command.showMasterShapes, 'showMasterShapes');
    setOoxmlAttribute(context.slideRoot, ooxmlName('', 'showMasterSp', ''), visible ? undefined : '0');
  } else {
    const hidden = requiredBoolean(command.hidden, 'hidden');
    setOoxmlAttribute(context.slideRoot, ooxmlName('', 'show', ''), hidden ? '0' : undefined);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function setSlideLayout(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const inspection = inspectPptxPackage(entries);
  const slide = requiredSlide(inspection, command.slideId);
  const layoutPartPath = nonemptyString(command.layoutPartPath, 'layoutPartPath');
  const layout = inspection.parts.slideLayouts.find(({ partPath }) => partPath === layoutPartPath);
  if (!layout) throw new Error(`PPTX slide layout was not found: ${layoutPartPath}`);
  if (command.resetColorMap) {
    const document = parseOoxmlXml(readArchiveText(entries, slide.partPath),slide.partPath);
    const override = firstChildInNamespace(root(document),'clrMapOvr',inspection.profile.presentationml);
    const mapping = firstChildInNamespace(override,'overrideClrMapping',inspection.profile.drawingml);
    if (override && mapping) {
      const prefix = mapping.name.prefix ?? 'a';
      const inherit = ooxmlElement(ooxmlName(prefix,'masterClrMapping',inspection.profile.drawingml),
        mapping.attributes.filter(attr=>attr.name.qualifiedName==='xmlns' || attr.name.prefix==='xmlns'));
      override.children.splice(override.children.indexOf(mapping),1,inherit);
      writeArchiveText(entries,slide.partPath,serializeOoxmlXml(document));
    }
  }
  const relationshipType = `${inspection.profile.documentRelationships}/slideLayout`;
  const existing = slide.relationships.find(({ type }: { type: string }) => type === relationshipType);
  if (existing?.resolvedTarget === layout.partPath) return;
  const relationshipId = existing?.id ?? allocateRelationshipId(slide.relationships);
  updateOoxmlRelationships(entries, slide.partPath, { upsert: [{
    id: relationshipId,
    type: relationshipType,
    target: relativeTarget(slide.partPath, layout.partPath),
    targetMode: 'Internal',
  }] });
}

export { duplicateSlide, cloneOwnedSlideParts, moveSlide, deleteSlide, isExclusivelyReferencedBy, ownedShapeRelationship, relationshipReferences, relationshipAttributeValue, removeDescendantsWhere, imageBytes, videoBytes, audioBytes, startsWithBytes, containsByteSequence, addSlide, setSlideHidden, setSlideLayout };
