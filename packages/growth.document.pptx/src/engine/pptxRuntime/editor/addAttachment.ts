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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { posix } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { createOfficeFileAttachment } from '@mokrew/document/opc/ooxml/embeddedFile';
import { PPTX_ATTACHMENT_PNG_TYPE, PPTX_OLE_CONTENT_TYPE, createPptxAttachmentShape } from '../ast/attachmentCreation.js';
import type { PptxAttachmentAsset, PptxAttachmentInsertion } from '../ast/attachmentCreation.js';
import { pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { allocatePptxSlideShapeId } from '../ast/nodeIdentity.js';
import { imageBytes } from '../presentation/editorSlideLifecycle.js';
import { relativeTarget, validateBounds } from '../presentation/editorXmlSupport.js';
import { fitPptxPicture, pptxNaturalPictureSize, pptxPictureMeasurements } from '../presentation/pictureResources.js';

const attachmentLimit = 20 * 1024 * 1024;

export function addPptxAstAttachment(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  const slideIndex = ast.presentation.slides.findIndex((slide: PresentationSlide) => slide.id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const { fileName } = command;
  if (!fileName || !command.base64) throw new TypeError('PPTX attachment requires a file name and base64 data');
  const attachment = attachmentBytes(fileName, command.base64);
  const png = imageBytes({ mimeType: PPTX_ATTACHMENT_PNG_TYPE, dataBase64: command.previewBase64 });
  const dimensions = pptxPictureMeasurements(png, PPTX_ATTACHMENT_PNG_TYPE);
  if (!dimensions) throw new Error('PPTX picture data does not match a supported image');
  const bounds = Object.freeze(fitPptxPicture(validateBounds(command.bounds), dimensions));
  const shapeId = allocatePptxSlideShapeId(ast, slide, command.shapeId);
  const fallbackId = allocatePptxSlideShapeId(ast, { ...slide, elements: [...slide.elements, { id: shapeId }] });
  const assetPrefix = `mokrew-attachment-${slide.id}-${shapeId}`;
  const relationPrefix = `rIdMokrewAttachment${slide.id}_${shapeId}`;
  const folder = posix.dirname(ast.presentation.partPath);
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  const relationships = new Set([
    ...(ast.importedRelationships?.[slide.partPath] ?? ast.source.relationshipSets.find((set) => set.sourcePart === slide.partPath)?.relationships ?? []),
    ...(ast.mediaSourcesBySlide?.[slide.id]?.relationships ?? []),
  ].map(relation => relation.id));
  const existingPart = (candidate: string) => sourceEntries?.has(candidate) || Object.hasOwn(ast.attachmentAssets ?? {}, candidate);
  const source = asset(freeId(posix.join(folder, 'embeddings', 'oleObject-' + assetPrefix), '.bin', existingPart),
    freeId(relationPrefix + 'Object', '', id => relationships.has(id)), PPTX_OLE_CONTENT_TYPE, attachment);
  const thumbnail = asset(freeId(posix.join(folder, 'media', 'image-' + assetPrefix), '.png', existingPart),
    freeId(relationPrefix + 'Icon', '', id => relationships.has(id)), PPTX_ATTACHMENT_PNG_TYPE, png);
  const insertion: PptxAttachmentInsertion = Object.freeze({
    kind: 'insertAttachment', slideId: slide.id, shapeId, fallbackId, name: fileName, bounds, source, thumbnail,
  });
  const node = createPptxAttachmentShape(insertion, {
    target: relativeTarget(slide.partPath, thumbnail.partPath), ...optionalField('naturalSize', pptxNaturalPictureSize(png, PPTX_ATTACHMENT_PNG_TYPE)),
  }, profile);
  const parentNodeId = `pptx:slide:${slide.id}`;
  const nodeId = `pptx:shape:${slide.id}:${shapeId}`;
  const changedNodeIds = Object.freeze([parentNodeId, nodeId]);
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({ ...slide,
    elements: Object.freeze([...slide.elements, node]),
    directElements: Object.freeze([...(slide.directElements ?? slide.elements), node]),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }),
  });
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  return Object.freeze({
    ast: Object.freeze({ ...ast, meta,
      presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      attachmentAssets: Object.freeze({ ...ast.attachmentAssets, [source.partPath]: source, [thumbnail.partPath]: thumbnail }),
      resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, thumbnail.partPath])].sort()),
      resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes, [thumbnail.partPath]: thumbnail.mimeType }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, insertion]),
    }),
    changed: true, changedNodeIds, reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze({ kind: 'insert', nodeId, parentNodeId, position: slide.elements.length })]),
    inverse: Object.freeze({ kind: 'presentation.deleteShape', slideId: slide.id, shapeId }),
  });
}

function asset(partPath: string, relationshipId: string, mimeType: string, bytes: Uint8Array): PptxAttachmentAsset {
  return Object.freeze({ partPath, relationshipId, mimeType, dataBase64: Buffer.from(bytes).toString('base64'), byteLength: bytes.byteLength });
}

function freeId(stem: string, extension: string, used: (candidate: string) => boolean): string {
  let candidate = stem + extension;
  for (let suffix = 1; used(candidate); suffix += 1) candidate = `${stem}-${suffix}${extension}`;
  return candidate;
}

function attachmentBytes(fileName: string, base64: string): Uint8Array {
  if (typeof fileName !== 'string' || !fileName.trim() || !fileName.isWellFormed() || fileName.length > 255
    || /[\\/\x00-\x1f\x7f\uFFFE\uFFFF]/u.test(fileName) || fileName === '.' || fileName === '..') {
    throw new TypeError('Invalid PPTX attachment filename');
  }
  if (typeof base64 !== 'string' || base64.length > Math.ceil(attachmentLimit / 3) * 4) throw new TypeError('PPTX attachment exceeds 20 MiB');
  const bytes = Buffer.from(base64, 'base64');
  if (bytes.byteLength > attachmentLimit || bytes.toString('base64') !== base64) throw new TypeError('Invalid PPTX attachment bytes');
  return createOfficeFileAttachment(fileName, bytes);
}
