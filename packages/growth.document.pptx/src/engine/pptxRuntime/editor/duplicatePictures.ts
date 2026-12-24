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
import type { PresentationDrawing, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';
import { posix } from 'node:path';
import { cloneOoxmlNode } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { remapPptxCopiedImages } from '../ast/copiedImages.js';
import { relativeTarget } from '../presentation/editorXmlSupport.js';
import { partsComparisonKey } from './shapeClipboard.js';

// The copy may contain an edited raster, vector fallback and retained original.
// Copy the referenced bytes as-is. Replacing the picture would lose sources,
// crop/effects or external links that must survive a drag.
export function copyPptxDrawingPictures(ast: PresentationSnapshot, entries: OoxmlArchiveEntries, slide: PresentationSlide, members: ReadonlyMap<string, { shape: PresentationDrawing }>, ids: ReadonlyMap<string, string>) {
  const modelPreviews = new Set((slide.models3d ?? []).map(model => model.drawingId));
  const images = [...members.values()].map(item => item.shape).filter(shape => shape.type === 'image' && shape.pictureSources &&
    !modelPreviews.has(shape.id));
  if (!images.length) return;
  const taken = new Set([...entries.keys(), ...ast.resourcePaths, ...Object.keys(ast.clipboardAssets ?? {})].map(partsComparisonKey));
  const usedIds = new Set(ast.source.relationshipSets.flatMap((set) => set.relationships.map((link) => link.id)));
  for (const edit of ast.shapeStructureEdits) {
    if (edit.slideId === slide.id) for (const link of edit.relationships ?? []) usedIds.add(link.id);
  }
  for (const link of ast.importedRelationships?.[slide.partPath] ?? []) usedIds.add(link.id);
  const namespace = pptxDrawingMarkupProfile(ast.source.conformance).relationshipAttributes;
  const byPath = new Map<string, { partPath: string; mimeType: string; dataBase64: string; relationships: OoxmlPackageRelationship[] }>();
  const byId = new Map<string, OoxmlPackageRelationship>();
  const patches = new Map<string, Partial<PresentationDrawing>>();
  function copyReference<T extends {relationshipId?:string; resourceId?:string; mimeType?:string; targetMode?:string}>(reference: T, image: PresentationDrawing) {
    const { relationshipId, resourceId, mimeType } = reference;
    if (!resourceId || !relationshipId || reference.targetMode !== 'Internal') return reference;
    let part = byPath.get(resourceId);
    if (!part) {
      const bytes = readPptxResourceBytes(ast, entries, resourceId);
      if (!bytes || !mimeType) throw new Error('PPTX copied picture has no embedded resource: ' + resourceId);
      const extension = posix.extname(resourceId);
      const stem = posix.join(posix.dirname(resourceId), posix.basename(resourceId, extension) + '-copy');
      let index = 1, partPath: string;
      do { partPath = stem + index++ + extension } while (taken.has(partsComparisonKey(partPath)));
      taken.add(partsComparisonKey(partPath));
      part = { partPath, mimeType, dataBase64: Buffer.from(bytes).toString('base64'), relationships: [] };
      byPath.set(resourceId, part);
    }
    let link = byId.get(relationshipId);
    if (!link) {
      const type = image.pictureFillMarkup?.relationships.find(link => link.id === relationshipId)?.type ?? namespace + '/image';
      let index = 1, id: string;
      do { id = 'rIdMokrewCopyImage' + ids.get(image.id) + '_' + index++ } while (usedIds.has(id));
      usedIds.add(id);
      link = { id, type, target: relativeTarget(slide.partPath, part.partPath),
        targetMode: 'Internal', resolvedTarget: part.partPath };
      byId.set(relationshipId, link);
    }
    return { ...reference, relationshipId: link.id, target: link.target, resourceId: part.partPath };
  }
  for (const image of images) {
    const pictureSources = { ...image.pictureSources };
    for (const role of ['embedded', 'link', 'vector', 'vectorLink', 'original'] as const) {
      if (pictureSources[role]) pictureSources[role] = copyReference(pictureSources[role], image);
    }
    if (pictureSources.fallbackResourceId) {
      if (pictureSources.embedded?.resourceId !== undefined) pictureSources.fallbackResourceId = pictureSources.embedded.resourceId;
      else delete pictureSources.fallbackResourceId;
    }
    const active = image.relationshipId && byId.get(image.relationshipId);
    const patch: {pictureSources: NonNullable<PresentationDrawing['pictureSources']>; relationshipId?:string; resourceId?:string; pictureFillMarkup?:NonNullable<PresentationDrawing['pictureFillMarkup']>} = { pictureSources, ...(active ? { relationshipId: active.id, resourceId: active.resolvedTarget } : {}) };
    if (image.pictureFillMarkup) {
      const syntax = cloneOoxmlNode(image.pictureFillMarkup.syntax);
      remapPptxCopiedImages(syntax, namespace, byId);
      patch.pictureFillMarkup = { syntax, relationships: image.pictureFillMarkup.relationships.map(link => byId.get(link.id) ?? link) };
    }
    patches.set(image.id, patch);
  }
  if (!byId.size) return;
  const parts = [...byPath.values()];
  const relationships = [...byId.values()];
  return { patches, dependencies: { parts, relationships, links: [...byId] },
    resources: {
      clipboardAssets: { ...ast.clipboardAssets, ...Object.fromEntries(parts.map(item => [item.partPath, item])) },
      resourcePaths: [...new Set([...ast.resourcePaths, ...parts.map(item => item.partPath)])].sort(),
      resourceMimeTypes: { ...ast.resourceMimeTypes, ...Object.fromEntries(parts.map(item => [item.partPath, item.mimeType])) },
    } };
}
