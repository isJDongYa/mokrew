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
import type { PresentationNamespaces, PresentationSnapshot, TextPaint } from '../presentationTypes.js';
import type { PptxTextPictureAsset } from '../ast/textPictureAssets.js';
import type { OoxmlArchiveEntries, OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { packItemKey } from '@mokrew/document/opc/opc/package';
import { posix } from 'node:path';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { IMAGE_FORMATS } from '../presentation/editorConstants.js';
import { imageBytes } from '../presentation/editorSlideLifecycle.js';
import { pptxNaturalPictureSize } from '../presentation/pictureResources.js';

export function preparePptxTextPictures(ast: PresentationSnapshot, slide: {readonly id?: string}, sourcePart: string, resourceEntries: OoxmlArchiveEntries | undefined, paint: TextPaint, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const authored: readonly OoxmlPackageRelationship[] = ast.importedRelationships?.[sourcePart]
    ?? ast.source.relationshipSets.find((set) => set.sourcePart === sourcePart)?.relationships ?? [];
  const relationships = new Map(authored.map(relation => [relation.id, relation]));
  for (const link of Object.values((slide.id ? ast.textLinks?.[slide.id] : undefined) ?? {})) relationships.set(link.id, { ...link, resolvedTarget: link.resolvedTarget ?? link.target });
  const staged = ast.textPictureAssets;
  let assets = staged;
  const imageType = profile.relationshipAttributes + '/image';
  const relate = (part: string, asset: PptxTextPictureAsset) => {
    relationships.set(asset.relationshipId, {
      id: asset.relationshipId, type: imageType, targetMode: 'Internal', target: part, resolvedTarget: part,
    });
  };
  for (const [part, asset] of Object.entries(staged ?? {})) {
    if (slide.id && asset.slideIds.includes(slide.id)) relate(part, asset);
  }

  let prepared = paint;
  if (paint?.kind === 'image') {
    const slideId = slide.id;
    if (!slideId) throw new Error('A PPTX text image must belong to a slide');
    const { mimeType, dataBase64, relationshipId, ...properties } = paint;
    if (relationshipId !== undefined) {
      if (mimeType !== undefined || dataBase64 !== undefined) throw new TypeError('PPTX text image requires either a relationshipId or image data');
      const link = relationships.get(relationshipId);
      if (link?.type !== imageType || link.targetMode !== 'Internal'
          || (!resourceEntries?.has(link.resolvedTarget) && !staged?.[link.resolvedTarget] && !ast.importedSlideAssets?.[link.resolvedTarget])) {
        throw new Error('PPTX text image relationship is stale or mismatched: ' + relationshipId);
      }
      prepared = { ...properties, relationshipId };
    } else {
      const bytes = imageBytes({ mimeType, dataBase64 });
      if (!mimeType || !pptxNaturalPictureSize(bytes, mimeType)) throw new TypeError('PPTX text fill picture cannot be decoded');
      const base64 = Buffer.from(bytes).toString('base64');
      const reused = Object.values(staged ?? {}).find((asset) => asset.slideIds.includes(slideId) && asset.mimeType === mimeType && asset.dataBase64 === base64);
      if (reused) {
        prepared = { ...properties, relationshipId: reused.relationshipId };
      } else {
        const digest = sha256Hex(bytes).slice(0, 24);
        const id = freeIdentifier('rIdMokrewText' + digest, '', candidate => relationships.has(candidate));
        const folder = posix.join(posix.dirname(ast.presentation.partPath), 'media');
        const stem = posix.join(folder, 'mokrew-text-' + slide.id + '-' + digest);
        const part = freeIdentifier(stem, '.' + Object.entries(IMAGE_FORMATS).find(([key]) => key === mimeType)?.[1], candidate => resourceEntries?.has(candidate) || ast.resourcePaths.includes(candidate) || Object.hasOwn(staged ?? {}, candidate));
        const asset = Object.freeze({ slideIds: Object.freeze([slideId]), relationshipId: id, mimeType, dataBase64: base64 });
        relate(part, asset);
        assets = Object.freeze({ ...staged, [part]: asset });
        prepared = { ...properties, relationshipId: id };
      }
    }
  }

  const additional = assets || ast.importedRelationships?.[sourcePart] ? new Map(resourceEntries) : undefined;
  const entries = additional ?? resourceEntries ?? new Map<string, Uint8Array>();
  const overrides: Record<string, string> = { ...ast.source.contentTypes.overrides };
  for (const relation of authored) {
    const part = relation.resolvedTarget;
    if (relation.type !== imageType || !ast.importedSlideAssets?.[part]) continue;
    const bytes = readPptxResourceBytes(ast, resourceEntries, part);
    if (!bytes) throw new Error('Missing PPTX text image bytes');
    additional?.set(part, bytes);
    if (ast.resourceMimeTypes[part]) overrides['/' + part] = ast.resourceMimeTypes[part];
  }
  for (const [part, asset] of Object.entries(assets ?? {})) {
    if (!slide.id || !asset.slideIds.includes(slide.id)) continue;
    additional?.set(part, Buffer.from(asset.dataBase64, 'base64'));
    overrides['/' + part] = asset.mimeType;
  }
  return {
    prepared, assets, entries, relationshipMap: relationships,
    contentTypes: { ...ast.source.contentTypes, packIri: true, overrides, overrideKeys: new Map(
      Object.entries(overrides).map(([part, mime]) => [packItemKey(part.slice(1)), mime])) },
  };
}

function freeIdentifier(base: string, extension: string, used: (candidate: string) => boolean) {
  let candidate = base + extension;
  for (let index = 1; used(candidate); index += 1) candidate = base + '_' + index + extension;
  return candidate;
}
