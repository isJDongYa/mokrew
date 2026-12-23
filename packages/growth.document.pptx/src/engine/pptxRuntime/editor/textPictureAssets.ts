import type { PresentationNamespaces, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { packItemKey } from '@mokrew/document/opc/opc/package';
import { posix } from 'node:path';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { IMAGE_FORMATS } from '../presentation/editorConstants.js';
import { imageBytes } from '../presentation/editorSlideLifecycle.js';
import { pptxNaturalPictureSize } from '../presentation/pictureResources.js';

export function preparePptxTextPictures(ast: PresentationSnapshot, slide: PresentationSlide, sourcePart: string, resourceEntries: OoxmlArchiveEntries | undefined, paint: Record<string, any> | undefined, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const authored = ast.importedRelationships?.[sourcePart]
    ?? ast.source.relationshipSets.find((set: Record<string, unknown>) => set.sourcePart === sourcePart)?.relationships ?? [];
  const relationships = new Map(authored.map((relation: Record<string, unknown>) => [relation.id, relation]));
  for (const link of Object.values(ast.textLinks?.[slide.id] ?? {})) relationships.set((link as Record<string, any>).id, link);
  const staged = ast.textPictureAssets;
  let assets = staged;
  const imageType = profile.relationshipAttributes + '/image';
  const relate = (part: string, asset: Record<string, unknown>) => {
    relationships.set(asset.relationshipId, {
      id: asset.relationshipId, type: imageType, targetMode: 'Internal', resolvedTarget: part,
    });
  };
  for (const [part, asset] of Object.entries(staged ?? {})) {
    if ((asset as Record<string, any>).slideIds.includes(slide.id)) relate(part, asset as Record<string, any>);
  }

  let prepared = paint;
  if (paint?.kind === 'image') {
    const { mimeType, dataBase64, relationshipId, ...properties } = paint;
    if (relationshipId !== undefined) {
      if (mimeType !== undefined || dataBase64 !== undefined) throw new TypeError('PPTX text image requires either a relationshipId or image data');
      const link = relationships.get(relationshipId) as Record<string, any>;
      if (link?.type !== imageType || link.targetMode !== 'Internal'
          || (!resourceEntries?.has(link.resolvedTarget) && !staged?.[link.resolvedTarget] && !ast.importedSlideAssets?.[link.resolvedTarget])) {
        throw new Error('PPTX text image relationship is stale or mismatched: ' + relationshipId);
      }
      prepared = { ...properties, relationshipId };
    } else {
      const bytes = imageBytes({ mimeType, dataBase64 });
      if (!pptxNaturalPictureSize(bytes, mimeType)) throw new TypeError('PPTX text fill picture cannot be decoded');
      const base64 = Buffer.from(bytes).toString('base64');
      const reused = Object.values(staged ?? {}).find((asset) => asset.slideIds!.includes(slide.id) && asset.mimeType === mimeType && asset.dataBase64 === base64) as Record<string, any>;
      if (reused) {
        prepared = { ...properties, relationshipId: reused.relationshipId };
      } else {
        const digest = sha256Hex(bytes).slice(0, 24);
        const id = freeIdentifier('rIdMokrewText' + digest, '', candidate => relationships.has(candidate));
        const folder = posix.join(posix.dirname(ast.presentation.partPath), 'media');
        const stem = posix.join(folder, 'mokrew-text-' + slide.id + '-' + digest);
        const part = freeIdentifier(stem, '.' + IMAGE_FORMATS[mimeType as keyof typeof IMAGE_FORMATS], candidate => resourceEntries?.has(candidate) || ast.resourcePaths.includes(candidate) || Object.hasOwn(staged ?? {}, candidate));
        const asset = Object.freeze({ slideIds: Object.freeze([slide.id]), relationshipId: id, mimeType, dataBase64: base64 });
        relate(part, asset);
        assets = Object.freeze({ ...staged, [part]: asset });
        prepared = { ...properties, relationshipId: id };
      }
    }
  }

  const entries = (assets || ast.importedRelationships?.[sourcePart] ? new Map(resourceEntries) : resourceEntries ?? new Map()) as Map<string, Uint8Array>;
  const overrides = { ...ast.source.contentTypes.overrides };
  for (const relation of authored) {
    const part = relation.resolvedTarget;
    if (relation.type !== imageType || !ast.importedSlideAssets?.[part]) continue;
    entries.set(part, readPptxResourceBytes(ast, resourceEntries as ReadonlyMap<string, Uint8Array<ArrayBufferLike>> | undefined, part)!);
    if (ast.resourceMimeTypes[part]) overrides['/' + part] = ast.resourceMimeTypes[part];
  }
  for (const [part, asset] of Object.entries(assets ?? {})) {
    if (!(asset as Record<string, any>).slideIds.includes(slide.id)) continue;
    entries.set(part, Buffer.from((asset as Record<string, any>).dataBase64, 'base64'));
    overrides['/' + part] = (asset as Record<string, any>).mimeType;
  }
  return {
    prepared, assets, entries, relationshipMap: relationships,
    contentTypes: { ...ast.source.contentTypes, packIri: true, overrides, overrideKeys: new Map(
      Object.entries(overrides).map(([part, mime]) => [packItemKey(part.slice(1)), mime])) },
  };
}

function freeIdentifier(base: string, extension: string, used: (...args: any[]) => any) {
  let candidate = base + extension;
  for (let index = 1; used(candidate); index += 1) candidate = base + '_' + index + extension;
  return candidate;
}
