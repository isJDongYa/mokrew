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
import type { PresentationDrawing, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { copyPptxMediaSources } from '../ast/mediaResources.js';

export function capturePptxGroupMedia(ast: PresentationSnapshot, slide: PresentationSlide, members: ReadonlyMap<string, { shape: PresentationDrawing }>, ids: ReadonlyMap<string, string>) {
  const active = [...members.values()].map(({ shape }) => shape)
    .filter(shape => shape.type === 'video' || shape.type === 'audio');
  if (!active.length) return undefined;
  const sourcePart = ast.textBodiesBySlide[slide.id]?.sourcePart ?? slide.partPath;
  const authored = ast.importedRelationships?.[sourcePart] ?? ast.source.relationshipSets.find((set) => set.sourcePart === sourcePart)?.relationships ?? [];
  const occupied = new Set([
    ...authored.map((link) => link.id),
    ...(ast.mediaSourcesBySlide[slide.id]?.relationships ?? []).map(link => link.id),
  ]);
  const changes: Record<string, import('../ast/mediaResources.js').PptxMediaChanges> = {};
  // A copy may lose an obsolete relationship when its replacement reuses the active id.
  type RelationshipPatch = {
    [K in 'relationshipId' | 'mediaLegacyRelationshipId' | 'mediaExtensionRelationshipId' | 'activeMediaRelationshipId']?: string | undefined
  } & Pick<PresentationDrawing, 'posterRelationshipId' | 'mediaCaptions'>;
  const patches = new Map<string, RelationshipPatch>();
  const paths = new Set<string>();
  for (const shape of active) {
    const previous = ast.mediaResourceChanges?.[slide.id]?.[shape.id];
    if (!previous) continue;
    const id = ids.get(shape.id);
    if (!id) throw new Error('PPTX media drawing was not allocated: ' + shape.id);
    const reserve = (role: string) => {
      const stem = 'rIdMokrewGroupMedia' + id + role;
      let candidate = stem;
      for (let i = 1; occupied.has(candidate); i += 1) candidate = stem + '_' + i;
      occupied.add(candidate);
      return candidate;
    };
    const relink = <T extends {resourceId: string}>(link: T, role: string) => {
      paths.add(link.resourceId);
      return Object.freeze({ ...link, relationshipId: reserve(role) });
    };
    let source: typeof previous.source;
    if (previous.source) {
      const old = previous.source;
      if (old.resourceId) paths.add(old.resourceId);
      const legacy = old.legacyRelationshipId && reserve('Source');
      const modern = old.extensionRelationshipId && (old.extensionRelationshipId === old.legacyRelationshipId
        ? legacy : reserve('SourceExtension'));
      source = Object.freeze(omitUndefined({ ...old, legacyRelationshipId: legacy, extensionRelationshipId: modern }));
    }
    const poster = previous.poster ? relink(previous.poster, 'Poster') : previous.poster;
    const captions = previous.captions?.map((link, i) => relink(link, 'Caption' + i));
    const extension = previous.captionMediaRelationshipId && reserve('CaptionExtension');
    const legacy = source?.legacyRelationshipId ?? shape.mediaLegacyRelationshipId;
    const modern = source?.extensionRelationshipId ?? extension ?? shape.mediaExtensionRelationshipId;
    const relationshipId = legacy ?? modern;
    const active = source?.legacyRelationshipId ?? source?.extensionRelationshipId ?? shape.activeMediaRelationshipId;
    if (source || poster || captions?.length || extension) patches.set(shape.id, Object.freeze({
      ...(source || extension ? { relationshipId, mediaLegacyRelationshipId: legacy, mediaExtensionRelationshipId: modern,
        activeMediaRelationshipId: active === relationshipId ? undefined : active } : {}),
      ...(poster ? { posterRelationshipId: poster.relationshipId } : {}),
      ...(captions?.length ? {
        ...optionalField('mediaCaptions', Object.freeze(shape.mediaCaptions?.map(item => {
          const staged = captions.find(link => link.id === item.id);
          return staged ? Object.freeze({ ...item, relationshipId: staged.relationshipId }) : item;
        }))),
      } : {}),
    }));
    changes[id] = Object.freeze({
      ...(source ? { source } : {}),
      ...(Object.hasOwn(previous, 'poster') ? { poster } : {}),
      ...(captions?.length ? { captions: Object.freeze(captions) } : {}),
      ...(extension ? { captionMediaRelationshipId: extension } : {}),
    });
  }
  const assets = Object.freeze(Object.fromEntries([...paths].map(part => {
    const asset = ast.mediaAssets?.[part];
    if (!asset) throw new Error('PPTX copied media is missing its asset: ' + part);
    return [part, asset] as const;
  })));
  return { active, changes: Object.freeze(changes), patches, assets };
}

export function registerPptxGroupMedia(ast: PresentationSnapshot, slide: PresentationSlide, copiedGroup: PresentationDrawing, media: NonNullable<ReturnType<typeof capturePptxGroupMedia>>) {
  const base = copyPptxMediaSources({
    ...ast, mediaResourceChanges: { [slide.id]: media.changes },
  }, { ...slide, elements: [copiedGroup] });
  const references = { ...base?.references };
  const count = (shapes: readonly PresentationDrawing[]) => {
    for (const shape of shapes) {
      if (shape.type === 'video' || shape.type === 'audio') {
        for (const id of [shape.relationshipId, shape.mediaExtensionRelationshipId]) {
          if (id) references[id] = (references[id] ?? 0) + 1;
        }
      }
      if (shape.children) count(shape.children);
    }
  };
  count([copiedGroup]);
  return Object.freeze({ relationships: base?.relationships ?? [], references: Object.freeze(references) });
}
