import type { PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { copyPptxMediaSources } from '../ast/mediaResources.js';

export function capturePptxGroupMedia(ast: PresentationSnapshot, slide: PresentationSlide, members: Record<string, any>, ids: Map<string, any>) {
  const active = [...members.values()].map(({ shape }) => shape)
    .filter(shape => shape.type === 'video' || shape.type === 'audio');
  if (!active.length) return undefined;
  const sourcePart = ast.textBodiesBySlide[slide.id]?.sourcePart ?? slide.partPath;
  const authored = ast.importedRelationships?.[sourcePart] ?? ast.source.relationshipSets.find((set: Record<string, unknown>) => set.sourcePart === sourcePart)?.relationships ?? [];
  const occupied = new Set([
    ...authored.map((link: Record<string, unknown>) => link.id),
    ...(ast.mediaSourcesBySlide[slide.id]?.relationships ?? []).map((link: Record<string, unknown>) => link.id),
  ]);
  const changes: Record<string, any> = {};
  const patches = new Map();
  const paths = new Set();
  for (const shape of active) {
    const previous = ast.mediaResourceChanges?.[slide.id]?.[shape.id];
    if (!previous) continue;
    const id = ids.get(shape.id);
    const reserve = (role: string) => {
      const stem = 'rIdMokrewGroupMedia' + id + role;
      let candidate = stem;
      for (let i = 1; occupied.has(candidate); i += 1) candidate = stem + '_' + i;
      occupied.add(candidate);
      return candidate;
    };
    const relink = (link: Record<string, unknown>, role: string) => {
      paths.add(link.resourceId);
      return Object.freeze({ ...link, relationshipId: reserve(role) });
    };
    let source;
    if (previous.source) {
      const old = previous.source;
      paths.add(old.resourceId);
      const legacy = old.legacyRelationshipId && reserve('Source');
      const modern = old.extensionRelationshipId && (old.extensionRelationshipId === old.legacyRelationshipId
        ? legacy : reserve('SourceExtension'));
      source = Object.freeze({ resourceId: old.resourceId, legacyRelationshipId: legacy, extensionRelationshipId: modern });
    }
    const poster = previous.poster ? relink(previous.poster, 'Poster') : previous.poster;
    const captions = previous.captions?.map((link: any, i: number) => relink(link, 'Caption' + i));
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
        mediaCaptions: Object.freeze(shape.mediaCaptions.map((item: Record<string, unknown>) => {
          const staged = captions.find((link: Record<string, unknown>) => link.id === item.id);
          return staged ? Object.freeze({ ...item, relationshipId: staged.relationshipId }) : item;
        })),
      } : {}),
    }));
    changes[id] = Object.freeze({
      ...(source ? { source } : {}),
      ...(Object.hasOwn(previous, 'poster') ? { poster } : {}),
      ...(captions?.length ? { captions: Object.freeze(captions) } : {}),
      ...(extension ? { captionMediaRelationshipId: extension } : {}),
    });
  }
  const assets = Object.freeze(Object.fromEntries([...paths].map(part => [part, ast.mediaAssets![part as string]])));
  return { active, changes: Object.freeze(changes), patches, assets };
}

export function registerPptxGroupMedia(ast: PresentationSnapshot, slide: PresentationSlide, copiedGroup: any, media: Record<string, any>) {
  const base = copyPptxMediaSources({
    ...ast, mediaResourceChanges: { [slide.id]: media.changes },
  } as Parameters<typeof copyPptxMediaSources>[0], { ...slide, elements: [copiedGroup] });
  const references = { ...base?.references };
  const count = (shapes: any[]) => {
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
  return Object.freeze({ ...base, references: Object.freeze(references) });
}
