// @ts-nocheck
import { copyPptxMediaSources } from '../ast/mediaResources.js';

export function capturePptxGroupMedia(ast, slide, members, ids) {
  const active = [...members.values()].map(({ shape }) => shape)
    .filter(shape => shape.type === 'video' || shape.type === 'audio');
  if (!active.length) return undefined;
  const sourcePart = ast.textBodiesBySlide[slide.id]?.sourcePart ?? slide.partPath;
  const authored = ast.source.relationshipSets.find(set => set.sourcePart === sourcePart)?.relationships ?? [];
  const occupied = new Set([
    ...authored.map(link => link.id),
    ...(ast.mediaSourcesBySlide[slide.id]?.relationships ?? []).map(link => link.id),
  ]);
  const changes = {};
  const patches = new Map();
  const paths = new Set();
  for (const shape of active) {
    const previous = ast.mediaResourceChanges?.[slide.id]?.[shape.id];
    if (!previous) continue;
    const id = ids.get(shape.id);
    const reserve = (role) => {
      const stem = 'rIdMokrewGroupMedia' + id + role;
      let candidate = stem;
      for (let i = 1; occupied.has(candidate); i += 1) candidate = stem + '_' + i;
      occupied.add(candidate);
      return candidate;
    };
    const relink = (link, role) => {
      paths.add(link.resourceId);
      return Object.freeze({ ...link, relationshipId: reserve(role) });
    };
    const source = previous.source && Object.freeze({
      ...relink(previous.source, 'Source'),
      ...(previous.source.extensionRelationshipId ? { extensionRelationshipId: reserve('SourceExtension') } : {}),
    });
    const poster = previous.poster ? relink(previous.poster, 'Poster') : previous.poster;
    const captions = previous.captions?.map((link, i) => relink(link, 'Caption' + i));
    const extension = previous.captionMediaRelationshipId && reserve('CaptionExtension');
    const sharesExtension = shape.mediaExtensionRelationshipId === shape.relationshipId;
    if (source || poster || captions?.length || extension) patches.set(shape.id, Object.freeze({
      ...(source ? { relationshipId: source.relationshipId } : {}),
      ...(poster ? { posterRelationshipId: poster.relationshipId } : {}),
      ...(captions?.length ? {
        mediaCaptions: Object.freeze(shape.mediaCaptions.map(item => {
          const staged = captions.find(link => link.id === item.id);
          return staged ? Object.freeze({ ...item, relationshipId: staged.relationshipId }) : item;
        })),
      } : {}),
      ...(extension || source?.extensionRelationshipId || source && sharesExtension ? {
        mediaExtensionRelationshipId: extension ?? source.extensionRelationshipId ?? source.relationshipId,
      } : {}),
    }));
    changes[id] = Object.freeze({
      ...(source ? { source } : {}),
      ...(Object.hasOwn(previous, 'poster') ? { poster } : {}),
      ...(captions?.length ? { captions: Object.freeze(captions) } : {}),
      ...(extension ? { captionMediaRelationshipId: extension } : {}),
    });
  }
  const assets = Object.freeze(Object.fromEntries([...paths].map(part => [part, ast.mediaAssets[part]])));
  return { active, changes: Object.freeze(changes), patches, assets };
}

export function registerPptxGroupMedia(ast, slide, copiedGroup, media) {
  const base = copyPptxMediaSources({
    ...ast, mediaResourceChanges: { [slide.id]: media.changes },
  }, { ...slide, elements: [copiedGroup] });
  const references = { ...base?.references };
  const count = shapes => {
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
