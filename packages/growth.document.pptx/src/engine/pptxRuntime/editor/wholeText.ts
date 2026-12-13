// @ts-nocheck
import { createHash } from 'node:crypto';
import { validateSafePptxHyperlinkTarget } from '../presentation/editorTextTransition.js';
import { validateParagraphs, replaceTextBodyParagraphs, createTextBody } from '../presentation/editorXmlSupport.js';
import { preparePptxTextPictures } from './textPictureAssets.js';
import { editPptxAstTextRange, textMarkupProfile } from './textRange.js';

// Bind relationship identities to the live slide. The original .rels bytes are
// read-only. Newly introduced references are emitted only for surviving runs.
export function planWholeText(ast, slide, input, entries) {
  const profile = textMarkupProfile(ast);
  const part = ast.textBodiesBySlide[slide.id]?.sourcePart ?? slide.partPath;
  const source = ast.importedRelationships?.[part] ?? ast.source.relationshipSets.find(set => set.sourcePart === part)?.relationships ?? [];
  const links = { ...ast.textLinks?.[slide.id] };
  const byId = new Map([...source, ...Object.values(links)].map(link => [link.id, link]));
  let assets = ast.textPictureAssets;
  function linkFor(value) {
    if (!value || typeof value !== 'object' || !['internal', 'external'].includes(value.kind)
      || typeof value.target !== 'string' || !value.target.trim()) throw new TypeError('Invalid PPTX text hyperlink');
    const { target, kind, relationshipId } = value;
    const matches = link => kind === 'external'
      ? link?.type.endsWith('/hyperlink') && link.targetMode === 'External' && link.target === target
      : link?.type.endsWith('/slide') && link.targetMode === 'Internal' && link.resolvedTarget === target;
    if (relationshipId !== undefined || kind === 'internal') {
      if (!matches(byId.get(relationshipId))) throw new Error('PPTX text hyperlink relationship is stale or mismatched');
      return { kind, target, relationshipId };
    }
    validateSafePptxHyperlinkTarget(target);
    const existing = [...byId.values()].find(matches);
    if (existing) return { kind, target, relationshipId: existing.id };
    const stem = 'rIdMokrewLink' + createHash('sha256').update(target).digest('hex').slice(0, 24);
    let id = stem;
    for (let i = 1; byId.has(id); i++) id = stem + '_' + i;
    links[id] = { id, type: profile.relationshipAttributes + '/hyperlink', targetMode: 'External', target };
    byId.set(id, links[id]);
    return { kind, target, relationshipId: id };
  }
  function imageFor(image) {
    const { kind, resourceId, partPath, ...input } = image;
    if (input.relationshipId && input.dataBase64 === undefined) delete input.mimeType;
    const result = preparePptxTextPictures({ ...ast, textPictureAssets: assets }, slide, part, entries,
      { ...input, kind: 'image' }, profile);
    assets = result.assets;
    const { relationshipId } = result.prepared;
    const path = result.relationshipMap.get(relationshipId).resolvedTarget;
    if ((resourceId && path !== resourceId) || (partPath && path !== partPath)) {
      throw new Error('PPTX text image relationship is stale or mismatched');
    }
    return { ...result.prepared, kind, resourceId: path, partPath: path };
  }
  const paragraphs = validateParagraphs(input).map(paragraph => ({
    ...paragraph,
    ...(paragraph.bullet?.kind === 'picture' ? { bullet: imageFor(paragraph.bullet) } : {}),
    runs: paragraph.runs.map(run => ({
      ...run,
      ...(run.hyperlink != null ? { hyperlink: linkFor(run.hyperlink) } : {}),
      ...(run.textPaint?.kind === 'image' ? { textPaint: imageFor(run.textPaint) } : {}),
    })),
  }));
  // Exercise domain constraints (text style, color, point sizes, tab stops) in
  // typed DrawingML syntax without serializing or reading a target package.
  createTextBody(paragraphs, profile);
  const pending = {
    ...ast,
    ...(Object.keys(links).length ? { textLinks: { ...ast.textLinks, [slide.id]: links } } : {}),
    ...(assets !== ast.textPictureAssets ? {
      textPictureAssets: assets,
      resourcePaths: [...new Set([...ast.resourcePaths, ...Object.keys(assets)])].sort(),
      resourceMimeTypes: { ...ast.resourceMimeTypes, ...Object.fromEntries(
        Object.entries(assets).map(([path, asset]) => [path, asset.mimeType])) },
    } : {}),
  };
  return { pending, paragraphs, links, assets };
}

export function replaceDrawingText(ast, slide, command, entries) {
  const { pending, paragraphs } = planWholeText(ast, slide, command.paragraphs, entries);
  const edit = editPptxAstTextRange(pending, command, entries, (body, profile) =>
    replaceTextBodyParagraphs(body, paragraphs, profile));
  if (!edit.changed) return { ...edit, ast };
  return { ...edit, textRelationshipsAdded: pending.textLinks !== ast.textLinks || pending.textPictureAssets !== ast.textPictureAssets };
}
