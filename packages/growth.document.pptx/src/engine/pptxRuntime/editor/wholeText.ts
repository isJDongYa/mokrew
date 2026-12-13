// @ts-nocheck
import { pptxTextLinks } from './textHyperlinks.js';
import { validateParagraphs, replaceTextBodyParagraphs, createTextBody } from '../presentation/editorXmlSupport.js';
import { preparePptxTextPictures } from './textPictureAssets.js';
import { editPptxAstTextRange, textMarkupProfile } from './textRange.js';

// Bind relationship identities to the live slide. The original .rels bytes are
// read-only. Newly introduced references are emitted only for surviving runs.
export function planWholeText(ast, slide, input, entries) {
  const profile = textMarkupProfile(ast);
  const part = ast.textBodiesBySlide[slide.id]?.sourcePart ?? slide.partPath;
  const { linkFor, links } = pptxTextLinks(ast, slide, part, profile);
  let assets = ast.textPictureAssets;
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
