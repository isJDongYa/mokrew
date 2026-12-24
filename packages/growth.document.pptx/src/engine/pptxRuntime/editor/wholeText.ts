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
import type { TextBullet, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxTextLinks } from './textHyperlinks.js';
import { validateParagraphs, replaceTextBodyParagraphs, createTextBody } from '../presentation/editorXmlSupport.js';
import { preparePptxTextPictures } from './textPictureAssets.js';
import { editPptxAstTextRange, textMarkupProfile } from './textRange.js';

// Bind relationship identities to the live slide. The original .rels bytes are
// read-only. Newly introduced references are emitted only for surviving runs.
export function planWholeText(ast: PresentationSnapshot, slide: PresentationSlide, input: PresentationEdit['paragraphs'], entries: OoxmlArchiveEntries | undefined) {
  const profile = textMarkupProfile(ast);
  const part = ast.textBodiesBySlide[slide.id]?.sourcePart ?? slide.partPath;
  const { linkFor, links } = pptxTextLinks(ast, slide, part, profile);
  const { textPictureAssets, ...source } = ast;
  let assets = textPictureAssets;
  function imageFor<K extends string>(image: TextBullet & {kind: K}) {
    const { kind, resourceId, partPath, ...input } = image;
    if (input.relationshipId && input.dataBase64 === undefined) delete input.mimeType;
    const result = preparePptxTextPictures({ ...source, ...optionalField('textPictureAssets', assets) }, slide, part, entries,
      { ...input, kind: 'image' }, profile);
    assets = result.assets;
    if (result.prepared?.kind !== 'image' || !result.prepared.relationshipId) throw new Error('Missing PPTX text image relationship');
    const { relationshipId } = result.prepared;
    const path = result.relationshipMap.get(relationshipId)?.resolvedTarget;
    if ((resourceId && path !== resourceId) || (partPath && path !== partPath)) {
      throw new Error('PPTX text image relationship is stale or mismatched');
    }
    return omitUndefined({ ...result.prepared, kind, resourceId: path, partPath: path });
  }
  const paragraphs = validateParagraphs(input).map(paragraph => ({
    ...paragraph,
    ...(paragraph.bullet?.kind === 'picture' ? { bullet: imageFor(paragraph.bullet) } : {}),
    runs: paragraph.runs.map((run) => ({
      ...run,
      ...(run.hyperlink != null ? { hyperlink: linkFor(run.hyperlink) } : {}),
      ...(run.hyperlink?.kind === 'internal' && run.action == null ? { action: 'ppaction://hlinksldjump' } : {}),
      ...(run.textPaint?.kind === 'image' ? { textPaint: imageFor(run.textPaint) } : {}),
    })),
  }));
  // Exercise domain constraints (text style, color, point sizes, tab stops) in
  // typed DrawingML syntax without serializing or reading a target package.
  const syntax = createTextBody(paragraphs, profile);
  const pending = {
    ...ast,
    ...(Object.keys(links).length ? { textLinks: { ...ast.textLinks, [slide.id]: links } } : {}),
    ...(assets && assets !== ast.textPictureAssets ? {
      textPictureAssets: assets,
      resourcePaths: [...new Set([...ast.resourcePaths, ...Object.keys(assets)])].sort(),
      resourceMimeTypes: { ...ast.resourceMimeTypes, ...Object.fromEntries(
        Object.entries(assets).map(([path, asset]) => [path, asset.mimeType])) },
    } : {}),
  };
  return { pending, paragraphs, links, assets, syntax };
}

export function replaceDrawingText(ast: PresentationSnapshot, slide: PresentationSlide, command: PresentationEdit, entries: OoxmlArchiveEntries | undefined) {
  if (command.paragraphSlice) {
    const { start, end, expectedCount, number } = command.paragraphSlice;
    if (command.paragraphs !== undefined || ![start, end, expectedCount].every(Number.isSafeInteger)
      || start < 0 || end <= start || end > expectedCount) throw new RangeError('Invalid PPTX paragraph slice');
    // Keep the original syntax of each retained paragraph, including local
    // list overrides, soft breaks, run formatting and link relationships.
    return editPptxAstTextRange(ast, command, entries, (body, profile) => {
      const named = (node: OoxmlXmlNode, name: string): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === name && node.name.namespaceUri === profile.drawingml;
      const paragraphs = body.children.filter((n) => named(n, 'p'));
      if (paragraphs.length !== expectedCount) throw new Error('PPTX paragraph count changed');
      if (number !== undefined) {
        const properties = paragraphs[start]?.children.find((n) => named(n, 'pPr'));
        const marker = properties?.children.find((n) => named(n, 'buAutoNum'));
        if (!marker || !Number.isSafeInteger(number) || number < 1 || number > 32767) throw new Error('Cannot preserve automatic list numbering');
        setOoxmlAttribute(marker, ooxmlName('', 'startAt', ''), String(number));
      }
      const keep = new Set(paragraphs.slice(start, end));
      body.children = body.children.filter((n) => !named(n, 'p') || keep.has(n));
    });
  }
  const { pending, paragraphs } = planWholeText(ast, slide, command.paragraphs, entries);
  const edit = editPptxAstTextRange(pending, command, entries, (body, profile) =>
    replaceTextBodyParagraphs(body, paragraphs, profile));
  if (!edit) return;
  if (!edit.changed) return { ...edit, ast };
  return { ...edit, textRelationshipsAdded: pending.textLinks !== ast.textLinks || pending.textPictureAssets !== ast.textPictureAssets };
}
