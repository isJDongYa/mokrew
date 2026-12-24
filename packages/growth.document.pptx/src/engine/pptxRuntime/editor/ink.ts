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
import type { PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { posix } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { projectInkMl } from '@mokrew/document/opc/ooxml/ink-ml';
import { createPptxInkSyntax, PPTX_INK_MIME } from '../ast/ink.js';
import { allocatePptxSlideShapeId } from '../ast/nodeIdentity.js';
import { preparePptxPictureInput } from '../ast/pictureCreation.js';
import { validateBounds } from '../presentation/editorXmlSupport.js';

export function addPptxAstInk(ast: PresentationSnapshot, command: PresentationEdit) {
  const slide = ast.presentation.slides.find(({ id }: { id: string }) => id === command.slideId);
  if (!slide) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const bounds = validateBounds(command.bounds);
  const ink = createPptxInkSyntax(command.points, command.color, command.width, bounds, command.highlighter === true, command.transparency);
  if (typeof command.previewBase64 !== 'string') throw new TypeError('Missing PPTX ink preview');
  const thumbnail = preparePptxPictureInput({ mimeType: 'image/png', dataBase64: command.previewBase64 });
  const id = allocatePptxSlideShapeId(ast, slide, command.shapeId);
  const folder = posix.dirname(ast.presentation.partPath);
  const key = `${slide.id}-${id}`;
  const assetIds = new Set([
    ...ast.source.relationshipSets.flatMap(({ relationships }) => relationships.map(relation => relation.id)),
    ...(ast.shapeStructureEdits ?? []).filter(edit => edit.kind === 'insertInk')
      .flatMap((edit) => [edit.source.relationshipId, edit.thumbnail.relationshipId]),
  ]);
  const assets = new Set([
    ...ast.source.parts.map(({ partPath }) => partPath), ...ast.resourcePaths, ...Object.keys(ast.importedSlideAssets ?? {}),
  ]);
  for (const edit of ast.shapeStructureEdits) {
    if (edit.kind !== 'insertInk') continue;
    assets.add(edit.source.partPath);
    assets.add(edit.thumbnail.partPath);
  }
  const source = Object.freeze({
    partPath: allocate(posix.join(folder, 'ink', `mokrew-ink-${key}`), '.xml', assets),
    relationshipId: allocate(`rIdMokrewInk${slide.id}_${id}Source`, '', assetIds),
    mimeType: PPTX_INK_MIME, syntax: ink,
  });
  const preview = Object.freeze({
    partPath: allocate(posix.join(folder, 'media', `mokrew-ink-${key}`), '.png', assets),
    relationshipId: allocate(`rIdMokrewInk${slide.id}_${id}Preview`, '', assetIds),
    mimeType: thumbnail.mimeType, dataBase64: command.previewBase64,
  });
  const parentNodeId = `pptx:slide:${slide.id}`;
  const nodeId = `pptx:shape:${slide.id}:${id}`;
  const drawing = Object.freeze({
    type: 'ink', id, bounds, name: 'Ink', description: 'Ink stroke', relationshipId: source.relationshipId, partPath: source.partPath,
    ink: Object.freeze(projectInkMl(ink, source.partPath)), meta: createNodeMeta({ nodeId, dirtyState: 'created' }),
  });
  const changedNodeIds = Object.freeze([parentNodeId, nodeId]);
  const insertion = Object.freeze({ kind: 'insertInk', slideId: slide.id, shapeId: id, bounds, source, thumbnail: preview });
  const touched = Object.freeze({ ...slide, elements: Object.freeze([...slide.elements, drawing]),
    directElements: Object.freeze([...(slide.directElements ?? slide.elements), drawing]),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }) });
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta, presentation: Object.freeze({
        ...ast.presentation, meta, slides: Object.freeze(ast.presentation.slides.map((item: PresentationSlide) => item === slide ? touched : item)),
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, insertion]),
    }),
    changed: true, changedNodeIds, reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze({ kind: 'insert', nodeId, parentNodeId, position: slide.elements.length })]),
    inverse: Object.freeze({ kind: 'presentation.eraseInk', slideId: slide.id, shapeId: id }),
  });
}

function allocate(stem: string, extension: string, occupied: Set<string>) {
  let candidate = stem + extension;
  let suffix = 1;
  while (occupied.has(candidate)) candidate = stem + '-' + suffix++ + extension;
  return candidate;
}
