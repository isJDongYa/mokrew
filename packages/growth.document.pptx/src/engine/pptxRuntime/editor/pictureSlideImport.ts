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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { addPptxAstSlide } from '../ast/slideLifecycle.js';
import type { PresentationSnapshot, PresentationEdit } from '../presentationTypes.js';
import { editPptxAstPictureSources } from './pictureSources.js';

type Asset = { name:string; mimeType:string; dataBase64:string };
type Command = Pick<PresentationEdit, 'kind'|'slideId'|'images'>;
const maxImages = 16;
const maxPayload = 80 * 1024 * 1024;
const mimeTypes = new Set(['image/png','image/jpeg','image/gif']);

function validateAsset(image: Asset): void {
  if (!image || typeof image.name !== 'string' || !image.name.trim() || image.name.length > 200 ||
    /[\x00-\x1f\x7f]/u.test(image.name) || !mimeTypes.has(image.mimeType) ||
    typeof image.dataBase64 !== 'string' || !image.dataBase64.length) {
    throw new TypeError('Send a named JPEG, PNG, or GIF for each new slide');
  }
}

export function importPptxPictureSlides(ast: PresentationSnapshot, command: Command, sourceEntries: ReadonlyMap<string, Uint8Array>) {
  const images = command.images ?? [];
  if (!isList(command.images) || !images.length || images.length > maxImages) throw new RangeError('Select 1 to 16 pictures');
  images.forEach(validateAsset);
  if (images.reduce((size,image) => size + image.dataBase64.length,0) > maxPayload) {
    throw new RangeError('The selected pictures exceed the presentation import limit');
  }
  const at = ast.presentation.slides.findIndex((slide: { id: string }) => slide.id === command.slideId);
  if (at < 0) throw new Error('Choose an existing slide after which to insert pictures');
  const { width,height } = ast.presentation.slideSize;
  const layout = ast.presentation.layouts.find((candidate: { type?:string }) => candidate.type === 'blank');
  const bounds = { x:0,y:0,width,height };
  let current = ast;
  const steps = images.flatMap(({ name, mimeType, dataBase64 }, index) => {
    const slide = addPptxAstSlide(current, { kind: 'presentation.addSlide', position: at + 1 + index, name, ...optionalField('layoutPartPath', layout?.partPath) });
    const picture = editPptxAstPictureSources(slide.ast, { kind: 'presentation.addImage', slideId: slide.inverse.slideId,
      name, mimeType, dataBase64, bounds, fitImage: true }, sourceEntries);
    if (!picture) throw new Error('PPTX picture insertion did not create a drawing');
    current = picture.ast;
    return [slide, picture];
  });
  return Object.freeze({ ast: current, changed: true, reportChangedParts: true,
    changedNodeIds: Object.freeze([...new Set(steps.flatMap(step => step.changedNodeIds))]),
    structuralChanges: Object.freeze(steps.flatMap(step => [...step.structuralChanges])),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}
