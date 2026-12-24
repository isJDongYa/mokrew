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
import { itemAt } from '@mokrew/contracts/field-values';
import { pictureCarousel, type PictureCarouselOptions } from '@mokrew/pptx-shared/pptx-picture-effects';
import { resolvePptxPictureSelection } from '../ast/pictureBatch.js';

type Snapshot = Parameters<typeof resolvePptxPictureSelection>[0] & {
  readonly presentation: { readonly slideSize?: {readonly width:number;readonly height:number} };
};
type Edit = {slideId: string; shapeId: string} & (
  | {kind: 'presentation.duplicateShape'}
  | {kind: 'presentation.setShapeTransform'; bounds: NonNullable<import('../presentationTypes.js').PresentationDrawing['bounds']>}
  | {kind: 'presentation.reorderShape'; position: number}
  | {kind: 'presentation.addAnimation'; preset: 'motion-path'; motionPath: string; durationMs: number; repeatTimes: number;
    trigger: PictureCarouselOptions['trigger'] | 'withPrevious'}
);

// Reserve identities using the regular copy planner. Native ids can be sparse or
// retired, so the UI must never guess the identities of generated pictures.
export function applyPptxPictureCarousel(ast:Snapshot,
  command:PictureCarouselOptions & {slideId:string;shapeIds:readonly string[]}, edit:(command:Edit)=>Snapshot) {
  const {slideId, durationMs, repeatTimes, trigger} = command;
  const pictures = resolvePptxPictureSelection(ast,command);
  const page = ast.presentation.slides.find(slide=>slide.id===slideId);
  if (!page || !ast.presentation.slideSize || pictures.some(p=>!page.elements.includes(p) || p.locks?.noSelect
    || p.locks?.noMove || p.locks?.noResize)) throw new Error('Select unlocked pictures outside groups');
  const cards = pictureCarousel(ast.presentation.slideSize,pictures,command);
  const ids = pictures.map(p=>p.id);
  const drawings = () => {
    const current = ast.presentation.slides.find(slide => slide.id === slideId);
    if (!current) throw new Error('PPTX carousel slide was not found');
    return current.elements;
  };
  for (let i=ids.length;i<cards.length;i++) {
    const previous = new Set(drawings().map(el=>el.id));
    ast = edit({kind:'presentation.duplicateShape',slideId,shapeId:itemAt(pictures, i%pictures.length).id});
    const copy = drawings().filter(el=>!previous.has(el.id));
    if (copy.length!==1 || itemAt(copy, 0).type!=='image') throw new Error('PPTX picture copy failed');
    ids.push(itemAt(copy, 0).id);
  }
  for (const [i,card] of cards.entries()) {
    const shapeId = itemAt(ids, card.index);
    ast = edit({kind:'presentation.setShapeTransform',slideId,shapeId,bounds:card.bounds});
    const elements = drawings();
    if (elements.at(-1)?.id!==shapeId) edit({kind:'presentation.reorderShape',slideId,shapeId,position:elements.length-1});
    ast = edit({kind:'presentation.addAnimation',slideId,shapeId,preset:'motion-path',motionPath:card.motionPath,
      durationMs, repeatTimes, trigger:i===0 ? trigger : 'withPrevious'});
  }
}
