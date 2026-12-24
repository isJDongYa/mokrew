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
import { optionalField } from '@mokrew/contracts/field-values';
import type { Presentation, Shape, Slide } from './agentView.js';
type ActionOwner = Pick<import('../presentation/drawingModel.js').PresentationRun, 'hyperlink' | 'clickAction' | 'hoverAction'>;
type ActionShape = Pick<Shape, 'id' | 'textBody' | 'rows'> & {
  readonly children?: readonly ActionShape[];
  readonly clickAction?: Shape['clickAction'];
  readonly hoverAction?: Shape['hoverAction'];
};
type ActionSlide = Pick<Slide, 'id' | 'partPath' | 'notes'> & {
  readonly elements: readonly ActionShape[];
  readonly inheritedElements?: readonly ActionShape[];
  readonly comments?: { readonly length: number };
  readonly modernComments?: { readonly length: number };
};
type ActionPresentation = Pick<Presentation, 'showProperties' | 'sections' | 'customShows'> & {
  readonly slides: readonly ActionSlide[];
};

type Impact = Readonly<{
  source: 'section' | 'customShow' | 'range' | 'notes' | 'comments' | 'action' | 'presentation';
  result: 'remove' | 'adjust' | 'blocked';
  id: string;
  count?: number;
  shapeId?: string;
  cellId?: string;
  paragraph?: number;
  run?: number;
  trigger?: 'click' | 'hover';
  reason?: string;
}>;

// A page number refers to an ordinal, whereas native slide hyperlinks use
// part identity. Never let a numeric jump silently follow the successor.
export function pptxSlideRemoval(presentation: ActionPresentation, target: ActionSlide) {
  const impacts: Impact[] = [];
  const page = presentation.slides.indexOf(target) + 1;
  if (!page) throw new Error('Unknown PPTX slide');
  if (presentation.slides.length === 1) impacts.push({source:'presentation', id:target.id,
    result:'blocked', reason:'The presentation must retain at least one slide'});
  for (const section of presentation.sections ?? []) {
    if (section.slideIds.includes(target.id)) impacts.push({source:'section', id:section.id, result:'remove'});
  }
  for (const show of presentation.customShows ?? []) {
    const count = show.slideIds.filter(id => id === target.id).length;
    if (count) impacts.push({source:'customShow', id:show.id, count, ...(count === show.slideIds.length
      ? {result:'blocked', reason:'Update or delete the empty custom show first'} : {result:'remove'})});
  }
  if (target.notes?.partPath || target.notes?.text) impacts.push({source:'notes', id:target.id, result:'remove'});
  const count = (target.comments?.length ?? 0) + (target.modernComments?.length ?? 0);
  if (count) impacts.push({source:'comments', id:target.id, count, result:'remove'});
  const selection = presentation.showProperties?.selection;
  let range: {kind:'range'; start:number; end:number} | undefined;
  if (selection?.kind === 'range') {
    const start = Number(selection.start), end = Number(selection.end);
    if (page <= end) {
      if (page === start && start === end) impacts.push({source:'range', id:target.id, result:'blocked',
        reason:'Select another playback range first'});
      else {
        range = Object.freeze({kind:'range', start:start - Number(page < start), end:end - 1});
        impacts.push({source:'range', id:target.id, result:'adjust'});
      }
    }
  }
  for (const slide of presentation.slides) {
    if (slide.id === target.id) continue;
    function visit(shapes: readonly ActionShape[]) {
      for (const shape of shapes) {
        const inspect = (owner: ActionOwner | ActionShape, cellId?: string, paragraph?: number, run?: number) => {
          for (const trigger of ['click','hover'] as const) {
            const action = trigger === 'click' ? owner.clickAction ?? ('hyperlink' in owner ? owner.hyperlink : undefined) : owner.hoverAction;
            if (!action || typeof action !== 'object') continue;
            const setting = 'actionSetting' in action && action.actionSetting;
            const numeric = setting && typeof setting === 'object' && 'kind' in setting && setting.kind === 'slideNumber'
              && 'slideNumber' in setting && typeof setting.slideNumber === 'number' && setting.slideNumber >= page;
            const incoming = 'kind' in action && (action.kind === 'slide' || action.kind === 'internal')
              && ('targetSlideId' in action && action.targetSlideId
                ? action.targetSlideId === target.id : 'target' in action && action.target === target.partPath);
            if (!numeric && !incoming) continue;
            impacts.push({source:'action', result:'blocked', id:slide.id, shapeId:shape.id, trigger,
              ...(cellId !== undefined ? {cellId} : {}), ...(paragraph !== undefined ? {paragraph, ...optionalField('run', run)} : {}),
              reason:numeric ? 'Page-number jump would change destination' : 'Clear or retarget the incoming slide action first'});
          }
        };
        const text = (body: Shape['textBody'], cellId?: string) => body?.paragraphs.forEach((p, i) =>
          p.runs?.forEach((r, j) => inspect(r, cellId, i, j)));
        inspect(shape);
        text(shape.textBody);
        for (const row of shape.rows ?? []) for (const cell of row.cells) text(cell.textBody, cell.id);
        if (shape.children) visit(shape.children);
      }
    }
    visit(slide.elements);
    if (slide.inheritedElements) visit(slide.inheritedElements);
  }
  const blocked = impacts.filter(item => item.result === 'blocked');
  return {allowed:!blocked.length, impacts, blocked, range};
}
