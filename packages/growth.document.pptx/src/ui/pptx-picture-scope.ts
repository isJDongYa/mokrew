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
import { element, field } from '@mokrew/workbench/ui/elements';
import { object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { canExportPictures, canProcessPictures } from './pptx-picture-batch.js';
import { slideTargets } from './slide-canvas-controls.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type LocatedPicture = Fields & { sourceSlideId: string; sourcePage: number };

export function picturePositions(pictures: readonly Fields[]) {
  return pictures.map(shape => ({ slideId: stringValue(shape.sourceSlideId), shapeId: stringValue(shape.id) }));
}

export function pictureScope(app: Workbench, container: HTMLElement, slides: Fields[], slideId: string,
    selected: Fields[], operation: 'export' | 'convert' | 'edit' | 'turn') {
  const t = (zh: string, en: string) => officeLabel(app, [zh,en]);
  const caption = t('处理范围','Picture range');
  const select = element('select');
  select.setAttribute('aria-label',caption);
  container.append(field(caption,select));
  const available = (shape: Fields) => {
    if (operation === 'export') return canExportPictures([shape]);
    if (!canProcessPictures([shape])) return false;
    if (operation === 'convert') return true;
    const locks = object(shape.locks), sources = object(shape.pictureSources);
    return !locks.noSelect && !locks.noCrop && !(operation === 'turn' && locks.noRot)
      && !sources.link && !sources.vectorLink && !sources.original && !sources.vector;
  };
  const deck = slides.flatMap((slide,i) => slideTargets(records(slide.elements))
    .filter(({shape}) => shape.type === 'image')
    .map(({shape}) => ({ ...shape, sourceSlideId: stringValue(slide.id), sourcePage: i+1 })));
  const page = deck.filter(shape => shape.sourceSlideId === slideId);
  const groups = new Map<string,LocatedPicture[]>();
  function group(value:string, label:string, pictures:LocatedPicture[]) {
    const items = pictures.filter(available);
    const skip = pictures.length-items.length;
    const note = skip ? t('，跳过 '+skip+' 张不支持的图片',', '+skip+' unavailable') : '';
    const choice = new Option(label+' ('+items.length+note+')',value);
    choice.disabled = !items.length;
    select.add(choice);
    groups.set(value,items);
  }
  group('selected', t('所选图片','Selected pictures'), selected.map(shape => ({
    ...shape, sourceSlideId:slideId, sourcePage:slides.findIndex(slide => slide.id === slideId)+1,
  })));
  group('slide', t('本页图片','This slide'),page);
  group('deck', t('整份演示文稿','Entire presentation'),deck);
  return { select, pictures: () => groups.get(select.value) ?? [] };
}
