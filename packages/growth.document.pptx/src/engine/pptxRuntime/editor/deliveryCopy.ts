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
import { planFixedText, verifyFixedText, type Draft, type MeasureBoxes } from './fixedTextCopy.js';
import { planConventionalPaths } from '../ast/conventionalPaths.js';
import { deliveryChoices as choices, type DeliveryPolicy } from '../ast/deliveryCopy.js';
import { pptxDependencyUsage } from '../ast/dependencies.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { decodePptxStaticPicture, encodePptxPicture, pptxPictureCanvas } from '../presentation/pictureRaster.js';
import { applyPptxTransaction } from './transaction.js';

import type { PresentationDrawing, PresentationEdit } from '../presentationTypes.js';
type Picture = { slideId: string; shapeId: string; source?: string; mime?: string; crop: NonNullable<PresentationDrawing['crop']>; shared: boolean };

export function planDeliveryCopy(draft: Draft, snapshot: string, selection: unknown, measure: MeasureBoxes, signal?: AbortSignal) {
  if (!isList(selection) || !selection.length || selection.some(k => !choices.some(choice => choice === k))
    || new Set(selection).size !== selection.length) throw new TypeError('请选择交付副本的处理范围。');
  const { presentation: deck, source } = draft.ast;
  const paths = selection.includes('conventionalPaths') ? planConventionalPaths(source, deck.slides) : undefined;
  const include = (choice:typeof choices[number]) => selection.includes(choice);
  const policy: DeliveryPolicy = Object.freeze({
    comments:include('comments'), notes:include('notes'), hiddenSlides:include('hiddenSlides'),
    personalProperties:include('personalProperties'), croppedImages:include('croppedImages'),
    externalLinks:include('externalLinks'), conventionalPaths:include('conventionalPaths'), fixedText:include('fixedText'),
    ...(paths ? { pathChanges: paths.moves } : {}),
  });
  const blockers: string[] = paths?.blockers ?? [];
  const pictures: Picture[] = [];
  const uses = new Map<string | undefined, number>();
  const usage = pptxDependencyUsage(deck);
  let comments = 0, notes = 0, externalLinks = usage.hyperlinks.size;
  const hiddenSlides: string[] = [];
  for (const slide of deck.slides) {
    if (slide.hidden) hiddenSlides.push(slide.id);
    if (policy.hiddenSlides && slide.hidden) continue;
    comments += slide.comments.length + slide.modernComments.reduce((n, c) => n + 1 + c.replies.length, 0);
    if (slide.notes?.partPath || slide.notes?.text) notes++;
    const visit = (shapes: readonly PresentationDrawing[]) => {
      for (const shape of shapes) {
        if (shape.children) visit(shape.children);
        if (shape.type !== 'image') continue;
        if (shape.resourceId) uses.set(shape.resourceId, (uses.get(shape.resourceId) ?? 0) + 1);
        if (!shape.crop || !Object.values(shape.crop).some(Number)) continue;
        const sources = shape.pictureSources;
        if (policy.croppedImages && (shape.locks?.noCrop || shape.locks?.noSelect || sources?.original || sources?.vector ||
          sources?.link || sources?.vectorLink || !sources?.embedded || !shape.resourceId || !shape.mimeType || !['image/png', 'image/jpeg'].includes(shape.mimeType) ||
          shape.fillMode === 'tile' || Object.values(shape.crop).some(v => Number(v) < 0))) {
          blockers.push('无法安全裁去原图区域 ' + slide.id + '/' + shape.id);
        }
        pictures.push({ slideId: slide.id, shapeId: shape.id, ...optionalField('source', shape.resourceId), ...optionalField('mime', shape.mimeType),
          crop: shape.crop, shared: false });
      }
    };
    visit(slide.elements);
  }
  const croppedCounts = new Map<string | undefined, number>();
  for (const item of pictures) croppedCounts.set(item.source, (croppedCounts.get(item.source) ?? 0) + 1);
  for (const item of pictures) item.shared = uses.get(item.source) !== croppedCounts.get(item.source);
  for (const set of source.relationshipSets) for (const rel of set.relationships) {
    if (rel.targetMode !== 'External' || rel.type.endsWith('/hyperlink') && usage.hyperlinks.has(rel.target)) continue;
    externalLinks++;
    if (policy.externalLinks && !rel.type.endsWith('/hyperlink')) blockers.push('存在需替代内容的外部资源 ' + set.sourcePart + '/' + rel.id);
  }
  if (policy.hiddenSlides && hiddenSlides.length === deck.slides.length) blockers.push('至少需要保留一页。');
  if (policy.croppedImages && pictures.length > 64) blockers.push('裁剪对象超过单份副本的处理上限。');
  const fixed = policy.fixedText ? planFixedText(draft,snapshot,measure,policy.hiddenSlides,signal) : undefined;
  if (fixed) blockers.push(...fixed.blockers);
  const properties = deck.package.properties;
  const personalProperties = ['creator','lastModifiedBy','lastPrinted'].filter(k=>properties.core?.[k] !== undefined)
    .concat(['Company','Manager','HyperlinkBase'].filter(k=>properties.extended?.[k] !== undefined));
  const impact = {
    ...(fixed ? {fixedText:fixed.changes.map(c=>'P'+c.page+' / '+c.shapeId+' → '+[...new Set(c.sizes)].join(', ')+' pt')} : {}),
    comments, notes, hiddenSlides, personalProperties, externalLinks, croppedImages: pictures.length,
    ...(paths ? { conventionalPaths: paths.moves.map(move => move.from + " → " + move.to) } : {}),
    retainedSharedPictures: [...new Set(pictures.filter(p=>p.shared).map(p=>p.source))] };
  const confirmation = sha256Hex(JSON.stringify({ snapshot, policy, impact, measured:fixed?.changes }));
  return { policy, pictures, fixed, preview: { snapshot, confirmation, impact, blockers, revision: draft.revision } };
}

// Build an isolated candidate with the same locked-target and relationship
// checks as a human edit. Only the explicit export path can enter this step.
export function prepareDeliveryCopy(draft: Draft, plan: ReturnType<typeof planDeliveryCopy>, measure: MeasureBoxes, signal?: AbortSignal) {
  const { policy, pictures, preview } = plan;
  if (preview.blockers.length) throw new Error(preview.blockers.join('、'));
  const commands: PresentationEdit[] = [...(plan.fixed?.commands ?? [])];
  if (policy.hiddenSlides) for (const slideId of preview.impact.hiddenSlides) commands.push({ kind: 'presentation.deleteSlide', slideId });
  let budget = 64 * 1024 * 1024;
  if (policy.croppedImages) for (const { slideId, shapeId, source, mime, crop } of pictures) {
    signal?.throwIfAborted();
    if (!source || !mime) throw new Error('Missing PPTX picture source');
    const bytes = readPptxResourceBytes(draft.ast, draft.sourceEntries, source);
    if (!bytes) throw new Error('缺少图片 ' + source);
    const image = decodePptxStaticPicture(bytes, mime);
    const left = Math.ceil(image.width * crop.left / 100), top = Math.ceil(image.height * crop.top / 100);
    const width = Math.floor(image.width * (1 - crop.right / 100)) - left;
    const height = Math.floor(image.height * (1 - crop.bottom / 100)) - top;
    if (width <= 0 || height <= 0) throw new Error('裁剪后没有可用像素。');
    const surface = pptxPictureCanvas(width, height);
    surface.drawImage(image, left, top, width, height, 0, 0, width, height);
    const content = encodePptxPicture(surface, 'image/png');
    budget -= content.length;
    if (budget < 0) throw new RangeError('裁剪后的图片超出交付副本预算。');
    commands.push({ kind: 'presentation.replaceImage', slideId, shapeId, name: 'crop.png', mimeType: 'image/png', dataBase64: content.toString('base64') },
      { kind: 'presentation.setImageCrop', slideId, shapeId, crop: { left: 0, top: 0, right: 0, bottom: 0 } });
  }
  const candidate = commands.length ? applyPptxTransaction(draft, { kind: 'document.batch', commands }, { ...optionalField('signal', signal) }, draft.revision) : draft;
  if (plan.fixed) verifyFixedText(candidate,plan.fixed.changes,preview.snapshot,measure,signal);
  return { ...candidate, ast: Object.freeze({ ...candidate.ast, deliveryCopy: policy }) };
}
