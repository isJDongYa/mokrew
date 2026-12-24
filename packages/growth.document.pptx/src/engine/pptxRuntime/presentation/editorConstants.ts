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
import { pptxInsertableConnectorPresets, pptxInsertableShapePresets } from '@mokrew/pptx-shared/pptx-drawing-presets';

import { pptxEffectPresets,pptxNumberEffect } from '@mokrew/pptx-shared/pptx-timeline';

export const SLIDE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
export const NOTES_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml';
export const COMMENTS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.comments+xml';
export const COMMENT_AUTHORS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml';
export const LEGACY_COMMENT_PRESENCE_EXTENSION_URI = '{19B8F6BF-5375-455C-9EA6-DF929625EA0E}';
export const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
export function isPptxImageMimeType(value: unknown): value is keyof typeof IMAGE_FORMATS {
  return typeof value === 'string' && Object.hasOwn(IMAGE_FORMATS, value);
}

export const IMAGE_FORMATS = Object.freeze({
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
});
export const VIDEO_FORMATS = Object.freeze({
  'video/mp4': 'mp4',
  'video/webm': 'webm',
  'video/ogg': 'ogv',
});
export const AUDIO_FORMATS = Object.freeze({
  'audio/mpeg': 'mp3',
  'audio/mp4': 'm4a',
  'audio/wav': 'wav',
  'audio/ogg': 'oga',
});
export const PPTX_MEDIA_TRACK_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/04/relationships/track';
export const PPTX_MEDIA_TRACK_EXTENSION = '{3AFAAA56-56D3-431D-BCD4-E75A35582382}';
export const SLIDE_SIZE_TYPES = new Set([
  '35mm', 'A3', 'A4', 'B4ISO', 'B4JIS', 'B5ISO', 'B5JIS', 'banner', 'custom',
  'hagakiCard', 'ledger', 'letter', 'overhead', 'screen16x10', 'screen16x9', 'screen4x3',
]);
export const CATEGORY_VALUE_CHARTS = new Set([
  'areaChart', 'area3DChart', 'barChart', 'bar3DChart', 'doughnutChart', 'lineChart',
  'line3DChart', 'ofPieChart', 'pieChart', 'pie3DChart', 'radarChart', 'stockChart',
  'surfaceChart', 'surface3DChart',
]);
export const INSERTABLE_PRESET_SHAPES = new Set(pptxInsertableShapePresets);
export const INSERTABLE_CONNECTOR_PRESETS = new Set(pptxInsertableConnectorPresets);
const nativeAnimations=Object.fromEntries(pptxEffectPresets.map(item=>[item.key,Object.freeze({
  ...item,effect:item.colorAttribute?'color':item.key,
})]));
export const BASIC_ENTRANCE_ANIMATIONS = Object.freeze(Object.fromEntries(
  Object.entries(nativeAnimations).filter(([,item])=>item.presetClass==='entr')));
export type PptxAnimationDefinition = Pick<(typeof pptxEffectPresets)[number],
  'presetId' | 'presetSubtype' | 'filter' | 'tracks' | 'textOnly' | 'colorAttribute' | 'style' | 'tint'> & {
  readonly effect: string;
  readonly presetClass: string;
};
export const PPTX_EDITABLE_ANIMATIONS: Readonly<Record<string, PptxAnimationDefinition>> = Object.freeze({
  ...nativeAnimations,
  'count-up': Object.freeze({...pptxNumberEffect,effect:'count-up'}),
  'motion-path': Object.freeze({ presetId: 1, presetClass: 'path', effect: 'path' }),
});
export const ANIMATION_TRIGGER_NODE_TYPES = Object.freeze({
  onClick: 'clickEffect',
  withPrevious: 'withEffect',
  afterPrevious: 'afterEffect',
  shapeClick: 'clickEffect',
  mediaBookmark: 'clickEffect',
});
export const SAFE_PPTX_TEXT_ACTIONS = new Set([
  'ppaction://hlinkshowjump?jump=nextslide',
  'ppaction://hlinkshowjump?jump=previousslide',
  'ppaction://hlinkshowjump?jump=firstslide',
  'ppaction://hlinkshowjump?jump=lastslide',
  'ppaction://hlinkshowjump?jump=endshow',
  'ppaction://hlinksldjump',
]);
export { PPTX_RELATIVE_SHAPE_ACTIONS } from '../ast/drawingAction.js';
export const SECTION_EXTENSION_URI = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}';
export const MEDIA_NARRATION_URI = '{42D2F446-02D8-4167-A562-619A0277C38B}';
export const MEDIA_EXTENSION_URI = '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}';
export const MEDIA_RELATIONSHIP_TYPE = 'http://schemas.microsoft.com/office/2007/relationships/media';

