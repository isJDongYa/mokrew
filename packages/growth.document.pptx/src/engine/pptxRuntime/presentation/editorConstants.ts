// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/editorConstants.mjs
import { pptxInsertableConnectorPresets, pptxInsertableShapePresets } from '@mokrew/document/drawing/pptx-drawing-presets';

export const SLIDE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
export const NOTES_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml';
export const COMMENTS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.comments+xml';
export const COMMENT_AUTHORS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml';
export const LEGACY_COMMENT_PRESENCE_EXTENSION_URI = '{19B8F6BF-5375-455C-9EA6-DF929625EA0E}';
export const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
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
export const BASIC_ENTRANCE_ANIMATIONS = Object.freeze({
  'fly-in': Object.freeze({ presetId: 2, presetClass: 'entr', presetSubtype: 4, effect: 'fly-in' }),
  blinds: Object.freeze({ presetId: 3, presetClass: 'entr', presetSubtype: 5, effect: 'blinds', filter: 'blinds(horizontal)' }),
  box: Object.freeze({ presetId: 4, presetClass: 'entr', presetSubtype: 32, effect: 'box', filter: 'box(out)' }),
  'crawl-in': Object.freeze({ presetId: 7, presetClass: 'entr', presetSubtype: 4, effect: 'crawl-in' }),
  diamond: Object.freeze({ presetId: 8, presetClass: 'entr', presetSubtype: 32, effect: 'diamond', filter: 'diamond(out)' }),
  strips: Object.freeze({ presetId: 18, presetClass: 'entr', presetSubtype: 12, effect: 'strips', filter: 'strips(downRight)' }),
  wheel: Object.freeze({ presetId: 21, presetClass: 'entr', presetSubtype: 4, effect: 'wheel', filter: 'wheel(4)' }),
  wipe: Object.freeze({ presetId: 22, presetClass: 'entr', presetSubtype: 4, effect: 'wipe', filter: 'wipe(up)' }),
  appear: Object.freeze({ presetId: 1, presetClass: 'entr', effect: 'appear' }),
  fade: Object.freeze({ presetId: 10, presetClass: 'entr', effect: 'fade' }),
});
export const PPTX_EDITABLE_ANIMATIONS = Object.freeze({
  ...BASIC_ENTRANCE_ANIMATIONS,
  'change-fill-color': Object.freeze({ presetId: 1, presetClass: 'emph', effect: 'color' }),
  'fade-out': Object.freeze({ presetId: 10, presetClass: 'exit', effect: 'fade' }),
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
export const MEDIA_EXTENSION_URI = '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}';
export const MEDIA_RELATIONSHIP_TYPE = 'http://schemas.microsoft.com/office/2007/relationships/media';

