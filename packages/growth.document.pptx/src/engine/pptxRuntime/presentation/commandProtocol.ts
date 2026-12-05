// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/commandProtocol.mjs
import { applyPptxPictureShapeEffectEdit } from './pictureShapeEffects.js';
import { applyPptxAddInkEdit, applyPptxEraseInkEdit } from './slideInk.js';
import { pptxChartAppearanceCommands } from './chartAppearance.js';
import {
  applyPptxAddTextShapeEdit,
  applyPptxAddShapeEdit,
  applyPptxAddTableEdit,
  applyPptxAddChartEdit,
  applyPptxAddConnectorEdit,
  applyPptxAddImageEdit,
  applyPptxAddVideoEdit,
  applyPptxAddAudioEdit,
  applyPptxAddCommentEdit,
  applyPptxCommentAuthorEdit,
  applyPptxCommentEdit,
  applyPptxChartDataEdit,
  applyPptxChartSourceEdit,
  applyPptxConnectorConnectionsEdit,
  applyPptxDeleteShapeEdit,
  applyPptxShapeStructureEdit,
  applyPptxNotesTextEdit,
  applyPptxReplaceTextEdit,
  applyPptxReplaceImageEdit,
  applyPptxReplaceVideoEdit,
  applyPptxReplaceAudioEdit,
  applyPptxMediaPosterEdit,
  applyPptxAddMediaCaptionEdit,
  applyPptxMediaTrimEdit,
  applyPptxMediaBookmarksEdit,
  applyPptxImageCropEdit,
  applyPptxImageFillModeEdit,
  applyPptxShapeStyleEdit,
  applyPptxShapeMetadataEdit,
  applyPptxShapesMetadataEdit,
  applyPptxShapeTextEdit,
  applyPptxShapeActionEdit,
  applyPptxShapeTransformEdit,
  applyPptxTableCellTextEdit,
  applyPptxTableCellStyleEdit,
  applyPptxTablePaintEdit,
  applyPptxTableRangeEdit,
  applyPptxTableStyleEdit,
  applyPptxTableStructureEdit,
  applyPptxSlideStructureEdit,
  applyPptxSlideBackgroundEdit,
  applyPptxSlideTransitionEdit,
  applyPptxApplySlideTransitionEdit,
  applyPptxTransitionSoundEdit,
  applyPptxSlideSizeEdit,
  applyPptxShowPropertiesEdit,
  applyPptxShowOrganizationEdit,
  applyPptxAnimationEdit,
  applyPptxMediaPlaybackEdit,
} from '../compiler/partWriters.js';
import { applyPptxViewPropertiesEdit } from './viewProperties.js';
import { applyPptxModernCommentEdit } from './modernComments.js';

const handlers = new Map();
const descriptors = [];

function register(kind, scope, handler) {
  if (handlers.has(kind)) throw new Error(`Duplicate PPTX command registration: ${kind}`);
  handlers.set(kind, handler);
  descriptors.push(Object.freeze({ kind, scope, transactional: true }));
}

register('presentation.replaceText', 'presentation', applyPptxReplaceTextEdit);
register('presentation.setShapeText', 'shape', applyPptxShapeTextEdit);
register('presentation.setShapeAction', 'shape', applyPptxShapeActionEdit);
register('presentation.setShapeTransform', 'shape', applyPptxShapeTransformEdit);
register('presentation.setShapeStyle', 'shape', applyPptxShapeStyleEdit);
register('presentation.setShapeLocks', 'shape', applyPptxShapeMetadataEdit);
register('presentation.setShapeHidden', 'shape', applyPptxShapeMetadataEdit);
register('presentation.setShapeName', 'shape', applyPptxShapeMetadataEdit);
register('presentation.setShapeAltText', 'shape', applyPptxShapeMetadataEdit);
register('presentation.setShapeDecorative', 'shape', applyPptxShapeMetadataEdit);
register('presentation.setShapesHidden', 'shapes', applyPptxShapesMetadataEdit);
register('presentation.setTableCellText', 'table-cell', applyPptxTableCellTextEdit);
register('presentation.setTableCellStyle', 'table-cell-style', applyPptxTableCellStyleEdit);
register('presentation.setTableCellPaint', 'table-cell-style', applyPptxTablePaintEdit);
register('presentation.clearTableDirectStyle', 'table-style', applyPptxTablePaintEdit);
register('presentation.pasteTableRange', 'table-range', applyPptxTableRangeEdit);
register('presentation.setTableStyle', 'table-style', applyPptxTableStyleEdit);
for (const kind of [
  'presentation.insertTableRow',
  'presentation.deleteTableRow',
  'presentation.insertTableColumn',
  'presentation.deleteTableColumn',
  'presentation.setTableRowHeight',
  'presentation.setTableColumnWidth',
  'presentation.mergeTableCells',
  'presentation.splitTableCell',
  'presentation.distributeTableRows',
  'presentation.distributeTableColumns',
]) register(kind, 'table-structure', applyPptxTableStructureEdit);
register('presentation.setChartData', 'chart', applyPptxChartDataEdit);
register('presentation.setChartType', 'chart', applyPptxChartSourceEdit);
register('presentation.setChartSeriesSource', 'chart', applyPptxChartSourceEdit);
register('presentation.addChartSeries', 'chart', applyPptxChartSourceEdit);
for (const kind of pptxChartAppearanceCommands) register(kind, 'chart', applyPptxChartSourceEdit);
register('presentation.setConnectorConnections', 'shape', applyPptxConnectorConnectionsEdit);
register('presentation.setSlideSize', 'presentation', applyPptxSlideSizeEdit);
register('presentation.setViewProperties', 'presentation', applyPptxViewPropertiesEdit);
register('presentation.setShowProperties', 'presentation', applyPptxShowPropertiesEdit);
for (const kind of [
  'presentation.addCustomShow',
  'presentation.updateCustomShow',
  'presentation.deleteCustomShow',
  'presentation.addSection',
  'presentation.updateSection',
  'presentation.deleteSection',
]) register(kind, 'presentation', applyPptxShowOrganizationEdit);
register('presentation.addTextShape', 'shape', applyPptxAddTextShapeEdit);
register('presentation.addShape', 'shape', applyPptxAddShapeEdit);
register('presentation.addTable', 'table-structure', applyPptxAddTableEdit);
register('presentation.addChart', 'chart', applyPptxAddChartEdit);
register('presentation.addConnector', 'shape', applyPptxAddConnectorEdit);
register('presentation.duplicateShape', 'shape', applyPptxShapeStructureEdit);
register('presentation.reorderShape', 'shape', applyPptxShapeStructureEdit);
register('presentation.groupShapes', 'shape', applyPptxShapeStructureEdit);
register('presentation.ungroupShape', 'shape', applyPptxShapeStructureEdit);
register('presentation.alignShapes', 'shape', applyPptxShapeStructureEdit);
register('presentation.distributeShapes', 'shape', applyPptxShapeStructureEdit);
register('presentation.translateShapes', 'shape', applyPptxShapeStructureEdit);
register('presentation.scaleShapes', 'shape', applyPptxShapeStructureEdit);
register('presentation.rotateShapes', 'shape', applyPptxShapeStructureEdit);
register('presentation.addImage', 'resource', applyPptxAddImageEdit);
register('presentation.addVideo', 'resource', applyPptxAddVideoEdit);
register('presentation.addAudio', 'resource', applyPptxAddAudioEdit);
register('presentation.replaceImage', 'resource', applyPptxReplaceImageEdit);
register('presentation.setPictureEffect', 'shape', applyPptxPictureShapeEffectEdit);
register('presentation.replaceVideo', 'resource', applyPptxReplaceVideoEdit);
register('presentation.replaceAudio', 'resource', applyPptxReplaceAudioEdit);
register('presentation.setMediaPoster', 'resource', applyPptxMediaPosterEdit);
register('presentation.addMediaCaption', 'resource', applyPptxAddMediaCaptionEdit);
register('presentation.setMediaTrim', 'resource', applyPptxMediaTrimEdit);
register('presentation.setMediaBookmarks', 'resource', applyPptxMediaBookmarksEdit);
register('presentation.setMediaPlayback', 'resource', applyPptxMediaPlaybackEdit);
register('presentation.setImageCrop', 'resource', applyPptxImageCropEdit);
register('presentation.setImageFillMode', 'resource', applyPptxImageFillModeEdit);
register('presentation.deleteShape', 'shape', applyPptxDeleteShapeEdit);
register('presentation.addInk', 'shape', applyPptxAddInkEdit);
register('presentation.eraseInk', 'shape', applyPptxEraseInkEdit);
register('presentation.setNotesText', 'notes', applyPptxNotesTextEdit);
register('presentation.setSlideBackground', 'slide', applyPptxSlideBackgroundEdit);
register('presentation.setSlideTransition', 'slide', applyPptxSlideTransitionEdit);
register('presentation.applySlideTransition', 'slide', applyPptxApplySlideTransitionEdit);
register('presentation.setSlideTransitionSound', 'resource', applyPptxTransitionSoundEdit);
register('presentation.addAnimation', 'animation', applyPptxAnimationEdit);
register('presentation.updateAnimation', 'animation', applyPptxAnimationEdit);
register('presentation.moveAnimation', 'animation', applyPptxAnimationEdit);
register('presentation.removeAnimation', 'animation', applyPptxAnimationEdit);
register('presentation.addComment', 'comment', applyPptxAddCommentEdit);
register('presentation.updateCommentAuthor', 'comment-author', applyPptxCommentAuthorEdit);
register('presentation.updateComment', 'comment', applyPptxCommentEdit);
register('presentation.deleteComment', 'comment', applyPptxCommentEdit);
register('presentation.addModernComment', 'modern-comment', applyPptxModernCommentEdit);
register('presentation.replyModernComment', 'modern-comment', applyPptxModernCommentEdit);
register('presentation.addModernCommentReaction', 'modern-comment-reaction', applyPptxModernCommentEdit);
register('presentation.deleteModernCommentReaction', 'modern-comment-reaction', applyPptxModernCommentEdit);
register('presentation.updateModernComment', 'modern-comment', applyPptxModernCommentEdit);
register('presentation.deleteModernComment', 'modern-comment', applyPptxModernCommentEdit);
for (const kind of [
  'presentation.addSlide',
  'presentation.duplicateSlide',
  'presentation.moveSlide',
  'presentation.deleteSlide',
  'presentation.setSlideHidden',
  'presentation.setSlideLayout',
]) register(kind, 'slide', applyPptxSlideStructureEdit);

export const PPTX_COMMAND_CATALOG = Object.freeze(descriptors);

export function applyPptxCommand(entries, command, options = {}) {
  const handler = handlers.get(command.kind);
  if (!handler) throw new Error(`PPTX does not support edit command ${command.kind}`);
  return handler(entries, command, options);
}

export function pptxCommandDescriptor(kind) {
  return PPTX_COMMAND_CATALOG.find((descriptor) => descriptor.kind === kind);
}
