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
// Command metadata only. Package writers belong to the compiler and are not
// callable from the edit protocol. History records have their own entry point.
const groups: Readonly<Record<string, readonly string[]>> = {
  'animation': ['addAnimation', 'moveAnimation', 'paintShapeAnimation', 'removeAnimation', 'updateAnimation'],
  'chart': ['addChart', 'addChartSeries', 'repairChartAxisIds', 'setChartAxisTitle', 'setChartData', 'setChartDataLabels',
    'setChartDataTable', 'setChartElementPosition', 'setChartLayout', 'setChartLegend', 'setChartLogScale',
    'setChartMarker', 'setChartMinorGridlines', 'setChartPointLabel', 'setChartSeriesFilter', 'setChartExtension',
    'setChartSeriesSource', 'setChartElementFill', 'setChartStyle', 'setChartTitle', 'setChartType'],
  'comment': ['addComment', 'deleteComment', 'updateComment'],
  'comment-author': ['updateCommentAuthor'],
  'design': ['addLayoutPlaceholder', 'addSlideLayout', 'addSlideMaster', 'deleteSlideLayout',
    'deleteSlideMaster', 'duplicateSlideMaster', 'moveSlideLayout', 'renameSlideLayout', 'renameSlideMaster',
    'replacePresentationFonts', 'setAuxiliaryMasterPlaceholder', 'setHandoutLayout', 'setHandoutPaper',
    'setLayoutPlaceholder', 'setPresentationTheme', 'setSlideMasterFonts', 'setSlideMasterPalette',
    'setSlideMasterPreserve'],
  'diagram': ['changeDiagramNodeLevel', 'convertListToDiagram', 'convertPicturesToDiagram', 'deleteDiagramNode',
    'insertDiagramNode', 'resetDiagramStyle', 'setDiagramLayout', 'setDiagramNodeText', 'setDiagramPalette',
    'splitDiagramShapes'],
  'modern-comment': ['addModernComment', 'deleteModernComment', 'replyModernComment', 'updateModernComment'],
  'modern-comment-reaction': ['addModernCommentReaction', 'deleteModernCommentReaction'],
  'notes': ['setNotesText'],
  'presentation': ['addCustomShow', 'addSection', 'deleteCustomShow', 'deleteSection', 'mergeSections',
    'moveSection', 'replaceText', 'setCustomProperty', 'setCustomXmlMetadata', 'setDocumentDefaults', 'setExtendedProperty', 'setPrintProperties', 'setShowProperties', 'setSlideSize',
    'setViewProperties', 'updateCustomShow', 'updateSection'],
  'resource': ['addAttachment', 'addAudio', 'addImage', 'addMediaCaption', 'addVideo', 'deleteMediaCaption',
    'moveMediaCaption', 'processPictures',
    'replaceAudio', 'replaceImage', 'replaceVideo', 'restoreImageSize', 'setEmbeddedWorkbookCells', 'setImageCrop', 'setImageFillMode',
    'setImageLuminance', 'setImageTransparency', 'setImageTransparentColor', 'setMediaBookmarks',
    'setMediaPlayback', 'setMediaPoster', 'setMediaTrim', 'setSlideTransitionSound', 'setSvgPaint'],
  'shape': ['addConnector', 'addInk', 'addShape', 'addTextShape', 'alignShapes', 'deleteShape',
    'distributeShapes', 'duplicateShape', 'duplicateShapes', 'editShapePath', 'eraseInk', 'groupShapes',
    'mergeShapes', 'nudgeShapes', 'paintShapeFormat', 'pasteShapes', 'reorderShape', 'rotateShapes',
    'scaleShapes', 'setConnectorConnections', 'setDrawingExtension', 'setSlideMetadata', 'setObject3d', 'setPictureEffect', 'setShapeAction',
    'setShapeAdjustment', 'setShapeAltText', 'setShapeDecorative', 'setShapeEffect', 'setShapeHidden',
    'setShapeLocks', 'setShapeName', 'setShapePathPoint', 'setShapePictureFill', 'setShapePreset', 'setShapeStyle', 'setShapeText',
    'setShapeTransform', 'translateShapes', 'ungroupShape'],
  'shapes': ['setShapesHidden'],
  'slide': ['addSlide', 'applySlideTransition', 'deleteSlide', 'duplicateSlide', 'importPictureSlides',
    'importSlides', 'moveSlide', 'moveSlides', 'resetSlidePlaceholders', 'setSlideBackground',
    'setSlideBackgroundImage', 'setSlideFooter', 'setSlideHidden', 'setSlideMasterShapes', 'setSlideLayout', 'setSlideTransition'],
  'table-cell': ['setTableCellCharacters', 'setTableCellText'],
  'table-cell-style': ['setTableCellPaint', 'setTableCellStyle'],
  'table-range': ['pasteTableRange'],
  'table-structure': ['addTable', 'deleteTableColumn', 'deleteTableRow', 'distributeTableColumns',
    'distributeTableRows', 'duplicateTableRow', 'insertTableColumn', 'insertTableRow', 'mergeTableCells', 'moveTableRow', 'setTableColumnWidth',
    'setTableRowHeight', 'setTableTrackSizes', 'splitTableCell'],
  'table-style': ['clearTableDirectStyle', 'setTableStyle'],
  'text': ['clearTextFormatting', 'formatTextRange', 'insertMath', 'insertTextToken', 'replaceTextMatch', 'replaceTextRange',
    'setMathSlot', 'setParagraphProperties', 'setShapeTextCharacters', 'setTextHyperlink', 'setTextBoxProperties'],
};

export const PPTX_COMMAND_CATALOG = Object.freeze([
  ...Object.entries(groups).flatMap(([scope, names]) => names.map(name =>
    Object.freeze({ kind: 'presentation.' + name, scope, transactional: true }))),
  Object.freeze({ kind: 'document.batch', scope: 'batch', transactional: true }),
  Object.freeze({ kind: 'document.removeDigitalSignatures', scope: 'package', transactional: true }),
]);
const supported = new Set(PPTX_COMMAND_CATALOG.map(command => command.kind));

export function assertPptxEditKind(kind: string): void {
  if (kind.startsWith('pptx.internal.') || /^presentation\.restore.*Snapshot$/u.test(kind)) {
    throw new TypeError('Internal PPTX snapshots can only be restored through history');
  }
  if (!supported.has(kind)) throw new Error('PPTX does not support edit command ' + kind);
}
